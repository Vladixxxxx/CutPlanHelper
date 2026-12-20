"""Native print API/resource regressions. Every printer/GDI entry point is injected."""
import ctypes
from ctypes import wintypes
import os
from pathlib import Path
import sys
import tempfile
import threading
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import print_adapter
import pdf_panel


class TinyDocument:
    def __init__(self, pages=1):
        pix = types.SimpleNamespace(width=2, height=2, samples=bytes([255, 0, 0]) * 4)
        self.pages = [types.SimpleNamespace(rect=types.SimpleNamespace(width=200, height=100),
                                          get_pixmap=mock.Mock(return_value=pix)) for _ in range(pages)]
        self.page_count = pages
        self.close = mock.Mock()
    def __iter__(self):
        return iter(self.pages)


def fake_native(pages=1):
    backend = print_adapter.WindowsPrintBackend.__new__(print_adapter.WindowsPrintBackend)
    backend.gdi, backend.kernel, backend.dialog = mock.Mock(), mock.Mock(), mock.Mock()
    backend.gdi.GetDeviceCaps.side_effect = lambda dc, cap: {8: 300, 10: 400, 88: 100, 90: 100}[cap]
    backend.gdi.StartDocW.return_value = 42
    for name in ('StartPage', 'EndPage', 'EndDoc', 'AbortDoc', 'DeleteDC', 'SetStretchBltMode', 'SetBrushOrgEx'):
        getattr(backend.gdi, name).return_value = 1
    backend.gdi.StretchDIBits.return_value = 2
    backend.kernel.GlobalFree.return_value = None
    state = print_adapter.PRINTDLGW()
    state.hDC, state.hDevMode, state.hDevNames = 501, 601, 701
    return backend, {'dialog': state, 'printer': 'INJECTED NO DEVICE'}, TinyDocument(pages)


class NativePrintSafetyTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix='native-print-safety-')
        self.addCleanup(temp.cleanup)
        self.file = Path(temp.name) / 'synthetic.pdf'
        self.file.write_bytes(b'Synthetic placeholder; PDF loader is injected')

    def submit(self, backend, selection, document, stop=None):
        from contextlib import nullcontext
        prepared = {'path': str(self.file), 'source_files': [str(self.file)],
                    'source_pages': document.page_count, 'pages': document.page_count, 'removed_blank_pages': 0}
        with mock.patch('print_adapter.prepare_print_document', return_value=nullcontext(prepared)), \
                mock.patch('pdf_editor.open_pdf', return_value=document):
            return print_adapter.print_pdf_files([str(self.file)], backend=backend, selection=selection, stop_event=stop)

    def test_raster_success_sends_all_pages_using_checked_top_down_Bitmap(self):
        backend, selection, document = fake_native(pages=3)
        calls = []
        def raster(*args):
            info = args[10]._obj.bmiHeader
            calls.append({'width': info.biWidth, 'height': info.biHeight, 'bits': info.biBitCount,
                          'size': info.biSizeImage, 'pixels': ctypes.string_at(args[9], info.biSizeImage),
                          'rop': args[12]})
            return 2
        backend.gdi.StretchDIBits.side_effect = raster
        with mock.patch('PIL.ImageWin.Dib', side_effect=AssertionError('opaque Pillow printer draw forbidden')):
            result = self.submit(backend, selection, document)
        self.assertEqual(result['failed'], [])
        self.assertEqual(result['sent'][0]['pages'], 3)
        self.assertEqual(len(calls), 3)
        self.assertEqual(calls[0]['height'], -2)
        self.assertEqual(calls[0]['bits'], 32)
        self.assertEqual(calls[0]['pixels'][:4], bytes([0, 0, 255, 0]))
        self.assertEqual(calls[0]['rop'], 0x00CC0020)
        backend.gdi.EndDoc.assert_called_once()
        backend.gdi.AbortDoc.assert_not_called()
        document.close.assert_called_once()
        backend.gdi.DeleteDC.assert_called_once_with(501)
        self.assertEqual(backend.kernel.GlobalFree.call_args_list, [mock.call(601), mock.call(701)])

    def test_zero_or_GDI_ERROR_raster_return_aborts_instead_of_reporting_sent(self):
        for value in (0, -1):
            with self.subTest(value=value):
                backend, selection, document = fake_native()
                backend.gdi.StretchDIBits.return_value = value
                result = self.submit(backend, selection, document)
                self.assertEqual(result['sent'], [])
                self.assertIn('StretchDIBits', result['failed'][0]['error'])
                backend.gdi.AbortDoc.assert_called_once_with(501)
                backend.gdi.EndDoc.assert_not_called()
                document.close.assert_called_once()
                backend.gdi.DeleteDC.assert_called_once_with(501)

    def test_native_job_API_failures_close_document_abort_started_job_and_free_handles(self):
        for operation in ('StartDocW', 'StartPage', 'SetStretchBltMode', 'SetBrushOrgEx', 'EndPage', 'EndDoc'):
            with self.subTest(operation=operation):
                backend, selection, document = fake_native()
                getattr(backend.gdi, operation).return_value = 0
                result = self.submit(backend, selection, document)
                self.assertEqual(result['sent'], [])
                self.assertIn(operation, result['failed'][0]['error'])
                self.assertEqual(backend.gdi.AbortDoc.call_count, 0 if operation == 'StartDocW' else 1)
                document.close.assert_called_once()
                backend.gdi.DeleteDC.assert_called_once()
                self.assertEqual(backend.kernel.GlobalFree.call_count, 2)

    def test_invalid_printer_caps_fail_without_opening_document(self):
        backend, selection, document = fake_native()
        backend.gdi.GetDeviceCaps.return_value = 0
        backend.gdi.GetDeviceCaps.side_effect = None
        with mock.patch('pdf_editor.open_pdf') as opened:
            with self.assertRaisesRegex(RuntimeError, 'размер печати'):
                backend.submit_pdf(str(self.file), selection)
        opened.assert_not_called()
        backend.close_selection(selection)
        backend.gdi.DeleteDC.assert_called_once()

    def test_cancel_during_final_raster_aborts_current_job_and_remaining_files(self):
        backend, selection, document = fake_native()
        stop = threading.Event()
        def raster(*args):
            stop.set()
            return 2
        backend.gdi.StretchDIBits.side_effect = raster
        result = self.submit(backend, selection, document, stop)
        self.assertTrue(result['cancelled'])
        self.assertEqual(result['sent'], [])
        backend.gdi.EndDoc.assert_not_called()
        backend.gdi.AbortDoc.assert_called_once()
        document.close.assert_called_once()

    def test_cancel_after_EndPage_before_EndDoc_still_aborts(self):
        backend, selection, document = fake_native()
        stop = threading.Event()
        def end_page(*args):
            stop.set()
            return 1
        backend.gdi.EndPage.side_effect = end_page
        result = self.submit(backend, selection, document, stop)
        self.assertTrue(result['cancelled'])
        self.assertEqual(result['sent'], [])
        backend.gdi.EndDoc.assert_not_called()
        backend.gdi.AbortDoc.assert_called_once()

    def test_stop_requested_inside_accepted_EndDoc_keeps_sent_but_reports_cancel_request(self):
        backend, selection, document = fake_native()
        stop = threading.Event()
        def end_doc(*args):
            stop.set()
            return 1
        backend.gdi.EndDoc.side_effect = end_doc
        result = self.submit(backend, selection, document, stop)
        self.assertEqual(len(result['sent']), 1)
        self.assertTrue(result['cancelled'])
        backend.gdi.AbortDoc.assert_not_called()

    def test_pre_cancelled_batch_does_not_open_native_dialog(self):
        stop = threading.Event(); stop.set()
        with mock.patch.object(print_adapter, 'WindowsPrintBackend', side_effect=AssertionError('native access forbidden')):
            result = print_adapter.print_pdf_files([str(self.file)], stop_event=stop)
        self.assertTrue(result['cancelled'])
        self.assertEqual(result['sent'], [])

    def test_owned_selection_is_released_even_for_empty_and_invalid_preflight(self):
        for files in ([], [object()]):
            with self.subTest(files=files):
                backend = mock.Mock()
                result = print_adapter.print_pdf_files(files, backend=backend, selection={'printer': 'INJECTED'})
                backend.close_selection.assert_called_once()
                self.assertEqual(result['sent'], [])
                self.assertEqual(bool(result['failed']), bool(files))

    def test_selection_only_default_backend_is_created_for_cleanup_before_preflight(self):
        for files in ([], [object()]):
            with self.subTest(files=files):
                backend = mock.Mock()
                selection = {'printer': 'OWNED SELECTION ONLY'}
                with mock.patch.object(print_adapter, 'WindowsPrintBackend', return_value=backend) as factory:
                    result = print_adapter.print_pdf_files(files, selection=selection)
                factory.assert_called_once()
                backend.close_selection.assert_called_once_with(selection)
                backend.choose_printer.assert_not_called()
                backend.submit_pdf.assert_not_called()
                self.assertEqual(result['sent'], [])
                self.assertEqual(bool(result['failed']), bool(files))

    def test_dialog_success_then_DEVNAMES_decoding_error_frees_all_native_handles(self):
        backend, _selection, _document = fake_native()
        offsets = (wintypes.WORD * 4)(4, 4, 4, 0)
        backend.kernel.GlobalLock.return_value = ctypes.addressof(offsets)
        def choose(argument):
            argument._obj.hDC, argument._obj.hDevMode, argument._obj.hDevNames = 501, 601, 701
            return 1
        backend.dialog.PrintDlgW.side_effect = choose
        with mock.patch.object(ctypes, 'wstring_at', side_effect=UnicodeError('synthetic DEVNAMES error')):
            with self.assertRaises(UnicodeError):
                backend.choose_printer(999)
        backend.kernel.GlobalUnlock.assert_called_once_with(701)
        backend.gdi.DeleteDC.assert_called_once_with(501)
        self.assertEqual(backend.kernel.GlobalFree.call_args_list, [mock.call(601), mock.call(701)])

    def test_native_dialog_cancel_partial_allocations_are_freed_without_submitting(self):
        backend, _selection, _document = fake_native()
        def cancel(argument):
            argument._obj.hDC, argument._obj.hDevMode, argument._obj.hDevNames = 501, 601, 701
            return 0
        backend.dialog.PrintDlgW.side_effect = cancel
        backend.dialog.CommDlgExtendedError.return_value = 0
        self.assertIsNone(backend.choose_printer(999))
        backend.gdi.DeleteDC.assert_called_once()
        self.assertEqual(backend.kernel.GlobalFree.call_count, 2)
        backend.gdi.StartDocW.assert_not_called()

    def test_cleanup_attempts_all_handles_even_if_one_release_fails_and_is_retryable(self):
        backend, selection, _document = fake_native()
        backend.gdi.DeleteDC.return_value = 0
        backend.kernel.GlobalFree.side_effect = lambda handle: handle if handle == 601 else None
        with self.assertRaisesRegex(RuntimeError, 'DeleteDC'):
            backend.close_selection(selection)
        self.assertEqual(selection['dialog'].hDC, 501)
        self.assertEqual(selection['dialog'].hDevMode, 601)
        self.assertFalse(selection['dialog'].hDevNames)
        self.assertEqual(backend.kernel.GlobalFree.call_count, 2)
        backend.gdi.DeleteDC.return_value = 1
        backend.kernel.GlobalFree.side_effect = None
        backend.kernel.GlobalFree.return_value = None
        backend.close_selection(selection)
        self.assertFalse(selection['dialog'].hDC)
        self.assertFalse(selection['dialog'].hDevMode)
        self.assertEqual(backend.kernel.GlobalFree.call_count, 3)

    def test_AbortDoc_failure_is_visible_and_document_still_closes(self):
        backend, selection, document = fake_native()
        backend.gdi.StretchDIBits.return_value = 0
        backend.gdi.AbortDoc.return_value = 0
        result = self.submit(backend, selection, document)
        self.assertEqual(result['sent'], [])
        self.assertIn('AbortDoc', result['failed'][0]['error'])
        document.close.assert_called_once()
        backend.gdi.DeleteDC.assert_called_once()

    @unittest.skipUnless(os.name == 'nt', 'Windows ABI/binding only, no API execution')
    def test_new_GDI_types_have_exact_Windows_layout_and_bound_entry_points(self):
        self.assertEqual(ctypes.sizeof(print_adapter.BITMAPINFOHEADER), 40)
        self.assertEqual(ctypes.sizeof(print_adapter.BITMAPINFO), 44)
        self.assertEqual(ctypes.sizeof(print_adapter.PRINTDLGW), 120 if ctypes.sizeof(ctypes.c_void_p) == 8 else 66)
        libraries = {name: mock.Mock() for name in ('comdlg32', 'gdi32', 'kernel32')}
        with mock.patch.object(ctypes, 'WinDLL', side_effect=lambda name, **kwargs: libraries[name]):
            backend = print_adapter.WindowsPrintBackend()
        self.assertEqual(len(backend.gdi.StretchDIBits.argtypes), 13)
        self.assertIs(backend.gdi.StretchDIBits.restype, ctypes.c_int)
        backend.dialog.PrintDlgW.assert_not_called()
        backend.gdi.StretchDIBits.assert_not_called()


class PrintControllerSafetyTests(unittest.TestCase):
    def test_worker_propagates_shutdown_event_and_cancels_before_any_submit(self):
        with tempfile.TemporaryDirectory(prefix='print-worker-stop-') as folder:
            path = Path(folder) / 'a.pdf'; path.write_bytes(b'loader not reached')
            event = threading.Event(); event.set()
            owner = types.SimpleNamespace(print_stop_event=event, _print_progress=mock.Mock(), _print_done=mock.Mock())
            backend = mock.Mock()
            with mock.patch.object(pdf_panel, 'ui_call', side_effect=lambda obj, callback, *args: callback(*args)):
                pdf_panel.PdfPanel._print_worker(owner, [str(path)], backend, {'printer': 'INJECTED'})
            backend.submit_pdf.assert_not_called()
            backend.close_selection.assert_called_once()
            self.assertTrue(owner._print_done.call_args.args[0]['cancelled'])

    def test_print_cancel_is_independent_of_PDF_save_current_stop_semantics(self):
        print_stop, pdf_stop = threading.Event(), threading.Event()
        owner = types.SimpleNamespace(printing=True, processing=False, print_stop_event=print_stop,
                                      stop_event=pdf_stop, cancel_btn=mock.Mock())
        pdf_panel.PdfPanel.cancel_processing(owner)
        self.assertTrue(print_stop.is_set()); self.assertFalse(pdf_stop.is_set())
        print_stop.clear(); owner.printing = False; owner.processing = True
        pdf_panel.PdfPanel.cancel_processing(owner)
        self.assertFalse(print_stop.is_set()); self.assertTrue(pdf_stop.is_set())

    def test_root_switch_requests_print_stop_without_carrying_old_state(self):
        owner = types.SimpleNamespace(project_context={'root': 'A'}, input_dir=types.SimpleNamespace(
                get=lambda: os.path.abspath('A'), set=mock.Mock()), processing=False, printing=True,
            print_stop_event=threading.Event(), file_data={'old': {}}, pdf_files=['old'], processed_files=[],
            current_filename='old', report_rows=[], _resolved_context={}, s={}, _scan_signature=None,
            _files_signature=mock.Mock(return_value=()), load_file_list=mock.Mock())
        pdf_panel.PdfPanel.set_project_context(owner, {'root': os.path.abspath('B')})
        self.assertTrue(owner.print_stop_event.is_set())
        self.assertEqual(owner.file_data, {})

    def test_thread_start_failure_frees_selection_and_reenables_UI(self):
        folder = tempfile.TemporaryDirectory(prefix='print-start-failure-')
        self.addCleanup(folder.cleanup)
        root = folder.name
        owner = types.SimpleNamespace(processing=False, _loading=False, printing=False,
            input_dir=types.SimpleNamespace(get=lambda: root), make_report=mock.Mock(return_value={'files': ['synthetic.pdf']}),
            winfo_toplevel=lambda: types.SimpleNamespace(winfo_id=lambda: 999), print_backend=None,
            print_btn=mock.Mock(), cancel_btn=mock.Mock(), _print_worker=mock.Mock())
        backend = mock.Mock()
        selection = {'printer': 'INJECTED'}
        with mock.patch.object(pdf_panel.print_adapter, 'choose_printer', return_value=(backend, selection)), \
                mock.patch.object(pdf_panel.threading, 'Thread') as thread, \
                mock.patch.object(pdf_panel.messagebox, 'showerror') as error:
            thread.return_value.start.side_effect = RuntimeError('synthetic no thread resources')
            pdf_panel.PdfPanel.print_all_processed(owner)
        backend.close_selection.assert_called_once_with(selection)
        self.assertFalse(owner.printing)
        self.assertEqual(owner.print_btn.config.call_args.kwargs['state'], 'normal')
        self.assertEqual(owner.cancel_btn.config.call_args.kwargs['state'], 'disabled')
        self.assertIs(thread.call_args.kwargs['daemon'], False)
        error.assert_called_once()


if __name__ == '__main__':
    unittest.main()
