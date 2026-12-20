"""PDF polling/preview regressions: private fixtures, queued workers, no real Tk."""
import copy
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
_ISOLATION = tempfile.TemporaryDirectory(prefix='cph-pdf-poll-import-')
os.environ.setdefault('CUTPLAN_DATA_DIR', os.path.join(_ISOLATION.name, 'data'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', os.path.join(_ISOLATION.name, 'templates'))
import fitz
import pdf_panel
import ui_safe

REAL_THREAD = threading.Thread


def variable(value):
    result = types.SimpleNamespace(value=value)
    def get():
        if threading.current_thread() is not threading.main_thread():
            raise AssertionError('Tk variable read in worker')
        return result.value
    result.get = get
    result.set = lambda value: setattr(result, 'value', value)
    return result


def panel(folder):
    result = types.SimpleNamespace(
        _closed=False, _loading=False, processing=False, printing=False,
        _poll_id=None, _scan_signature=(), _file_worker_request=None,
        _pending_file_load=None, _poll_error='', _load_failed=False,
        _last_excel_text='OLD GOOD STATUS', load_token=0,
        _preview_request_id=0, _preview_worker_request=None, _pending_preview=None,
        input_dir=variable(str(folder)), project_context={'root': str(folder)},
        file_data={}, pdf_files=[], processed_files=[], report_rows=[], excel_map={},
        current_filename=None, s={}, scale_ratio=1.0,
        stop_event=threading.Event(), print_stop_event=threading.Event(),
        listbox=mock.Mock(), canvas=mock.Mock(), excel_label=mock.Mock(),
        after=mock.Mock(return_value='timer'), after_cancel=mock.Mock(),
        winfo_exists=mock.Mock(return_value=True),
        _apply_report=mock.Mock(), update_current_label=mock.Mock(),
        update_preview=mock.Mock(), on_file_select=mock.Mock())
    result.canvas.winfo_width.return_value = 400
    result.canvas.winfo_height.return_value = 300
    for name in ('_files_signature', '_schedule_poll', '_poll_files', '_poll_worker',
                 '_poll_done', '_file_worker_finished', '_start_pending_file_load',
                 'load_file_list', '_snapshot_context', '_load_file_list_worker',
                 '_load_progress', '_load_file_list_done', '_load_file_list_failed',
                 'clear_preview', 's_int', 'render_pdf_page', '_start_pending_preview',
                 '_preview_worker', '_preview_done', '_preview_finished'):
        setattr(result, name, types.MethodType(getattr(pdf_panel.PdfPanel, name), result))
    return result


class PdfPollingTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory(prefix='cph-pdf-poll-')
        self.addCleanup(work.cleanup)
        self.root = Path(work.name)
        self.owner = panel(self.root)
        self.jobs = []
        jobs = self.jobs
        class QueuedThread:
            def __init__(self, target, args=(), daemon=None):
                self.target, self.args = target, args
            def start(self):
                jobs.append(self)
        self.thread_patch = mock.patch.object(pdf_panel.threading, 'Thread', QueuedThread)
        self.thread_patch.start()
        self.addCleanup(self.thread_patch.stop)
        previous = ui_safe._dispatcher
        ui_safe._dispatcher = ui_safe._Dispatcher()
        self.addCleanup(setattr, ui_safe, '_dispatcher', previous)
        self.widget = types.SimpleNamespace(after=mock.Mock(side_effect=AssertionError('Tk after in worker')))
        ui_safe.drain_pending(self.widget)

    def run_job(self, index=0, drain=True):
        job = self.jobs[index]
        errors = []
        def run():
            try:
                job.target(*job.args)
            except Exception as error:
                errors.append(error)
        thread = REAL_THREAD(target=run)
        thread.start()
        thread.join(5)
        self.assertFalse(thread.is_alive(), 'worker did not finish')
        self.assertEqual(errors, [])
        if drain:
            ui_safe.drain_pending(self.widget)

    def test_timer_never_scans_in_tk_and_does_not_overlap(self):
        def signature(folder, fixed=''):
            self.assertIsNot(threading.current_thread(), threading.main_thread())
            self.assertEqual(folder, str(self.root))
            return ()
        self.owner._files_signature = mock.Mock(side_effect=signature)
        self.owner._poll_files()
        self.owner._poll_files()
        self.assertEqual(len(self.jobs), 1)
        self.owner._files_signature.assert_not_called()
        self.run_job()
        self.assertIsNone(self.owner._file_worker_request)
        self.widget.after.assert_not_called()
        self.owner._poll_files()
        self.assertEqual(len(self.jobs), 2)

    def test_initial_load_has_no_stat_or_listdir_in_main_thread(self):
        with mock.patch.object(pdf_panel, 'scan_project_pdfs', side_effect=AssertionError('main scan')), \
                mock.patch.object(pdf_panel.os, 'stat', side_effect=AssertionError('main stat')):
            self.owner.load_file_list()
        self.assertTrue(self.owner._loading)
        self.assertEqual(len(self.jobs), 1)
        self.assertEqual(self.owner._file_worker_request, ('load', 1))

    def test_new_pdf_change_queues_one_reload_after_poll_finishes(self):
        self.owner._files_signature = mock.Mock(return_value=(('new.pdf', 1, 20),))
        self.owner._poll_files()
        self.run_job()
        self.assertEqual(len(self.jobs), 2)
        self.assertEqual(self.owner._file_worker_request, ('load', 1))
        self.owner._poll_files()
        self.assertEqual(len(self.jobs), 2)

    def test_manual_refresh_during_poll_coalesces_to_latest_context(self):
        self.owner._files_signature = mock.Mock(return_value=())
        self.owner._poll_files()
        for name in ('B', 'C'):
            self.owner.input_dir.set(str(self.root / name))
            self.owner.project_context = {'root': str(self.root / name)}
            self.owner.load_file_list()
        self.assertEqual(len(self.jobs), 1)
        self.run_job()
        self.assertEqual(len(self.jobs), 2)
        self.assertEqual(self.jobs[1].args[0], str(self.root / 'C'))
        self.assertEqual(self.jobs[1].args[1], 2)
        self.assertEqual(self.owner._file_worker_request, ('load', 2))

    def test_repeated_loads_do_not_overlap_and_old_completion_cannot_unlock_new_job(self):
        self.owner.load_file_list()
        self.owner.load_file_list()
        self.assertEqual(len(self.jobs), 1)
        self.run_job()  # old token exits before reading the disk
        self.assertEqual(len(self.jobs), 2)
        self.owner._file_worker_finished(('load', 1))
        self.assertEqual(self.owner._file_worker_request, ('load', 2))

    def test_poll_error_preserves_good_list_and_recovers_without_unneeded_reload(self):
        self.owner.pdf_files = ['good.pdf']
        self.owner.file_data = {'good.pdf': {'unchanged': True}}
        self.owner._files_signature = mock.Mock(side_effect=PermissionError('offline'))
        self.owner._poll_files()
        self.run_job()
        self.assertEqual(self.owner.pdf_files, ['good.pdf'])
        self.assertEqual(self.owner._scan_signature, ())
        self.assertTrue(self.owner._poll_error)
        self.owner._apply_report.assert_not_called()
        self.owner._files_signature = mock.Mock(return_value=())
        self.owner._poll_files()
        self.run_job(1)
        self.assertEqual(self.owner._poll_error, '')
        self.assertEqual(len(self.jobs), 2)
        self.owner.excel_label.config.assert_called_with(text='OLD GOOD STATUS')

    def test_failed_load_preserves_good_data_and_next_successful_poll_retries(self):
        self.owner.pdf_files = ['good.pdf']
        self.owner.file_data = {'good.pdf': {'value': 'keep'}}
        self.owner.load_file_list()
        with mock.patch.object(pdf_panel, 'scan_project_pdfs', side_effect=OSError('offline')):
            self.run_job()
        self.assertFalse(self.owner._loading)
        self.assertTrue(self.owner._load_failed)
        self.assertEqual(self.owner.file_data['good.pdf']['value'], 'keep')
        self.owner._apply_report.assert_not_called()
        self.owner._files_signature = mock.Mock(return_value=())
        self.owner._poll_files()
        self.run_job(1)
        self.assertEqual(self.owner._file_worker_request, ('load', 2))
        self.assertEqual(len(self.jobs), 3)

    def test_thread_start_failure_clears_busy_state_for_retry(self):
        with mock.patch.object(pdf_panel.threading, 'Thread') as thread:
            thread.return_value.start.side_effect = RuntimeError('no resources')
            self.owner._poll_files()
        self.assertIsNone(self.owner._file_worker_request)
        self.assertIn('no resources', self.owner._poll_error)
        with mock.patch.object(pdf_panel.threading, 'Thread') as thread:
            thread.return_value.start.side_effect = RuntimeError('no resources')
            self.owner.load_file_list()
        self.assertIsNone(self.owner._file_worker_request)
        self.assertFalse(self.owner._loading)
        self.assertTrue(self.owner._load_failed)

    def test_fixed_excel_snapshot_does_not_read_mutable_context_in_worker(self):
        self.owner.project_context['fixed_excel'] = 'old.xlsx'
        self.owner._files_signature = mock.Mock(return_value=())
        self.owner._poll_files()
        self.owner.project_context['fixed_excel'] = 'new.xlsx'
        self.run_job()
        self.owner._files_signature.assert_called_once_with(str(self.root), 'old.xlsx')
        self.owner._apply_report.assert_not_called()
        self.assertEqual(len(self.jobs), 1)

    def test_closed_window_ignores_queued_results_and_does_not_reschedule(self):
        self.owner._files_signature = mock.Mock(return_value=(('new.pdf', 1, 1),))
        self.owner._poll_files()
        self.run_job(drain=False)
        self.owner._closed = True
        self.owner.after.reset_mock()
        ui_safe.drain_pending(self.widget)
        self.owner._poll_files()
        self.owner.after.assert_not_called()
        self.owner.excel_label.config.assert_not_called()
        self.assertEqual(len(self.jobs), 1)

    def test_missing_fixed_excel_has_stable_signature_and_access_errors_are_not_hidden(self):
        signature = self.owner._files_signature(str(self.root), str(self.root / 'missing.xlsx'))
        self.assertEqual(signature, ((str(self.root / 'missing.xlsx'), None, None),))
        with mock.patch.object(pdf_panel.os, 'stat', side_effect=PermissionError('denied')):
            with self.assertRaises(PermissionError):
                self.owner._files_signature(str(self.root), 'fixed.xlsx', {'raw': [], 'processed': []})

    def make_preview(self):
        path = self.root / 'raw.pdf'
        with fitz.open() as doc:
            doc.new_page(width=200, height=100).insert_text((10, 20), 'preview')
            doc.save(str(path))
        self.owner.current_filename = path.name
        self.owner.file_data[path.name] = {'source_signature': pdf_panel.pdf_file_signature(str(path))}
        return path

    def test_preview_reads_and_renders_only_in_worker_and_installs_image_on_main(self):
        self.make_preview()
        actual_open = pdf_panel.open_pdf
        def opened(path):
            self.assertIsNot(threading.current_thread(), threading.main_thread())
            return actual_open(path)
        def photo(image):
            self.assertIs(threading.current_thread(), threading.main_thread())
            return 'TK_IMAGE'
        with mock.patch.object(pdf_panel, 'open_pdf', side_effect=opened) as reader, \
                mock.patch.object(pdf_panel.ImageTk, 'PhotoImage', side_effect=photo):
            self.owner.render_pdf_page()
            reader.assert_not_called()
            self.run_job()
        self.assertEqual(self.owner.tk_img, 'TK_IMAGE')
        self.owner.update_preview.assert_called_once()
        self.assertIsNone(self.owner._preview_worker_request)
        self.widget.after.assert_not_called()

    def test_resize_coalesces_and_outdated_preview_does_not_replace_current_image(self):
        self.make_preview()
        self.owner.render_pdf_page()
        self.owner.canvas.winfo_width.return_value = 500
        self.owner.render_pdf_page()
        self.owner.canvas.winfo_width.return_value = 600
        self.owner.render_pdf_page()
        self.assertEqual(len(self.jobs), 1)
        with mock.patch.object(pdf_panel.ImageTk, 'PhotoImage', return_value='LATEST') as photo:
            self.run_job()
            photo.assert_not_called()
            self.assertEqual(len(self.jobs), 2)
            self.assertEqual(self.jobs[1].args[0][4], 600)
            self.run_job(1)
            photo.assert_called_once()

    def test_preview_version_change_is_rejected_before_open(self):
        path = self.make_preview()
        self.owner.render_pdf_page()
        path.write_bytes(b'REPLACED')
        with mock.patch.object(pdf_panel, 'open_pdf') as reader:
            self.run_job()
        reader.assert_not_called()
        self.owner.update_preview.assert_not_called()
        self.assertIsNone(self.owner._preview_worker_request)

    def test_actual_background_load_commits_list_and_signature_only_on_main(self):
        path = self.make_preview()
        self.owner.current_filename = None
        self.owner.load_file_list()
        self.run_job(drain=False)
        self.assertEqual(self.owner.pdf_files, [])
        self.assertTrue(self.owner._loading)
        ui_safe.drain_pending(self.widget)
        self.assertEqual(self.owner.pdf_files, [path.name])
        self.assertFalse(self.owner._loading)
        self.assertFalse(self.owner._load_failed)
        self.assertEqual(self.owner._scan_signature[0][0], str(path))
        self.owner.on_file_select.assert_called_once()
        self.assertIsNone(self.owner._file_worker_request)

    def test_destroy_cancels_timer_invalidates_tokens_and_discards_pending_work(self):
        frame = pdf_panel.PdfPanel.__new__(pdf_panel.PdfPanel)
        frame.__dict__.update(vars(self.owner))
        frame._poll_id = 'scheduled-poll'
        frame._pending_file_load = ('pending',)
        frame._pending_preview = ('pending',)
        with mock.patch.object(pdf_panel.ttk.Frame, 'destroy') as destroy:
            pdf_panel.PdfPanel.destroy(frame)
        destroy.assert_called_once()
        frame.after_cancel.assert_called_once_with('scheduled-poll')
        self.assertTrue(frame._closed)
        self.assertTrue(frame.stop_event.is_set())
        self.assertTrue(frame.print_stop_event.is_set())
        self.assertEqual(frame.load_token, 1)
        self.assertEqual(frame._preview_request_id, 1)
        self.assertIsNone(frame._pending_file_load)
        self.assertIsNone(frame._pending_preview)

    def test_explicit_report_does_not_read_mupdf_while_preview_runs(self):
        self.owner._preview_worker_request = 1
        with mock.patch.object(pdf_panel, 'build_project_report') as build:
            result = pdf_panel.PdfPanel.make_report(self.owner, show=False)
        self.assertIsNone(result)
        build.assert_not_called()

    def test_preview_and_file_load_share_disk_lifecycle_without_overlap(self):
        self.make_preview()
        self.owner.render_pdf_page()
        self.owner.load_file_list()
        self.assertEqual(len(self.jobs), 1)
        with mock.patch.object(pdf_panel.ImageTk, 'PhotoImage') as photo:
            self.run_job()
        photo.assert_not_called()
        self.assertEqual(len(self.jobs), 2)
        self.assertEqual(self.owner._file_worker_request, ('load', 1))


if __name__ == '__main__':
    unittest.main()
