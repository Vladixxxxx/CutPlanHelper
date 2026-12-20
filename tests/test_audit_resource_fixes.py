"""Audit resource fixes on private data; no GUI, server or real printer access."""
import ctypes
import io
import logging
import os
from pathlib import Path
import sys
import tempfile
import threading
import types
import unittest
from unittest import mock
import weakref
import zipfile

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
_IMPORT_STORAGE = tempfile.TemporaryDirectory(prefix='cutplan-resource-import-')
os.environ.setdefault('CUTPLAN_DATA_DIR', str(Path(_IMPORT_STORAGE.name) / 'data'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', str(Path(_IMPORT_STORAGE.name) / 'Templates'))
import config_store
import excel_parser
import file_index
import main
import print_adapter


class PrivateFilesTest(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory(prefix='cutplan-resource-test-')
        self.addCleanup(directory.cleanup)
        self.directory = Path(directory.name)


class ExcelArchiveCleanupTests(PrivateFilesTest):
    def setUp(self):
        super().setUp()
        self.source = self.directory / 'source.xlsx'
        with zipfile.ZipFile(str(self.source), 'w') as archive:
            archive.writestr('xl/workbook.xml', b'<workbook/>')
            archive.writestr('xl/SharedStrings.xml', b'<sst/>')
        self.before = self.source.read_bytes()
        self.created = []
        original_mkstemp = tempfile.mkstemp

        def private_temp(**kwargs):
            kwargs['dir'] = str(self.directory)
            descriptor, path = original_mkstemp(**kwargs)
            self.created.append(path)
            return descriptor, path

        patcher = mock.patch.object(excel_parser.tempfile, 'mkstemp', side_effect=private_temp)
        patcher.start()
        self.addCleanup(patcher.stop)

    def assert_failed_cleanly(self, result):
        self.assertEqual(result, (str(self.source), None))
        self.assertEqual(self.source.read_bytes(), self.before)
        self.assertEqual(len(self.created), 1)
        self.assertFalse(Path(self.created[0]).exists())

    def test_read_failure_removes_partial_archive_and_reports_original_path(self):
        original_read = zipfile.ZipFile.read

        def fail_after_first_entry(archive, name, *args, **kwargs):
            if name == 'xl/SharedStrings.xml':
                raise OSError('synthetic entry read failure')
            return original_read(archive, name, *args, **kwargs)

        with mock.patch.object(zipfile.ZipFile, 'read', new=fail_after_first_entry), self.assertLogs(level='WARNING') as logs:
            result = excel_parser.fix_excel_archive(str(self.source))
        self.assert_failed_cleanly(result)
        self.assertIn(str(self.source), logs.output[0])
        self.assertIn('synthetic entry read failure', logs.output[0])

    def test_writer_creation_failure_removes_mkstemp_file(self):
        original_zip = zipfile.ZipFile

        def zip_factory(path, mode, *args, **kwargs):
            if mode == 'w':
                raise OSError('synthetic writer open failure')
            return original_zip(path, mode, *args, **kwargs)

        with mock.patch.object(zipfile, 'ZipFile', side_effect=zip_factory), self.assertLogs(level='WARNING'):
            result = excel_parser.fix_excel_archive(str(self.source))
        self.assert_failed_cleanly(result)

    def test_writer_close_failure_also_removes_closed_output(self):
        class BrokenWriter(zipfile.ZipFile):
            def close(archive):
                first_close = archive.mode == 'w' and archive.fp is not None
                super().close()
                if first_close:
                    raise OSError('synthetic writer close failure')

        with mock.patch.object(zipfile, 'ZipFile', BrokenWriter), self.assertLogs(level='WARNING'):
            result = excel_parser.fix_excel_archive(str(self.source))
        self.assert_failed_cleanly(result)

    def test_success_transfers_temp_ownership_instead_of_deleting_output(self):
        with mock.patch.object(excel_parser.logging, 'warning') as warning:
            fixed, owned = excel_parser.fix_excel_archive(str(self.source))
        self.assertEqual((fixed, owned), (self.created[0], self.created[0]))
        self.assertTrue(Path(fixed).is_file())
        with zipfile.ZipFile(fixed) as archive:
            self.assertEqual(set(archive.namelist()), {'xl/workbook.xml', 'xl/sharedStrings.xml'})
            self.assertEqual(archive.read('xl/sharedStrings.xml'), b'<sst/>')
        warning.assert_not_called()
        self.assertEqual(self.source.read_bytes(), self.before)

    def test_regular_archive_is_silent_and_needs_no_temp(self):
        normal = self.directory / 'normal.xlsx'
        with zipfile.ZipFile(str(normal), 'w') as archive:
            archive.writestr('xl/sharedStrings.xml', '<sst/>')
        with mock.patch.object(excel_parser.logging, 'warning') as warning:
            self.assertEqual(excel_parser.fix_excel_archive(str(normal)), (str(normal), None))
        self.assertEqual(self.created, [])
        warning.assert_not_called()

    def test_failed_cleanup_is_logged_without_masking_repair_failure(self):
        with mock.patch.object(zipfile.ZipFile, 'read', side_effect=OSError('read failed')), \
                mock.patch.object(excel_parser.os, 'remove', side_effect=PermissionError('cleanup denied')), \
                self.assertLogs(level='WARNING') as logs:
            result = excel_parser.fix_excel_archive(str(self.source))
        self.assertEqual(result, (str(self.source), None))
        self.assertEqual(self.source.read_bytes(), self.before)
        self.assertEqual(len(logs.output), 2)
        self.assertIn('cleanup denied', logs.output[1])
        self.assertIn(self.created[0], logs.output[1])


class JsonListDiagnosticsTests(PrivateFilesTest):
    def test_missing_list_is_normal_and_returns_a_new_defaults_list(self):
        defaults = ['fallback']
        with mock.patch.object(config_store.logging, 'warning') as warning:
            value = config_store.load_json_list(str(self.directory / 'absent.json'), defaults)
        self.assertEqual(value, defaults)
        self.assertIsNot(value, defaults)
        warning.assert_not_called()

    def test_valid_list_is_loaded_without_a_warning_or_write(self):
        path = self.directory / 'materials.json'
        data = '["нерж.", "оцинк."]'.encode('utf-8')
        path.write_bytes(data)
        with mock.patch.object(config_store.logging, 'warning') as warning:
            self.assertEqual(config_store.load_json_list(str(path), []), ['нерж.', 'оцинк.'])
        warning.assert_not_called()
        self.assertEqual(path.read_bytes(), data)

    def test_bad_json_encoding_and_schema_warn_and_preserve_input(self):
        path = self.directory / 'materials.json'
        for data in (b'{broken', b'\xff', b'{}', b'null', b'42', b'"string"'):
            with self.subTest(data=data):
                path.write_bytes(data)
                with self.assertLogs(level='WARNING') as logs:
                    value = config_store.load_json_list(str(path), ['fallback'])
                self.assertEqual(value, ['fallback'])
                self.assertEqual(path.read_bytes(), data)
                self.assertEqual(len(logs.output), 1)
                self.assertIn(str(path), logs.output[0])
                if data in (b'{}', b'null', b'42', b'"string"'):
                    self.assertIn('список JSON', logs.output[0])

    def test_access_denied_is_not_silently_treated_as_missing(self):
        path = str(self.directory / 'extras.json')
        with mock.patch('config_store.open', create=True, side_effect=PermissionError('synthetic access denied')), \
                self.assertLogs(level='WARNING') as logs:
            self.assertEqual(config_store.load_json_list(path, ['fallback']), ['fallback'])
        self.assertIn(path, logs.output[0])
        self.assertIn('synthetic access denied', logs.output[0])

    def test_new_base_default_does_not_override_a_saved_user_setting(self):
        self.assertEqual(config_store.DEFAULT_CONFIG['base_copy_dir'], r'D:\Оптимальные раскладки\2026')
        path = self.directory / 'config.json'
        original = b'{"base_copy_dir": "USER CHOICE", "workflow_version": 2}'
        path.write_bytes(original)
        with mock.patch.object(config_store, 'CONFIG_FILE', str(path)):
            self.assertEqual(config_store.load_config()['base_copy_dir'], 'USER CHOICE')
        self.assertEqual(path.read_bytes(), original)


class ProgressDiagnosticsTests(unittest.TestCase):
    def test_repeated_callback_failure_logs_once_and_returns_the_full_scan(self):
        files = ['LR %d.sym' % index for index in range(1, 601)]
        progress = mock.Mock(side_effect=RuntimeError('synthetic progress failure'))
        with mock.patch.object(file_index.os, 'walk', return_value=[('mock-root', [], files)]), \
                self.assertLogs(level='WARNING') as logs:
            result = file_index.scan_server('mock-root', progress=progress)
        self.assertEqual(file_index.count_files(result), 600)
        self.assertEqual(progress.call_count, 3)
        self.assertEqual(len(logs.output), 1)
        self.assertIn('mock-root', logs.output[0])
        self.assertIn('synthetic progress failure', logs.output[0])

    def test_failing_progress_does_not_swallow_scan_cancellation(self):
        stop = threading.Event()
        files = ['LR %d.sym' % index for index in range(1, 402)]

        def progress(*args):
            stop.set()
            raise RuntimeError('UI closed')

        with mock.patch.object(file_index.os, 'walk', return_value=[('mock-root', [], files)]), \
                self.assertLogs(level='WARNING'), self.assertRaises(file_index.ScanCancelled):
            file_index.scan_server('mock-root', stop_event=stop, progress=progress)


class FileLoggingTests(PrivateFilesTest):
    def setUp(self):
        super().setUp()
        self.root = logging.getLogger()
        self.saved_handlers = list(self.root.handlers)
        self.saved_level, self.saved_disabled = self.root.level, self.root.disabled
        for handler in self.saved_handlers:
            self.root.removeHandler(handler)
        self.root.setLevel(logging.ERROR)
        self.root.disabled = False
        self.messages = io.StringIO()
        self.console = logging.StreamHandler(self.messages)
        self.root.addHandler(self.console)
        self.path = self.directory / 'radan.log'
        self.patch_log = mock.patch.object(config_store, 'LOG_FILE', str(self.path))
        self.patch_log.start()

    def tearDown(self):
        self.patch_log.stop()
        for handler in list(self.root.handlers):
            self.root.removeHandler(handler)
            if handler not in self.saved_handlers:
                handler.close()
        for handler in self.saved_handlers:
            self.root.addHandler(handler)
        self.root.setLevel(self.saved_level)
        self.root.disabled = self.saved_disabled
        super().tearDown()

    def test_preexisting_handler_does_not_prevent_file_output_and_repeated_setup_is_idempotent(self):
        self.assertTrue(main._setup_logging())
        first_handlers = list(self.root.handlers)
        self.assertTrue(main._setup_logging())
        self.assertEqual(self.root.handlers, first_handlers)
        self.assertIn(self.console, self.root.handlers)
        logging.info('единственная запись 123')
        self.assertEqual(self.path.read_text(encoding='utf-8').count('единственная запись 123'), 1)
        self.assertIn('единственная запись 123', self.messages.getvalue())

    def test_existing_file_handler_for_the_same_path_is_reused(self):
        external = logging.FileHandler(str(self.path), encoding='utf-8')
        self.root.addHandler(external)
        self.assertTrue(main._setup_logging())
        files = [handler for handler in self.root.handlers if isinstance(handler, logging.FileHandler)]
        self.assertEqual(files, [external])
        logging.warning('reused file handler')
        self.assertEqual(self.path.read_text(encoding='utf-8').count('reused file handler'), 1)

    def test_new_path_replaces_only_owned_file_handler_after_successful_open(self):
        unrelated = logging.FileHandler(str(self.directory / 'external.log'), encoding='utf-8')
        self.root.addHandler(unrelated)
        self.assertTrue(main._setup_logging())
        previous = next(handler for handler in self.root.handlers if getattr(handler, '_cutplan_file_handler', False))
        next_path = self.directory / 'next.log'
        with mock.patch.object(config_store, 'LOG_FILE', str(next_path)):
            self.assertTrue(main._setup_logging())
            self.assertTrue(main._setup_logging())
        self.assertNotIn(previous, self.root.handlers)
        self.assertIsNone(previous.stream)
        self.assertIn(unrelated, self.root.handlers)
        self.assertIsNotNone(unrelated.stream)
        self.assertFalse(unrelated.stream.closed)
        logging.info('new target')
        self.assertEqual(next_path.read_text(encoding='utf-8').count('new target'), 1)
        self.assertNotIn('new target', self.path.read_text(encoding='utf-8'))

    def test_file_open_failure_is_visible_and_preserves_existing_handlers(self):
        self.assertTrue(main._setup_logging())
        previous = list(self.root.handlers)
        bad_path = self.directory / 'missing-folder' / 'radan.log'
        with mock.patch.object(config_store, 'LOG_FILE', str(bad_path)):
            self.assertFalse(main._setup_logging())
        self.assertEqual(self.root.handlers, previous)
        self.assertIn(str(bad_path), self.messages.getvalue())
        self.assertIn('Файл журнала недоступен', self.path.read_text(encoding='utf-8'))
        self.assertFalse(bad_path.exists())

    def test_file_failure_without_handlers_installs_one_fallback(self):
        self.root.removeHandler(self.console)
        self.console.close()
        bad_path = self.directory / 'missing-folder' / 'radan.log'
        with mock.patch.object(config_store, 'LOG_FILE', str(bad_path)), mock.patch.object(sys, 'stderr', self.messages):
            self.assertFalse(main._setup_logging())
            self.assertFalse(main._setup_logging())
        self.assertEqual(len(self.root.handlers), 1)
        self.assertIn('Файл журнала недоступен', self.messages.getvalue())

    def test_corrupt_list_really_reaches_the_utf8_file_log(self):
        path = self.directory / 'materials.json'
        path.write_bytes(b'{BAD JSON')
        self.assertTrue(main._setup_logging())
        self.assertEqual(config_store.load_json_list(str(path), ['DEFAULT']), ['DEFAULT'])
        text = self.path.read_text(encoding='utf-8')
        self.assertIn(str(path), text)
        self.assertIn('WARNING', text)
        self.assertIn('по умолчанию', text)
        self.assertEqual(path.read_bytes(), b'{BAD JSON')


class RasterLifetimeTests(unittest.TestCase):
    def render_case(self, pages=1, fail_conversion=False, cancel=False, fail_gdi=False):
        from PIL import Image
        original_frombytes = Image.frombytes
        original_buffer = ctypes.create_string_buffer
        pix_refs, image_refs, buffer_refs, closed, draws = [], [], [], [], []
        test = self
        stop = threading.Event()

        class Pix:
            width, height = 2, 2
            samples = bytes([255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 255])

        def make_pixmap(**kwargs):
            pix = Pix()
            pix_refs.append(weakref.ref(pix))
            return pix

        class TrackedImage:
            def __init__(self, image):
                self.image = image

            def tobytes(self, *args):
                test.assertTrue(all(reference() is None for reference in pix_refs))
                if fail_conversion:
                    raise MemoryError('synthetic BGRX conversion failure')
                return self.image.tobytes(*args)

            def close(self):
                self.image.close()
                closed.append(True)

        def make_image(*args):
            image = TrackedImage(original_frombytes(*args))
            image_refs.append(weakref.ref(image))
            return image

        def make_buffer(pixels):
            test.assertTrue(all(reference() is None for reference in pix_refs + image_refs))
            buffer = original_buffer(pixels)
            buffer_refs.append(weakref.ref(buffer))
            return buffer

        def raster(*args):
            test.assertTrue(all(reference() is None for reference in pix_refs + image_refs))
            test.assertIsNotNone(buffer_refs[-1]())
            header = args[10]._obj.bmiHeader
            test.assertEqual((header.biWidth, header.biHeight, header.biBitCount, header.biSizeImage), (2, -2, 32, 16))
            test.assertEqual(ctypes.string_at(args[9], 16), bytes([0, 0, 255, 0, 0, 255, 0, 0, 255, 0, 0, 0, 255, 255, 255, 0]))
            caller = sys._getframe(1)
            try:
                test.assertIsNone(caller.f_locals.get('pixels'))
            finally:
                del caller
            draws.append(True)
            if cancel:
                stop.set()
            return 0 if fail_gdi else 2

        backend = print_adapter.WindowsPrintBackend.__new__(print_adapter.WindowsPrintBackend)
        backend.gdi = types.SimpleNamespace(SetStretchBltMode=mock.Mock(return_value=3),
                                           SetBrushOrgEx=mock.Mock(return_value=1), StretchDIBits=raster)
        page = types.SimpleNamespace(rect=types.SimpleNamespace(width=200, height=100), get_pixmap=make_pixmap)
        with mock.patch.object(Image, 'frombytes', new=make_image), \
                mock.patch.object(ctypes, 'create_string_buffer', new=make_buffer):
            for _index in range(pages):
                try:
                    backend._draw_page(501, page, 300, 400, 100, 100, stop)
                except (MemoryError, print_adapter.PrintCancelled, RuntimeError):
                    if not (fail_conversion or cancel or fail_gdi):
                        raise
                    traceback = sys.exc_info()[2]
                    while traceback.tb_frame.f_code.co_name != '_draw_page':
                        traceback = traceback.tb_next
                    self.assertIsNone(traceback.tb_frame.f_locals.get('pix'))
                    self.assertIsNone(traceback.tb_frame.f_locals.get('image'))
                    self.assertIsNone(traceback.tb_frame.f_locals.get('pixels'))
                    self.assertIsNone(traceback.tb_frame.f_locals.get('buffer'))
                    del traceback
                else:
                    self.assertFalse(fail_conversion or cancel or fail_gdi)
                # Immediate release is checked without gc.collect(): no cast/_objects cycle.
                self.assertTrue(all(reference() is None for reference in buffer_refs))
        self.assertEqual(len(closed), pages)
        self.assertEqual(len(draws), 0 if fail_conversion else pages)
        if not fail_conversion:
            self.assertEqual(backend.gdi.SetStretchBltMode.call_count, pages * 2)
            self.assertEqual(backend.gdi.SetBrushOrgEx.call_count, pages * 2)

    def test_40_pages_release_each_raster_immediately_with_identical_bgrx(self):
        self.render_case(pages=40)

    def test_conversion_failure_closes_image_and_drops_intermediate_references(self):
        self.render_case(fail_conversion=True)

    def test_cancellation_after_raster_releases_buffer_and_restores_gdi(self):
        self.render_case(cancel=True)

    def test_gdi_error_releases_buffer_even_while_exception_frame_is_alive(self):
        self.render_case(fail_gdi=True)


if __name__ == '__main__':
    unittest.main()
