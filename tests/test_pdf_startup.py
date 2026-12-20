"""Initial PDF-load regressions: real private PDFs, no Tk, server or user data.

The application lifecycle test executes the actual startup calls extracted from
RadanApp.__init__; unrelated Tk/storage initialization is deliberately omitted.
Workers are run to completion while the remaining tabs are still being built.
"""
import ast
from contextlib import ExitStack
import copy
import json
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
_IMPORT_STORAGE = tempfile.TemporaryDirectory(prefix='cph-pdf-startup-import-')
os.environ.setdefault('CUTPLAN_DATA_DIR', os.path.join(_IMPORT_STORAGE.name, 'data'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', os.path.join(_IMPORT_STORAGE.name, 'Templates'))
import config_store
import fitz
import pdf_panel
import ui_safe

REAL_THREAD = threading.Thread


def startup_method(bind=None, drain=None, early_bind=True):
    """Execute production startup ordering without constructing a real Tk root."""
    path = ROOT / 'ui.py'
    tree = ast.parse(path.read_text(encoding='utf-8-sig'), filename=str(path))
    owner = next(node for node in tree.body
                 if isinstance(node, ast.ClassDef) and node.name == 'RadanApp')
    node = copy.deepcopy(next(node for node in owner.body
                              if isinstance(node, ast.FunctionDef) and node.name == '__init__'))
    calls = {'bind_window', 'drain_pending', '_init_first_tab_state',
             'create_widgets', '_schedule_ui_drain'}
    def relevant(statement):
        if isinstance(statement, ast.ImportFrom) and statement.module == 'ui_safe':
            return True
        for value in ast.walk(statement):
            if isinstance(value, ast.Call):
                name = (value.func.id if isinstance(value.func, ast.Name) else
                        value.func.attr if isinstance(value.func, ast.Attribute) else '')
                if name in calls:
                    return True
        return False
    node.body = [statement for statement in node.body if relevant(statement)]
    if not early_bind:
        # Model the former startup order in memory; keep the late drain/bind.
        node.body = [statement for statement in node.body
                     if not (isinstance(statement, ast.Expr)
                             and isinstance(statement.value, ast.Call)
                             and isinstance(statement.value.func, ast.Name)
                             and statement.value.func.id == 'bind_window')]
    namespace = {'ui_safe': ui_safe, 'bind_window': bind or getattr(ui_safe, 'bind_window', None),
                 'drain_pending': drain or ui_safe.drain_pending}
    module = ast.Module(body=[node], type_ignores=[])
    exec(compile(module, str(path), 'exec'), namespace)
    return namespace['__init__']


def variable(value=None, **_kwargs):
    result = types.SimpleNamespace(value=value)
    def get():
        if threading.current_thread() is not threading.main_thread():
            raise AssertionError('Tk variable read by a worker')
        return result.value
    def set_(new):
        if threading.current_thread() is not threading.main_thread():
            raise AssertionError('Tk variable changed by a worker')
        result.value = new
    result.get, result.set = get, set_
    return result


class PdfStartupTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory(prefix='cph-pdf-startup-')
        self.addCleanup(work.cleanup)
        self.root = Path(work.name).resolve()
        self.data, self.templates = self.root / 'data', self.root / 'Templates'
        self.data.mkdir()
        self.templates.mkdir()
        self.folder = self.root / 'saved-project'
        self.folder.mkdir()
        self.config = self.data / 'config.json'
        env = mock.patch.dict(os.environ, CUTPLAN_DATA_DIR=str(self.data),
                              CUTPLAN_TEMPLATES_DIR=str(self.templates))
        env.start()
        self.addCleanup(env.stop)
        config_path = mock.patch.object(config_store, 'CONFIG_FILE', str(self.config))
        config_path.start()
        self.addCleanup(config_path.stop)
        previous = ui_safe._dispatcher
        ui_safe._dispatcher = ui_safe._Dispatcher()
        self.addCleanup(setattr, ui_safe, '_dispatcher', previous)
        self.jobs = []
        jobs = self.jobs
        class QueuedThread:
            def __init__(self, target, args=(), daemon=None):
                self.target, self.args = target, args
            def start(self):
                jobs.append(self)
        threads = mock.patch.object(pdf_panel.threading, 'Thread', QueuedThread)
        threads.start()
        self.addCleanup(threads.stop)
        self.constructed = False
        self.delivered = []

    def bind(self, widget):
        helper = getattr(ui_safe, 'bind_window', None)
        self.assertTrue(callable(helper), 'Startup requires ui_safe.bind_window without an early drain')
        return helper(widget)

    def worker(self, target, args=()):
        errors, values = [], []
        def run():
            try:
                values.append(target(*args))
            except Exception as error:
                errors.append(error)
        thread = REAL_THREAD(target=run)
        thread.start()
        thread.join(5)
        self.assertFalse(thread.is_alive(), 'Private worker did not finish')
        return values, errors

    def run_job(self, index):
        job = self.jobs[index]
        _values, errors = self.worker(job.target, job.args)
        self.assertEqual(errors, [])

    def guard_ui(self, *_args, **_kwargs):
        self.assertIs(threading.current_thread(), threading.main_thread())

    def completed_ui(self, *_args, **_kwargs):
        self.guard_ui()
        self.assertTrue(self.constructed, 'PDF callbacks ran before the other tabs existed')
        self.delivered.append('PDF')

    def make_pdf(self):
        path = self.folder / 'P30 saved-project-3.0n.pdf'
        with fitz.open() as doc:
            doc.new_page(width=200, height=100).insert_text((10, 20), 'Number of Sheets: 1')
            doc.save(str(path))
        return path

    def saved_panel(self, saved_folder=None):
        """Use the real PdfPanel constructor, replacing only Tk/font widgets."""
        self.config.write_text(json.dumps({'pdf_last_dir': str(self.folder) if saved_folder is None
                                         else str(saved_folder),
                                          'font_path': str(self.data / 'private-font.ttf')}),
                               encoding='utf-8')
        cfg = config_store.load_config()
        frame = pdf_panel.PdfPanel.__new__(pdf_panel.PdfPanel)
        frame.listbox, frame.canvas, frame.excel_label = mock.Mock(), mock.Mock(), mock.Mock()
        frame.canvas.delete.side_effect = self.guard_ui
        frame.listbox.delete.side_effect = self.guard_ui
        frame.listbox.insert.side_effect = self.guard_ui
        frame.excel_label.config.side_effect = self.completed_ui
        frame._apply_report = mock.Mock(side_effect=self.guard_ui)
        frame.update_current_label = mock.Mock(side_effect=self.guard_ui)
        frame.on_file_select = mock.Mock(side_effect=self.completed_ui)
        frame.after = mock.Mock(side_effect=lambda *_args: (self.guard_ui(), 'poll-timer')[1])
        frame.winfo_exists = mock.Mock(return_value=True)
        with ExitStack() as stack:
            stack.enter_context(mock.patch.object(pdf_panel.ttk.Frame, '__init__', return_value=None))
            stack.enter_context(mock.patch.object(pdf_panel.tk, 'StringVar', side_effect=variable))
            stack.enter_context(mock.patch.object(pdf_panel.tk, 'BooleanVar', side_effect=variable))
            for name in ('load_font_list', 'ensure_font_in_list', 'create_widgets', 'sync_font_controls'):
                stack.enter_context(mock.patch.object(pdf_panel.PdfPanel, name, return_value=None))
            for name in ('load_materials', 'load_extras'):
                stack.enter_context(mock.patch.object(pdf_panel.PdfPanel, name, return_value=[]))
            pdf_panel.PdfPanel.__init__(frame, object(), cfg)
        self.assertEqual(frame.input_dir.get(), str(saved_folder if saved_folder is not None else self.folder))
        return frame

    def startup_with_pdf(self, fail=False):
        app = types.SimpleNamespace(_init_first_tab_state=mock.Mock(),
                                    _schedule_ui_drain=mock.Mock())
        def create_widgets():
            self.assertIs(ui_safe._dispatcher.widget, app,
                          'The dispatcher must accept workers before construction starts')
            app.pdf_panel = self.saved_panel()
            self.assertEqual(len(self.jobs), 1, 'Saved nonempty PDF folder must trigger the initial load')
            self.assertTrue(app.pdf_panel._loading)
            if fail:
                with mock.patch.object(pdf_panel, 'scan_project_pdfs',
                                       side_effect=PermissionError('temporarily offline')):
                    self.run_job(0)
            else:
                self.run_job(0)
            self.assertEqual(app.pdf_panel.pdf_files, [])
            self.assertTrue(app.pdf_panel._loading)
            self.assertEqual(app.pdf_panel._file_worker_request, ('load', 1))
            self.assertGreaterEqual(len(ui_safe._dispatcher.queue), 2)
            self.assertEqual(self.delivered, [])
            self.constructed = True  # Remaining application tabs have now been created.
        app.create_widgets = create_widgets
        startup_method()(app)
        app._schedule_ui_drain.assert_called_once()
        return app.pdf_panel

    def test_bind_accepts_results_without_draining_during_construction(self):
        first, second = object(), object()
        self.bind(first)
        callback = mock.Mock(side_effect=self.guard_ui)
        values, errors = self.worker(ui_safe.ui_call, (first, callback, 'payload'))
        self.assertEqual(errors, [])
        self.assertEqual(values, [True])
        self.assertEqual(len(ui_safe._dispatcher.queue), 1)
        self.bind(second)
        self.assertIs(ui_safe._dispatcher.widget, second)
        self.assertEqual(len(ui_safe._dispatcher.queue), 1)
        callback.assert_not_called()
        ui_safe.drain_pending(second)
        callback.assert_called_once_with('payload')
        self.assertEqual(list(ui_safe._dispatcher.queue), [])

    def test_bind_from_worker_cannot_install_window(self):
        helper = getattr(ui_safe, 'bind_window', None)
        self.assertTrue(callable(helper), 'Missing main-thread-only bind_window')
        widget = mock.Mock()
        _values, errors = self.worker(helper, (widget,))
        self.assertEqual(len(errors), 1)
        self.assertIsInstance(errors[0], RuntimeError)
        self.assertIsNone(ui_safe._dispatcher.widget)
        widget.assert_not_called()
        widget.after.assert_not_called()

    def test_worker_cannot_drain_queued_callbacks(self):
        widget = object()
        self.bind(widget)
        callback = mock.Mock(side_effect=self.guard_ui)
        self.worker(ui_safe.ui_call, (widget, callback, 'queued'))
        _values, errors = self.worker(ui_safe.drain_pending, (widget,))
        self.assertEqual(len(errors), 1)
        self.assertIsInstance(errors[0], RuntimeError)
        callback.assert_not_called()
        self.assertEqual(len(ui_safe._dispatcher.queue), 1)
        ui_safe.drain_pending(widget)
        callback.assert_called_once_with('queued')

    def test_unbound_and_closed_dispatchers_still_reject_worker_results(self):
        callback = mock.Mock()
        with mock.patch.object(ui_safe.logging, 'warning'):
            values, errors = self.worker(ui_safe.ui_call, (object(), callback))
            self.assertEqual((values, errors), ([False], []))
            ui_safe._dispatcher.stop()
            self.bind(object())
            self.assertTrue(ui_safe._dispatcher.closed)
            self.assertIsNone(ui_safe._dispatcher.widget)
            values, errors = self.worker(ui_safe.ui_call, (object(), callback))
        self.assertEqual((values, errors), ([False], []))
        self.assertEqual(list(ui_safe._dispatcher.queue), [])
        callback.assert_not_called()

    def test_app_binds_before_widgets_and_drains_only_after_construction(self):
        self.assertTrue(callable(getattr(ui_safe, 'bind_window', None)), 'Missing startup binding helper')
        events = []
        app = types.SimpleNamespace(_init_first_tab_state=lambda: events.append('state'),
                                    _schedule_ui_drain=lambda: events.append('schedule'))
        actual_bind, actual_drain = ui_safe.bind_window, ui_safe.drain_pending
        def bind(widget):
            # A guarded drain may rebind internally; record the startup attachment only.
            if not self.constructed:
                events.append('bind')
            actual_bind(widget)
        def drain(widget):
            self.assertTrue(self.constructed, 'Production startup drained inside widget construction')
            events.append('drain')
            actual_drain(widget)
        def callback():
            self.guard_ui()
            self.assertTrue(self.constructed)
            events.append('result')
        def create_widgets():
            events.append('widgets-start')
            self.assertIs(ui_safe._dispatcher.widget, app)
            values, errors = self.worker(ui_safe.ui_call, (app, callback))
            self.assertEqual((values, errors), ([True], []))
            self.assertNotIn('result', events)
            self.assertEqual(len(ui_safe._dispatcher.queue), 1)
            self.constructed = True
            events.append('widgets-finish')
        app.create_widgets = create_widgets
        with mock.patch.object(ui_safe, 'bind_window', side_effect=bind), \
                mock.patch.object(ui_safe, 'drain_pending', side_effect=drain):
            startup_method(ui_safe.bind_window, ui_safe.drain_pending)(app)
        self.assertEqual(events, ['state', 'bind', 'widgets-start', 'widgets-finish',
                                  'drain', 'result', 'schedule'])

    def test_saved_folder_pdf_worker_finishes_before_tabs_but_load_and_reload_complete(self):
        path = self.make_pdf()
        before = path.read_bytes()
        frame = self.startup_with_pdf()
        self.assertEqual(frame.pdf_files, [path.name])
        self.assertFalse(frame._loading)
        self.assertFalse(frame._load_failed)
        self.assertIsNone(frame._file_worker_request)
        self.assertEqual(list(ui_safe._dispatcher.queue), [])
        self.assertEqual(frame.file_data[path.name]['source_signature']['path'], os.path.normcase(str(path)))
        frame.load_file_list()
        self.assertEqual(len(self.jobs), 2, 'The completed startup job must not block a manual reload')
        self.run_job(1)
        self.assertTrue(frame._loading)
        ui_safe.drain_pending(frame)
        self.assertFalse(frame._loading)
        self.assertIsNone(frame._file_worker_request)
        self.assertEqual(frame.pdf_files, [path.name])
        self.assertEqual(path.read_bytes(), before)

    def test_startup_worker_error_releases_busy_state_and_allows_successful_reload(self):
        path = self.make_pdf()
        with self.assertLogs(level='ERROR') as logs:
            frame = self.startup_with_pdf(fail=True)
        self.assertIn('temporarily offline', '\n'.join(logs.output))
        self.assertFalse(frame._loading)
        self.assertTrue(frame._load_failed)
        self.assertIsNone(frame._file_worker_request)
        self.assertEqual(frame.pdf_files, [])
        frame.load_file_list()
        self.assertEqual(len(self.jobs), 2)
        self.run_job(1)
        ui_safe.drain_pending(frame)
        self.assertFalse(frame._loading)
        self.assertFalse(frame._load_failed)
        self.assertIsNone(frame._file_worker_request)
        self.assertEqual(frame.pdf_files, [path.name])

    def test_old_startup_order_reproduces_stuck_load_without_changing_source(self):
        self.make_pdf()
        source_before = (ROOT / 'ui.py').read_bytes()
        app = types.SimpleNamespace(_init_first_tab_state=mock.Mock(),
                                    _schedule_ui_drain=mock.Mock())
        def create_widgets():
            self.assertIsNone(ui_safe._dispatcher.widget)
            app.pdf_panel = self.saved_panel()
            self.assertEqual(len(self.jobs), 1)
            self.run_job(0)  # The initial worker finishes BEFORE the former late bind.
            self.assertEqual(list(ui_safe._dispatcher.queue), [])
            self.assertEqual(app.pdf_panel.pdf_files, [])
            self.constructed = True
        app.create_widgets = create_widgets
        with mock.patch.object(ui_safe.logging, 'warning') as warning:
            startup_method(early_bind=False)(app)
        self.assertGreaterEqual(warning.call_count, 2, 'Done and finished callbacks were rejected')
        frame = app.pdf_panel
        self.assertTrue(frame._loading)
        self.assertEqual(frame._file_worker_request, ('load', 1))
        self.assertEqual(frame.pdf_files, [])
        frame.load_file_list()
        self.assertEqual(len(self.jobs), 1, 'A late bind cannot unblock the lost completion')
        self.assertIsNotNone(frame._pending_file_load)
        self.assertEqual((ROOT / 'ui.py').read_bytes(), source_before)

    def test_empty_saved_folder_does_not_start_an_initial_pdf_job(self):
        frame = self.saved_panel(saved_folder='')
        self.assertEqual(self.jobs, [])
        self.assertFalse(frame._loading)
        self.assertIsNone(frame._file_worker_request)
        self.assertEqual(frame.pdf_files, [])


if __name__ == '__main__':
    unittest.main()
