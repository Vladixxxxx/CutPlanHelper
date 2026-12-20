"""Headless catalog controller regressions: AST methods and synthetic paths only."""
import ast
import copy
import logging
from pathlib import Path
import sys
import tempfile
import threading
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
TESTS = ROOT / 'tests'
if str(TESTS) not in sys.path:
    sys.path.insert(0, str(TESTS))
from test_file_safety import load_index_module


def method(name, namespace):
    source = ROOT / 'ui.py'
    tree = ast.parse(source.read_text(encoding='utf-8'), filename=str(source))
    owner = next(node for node in tree.body
                 if isinstance(node, ast.ClassDef) and node.name == 'RadanApp')
    node = copy.deepcopy(next(node for node in owner.body
                              if isinstance(node, ast.FunctionDef) and node.name == name))
    scope = dict(namespace)
    exec(compile(ast.Module(body=[node], type_ignores=[]), str(source), 'exec'), scope)
    return scope[name]


def variable(value):
    return types.SimpleNamespace(get=mock.Mock(return_value=value), set=mock.Mock())


class CatalogControllerTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='catalog-controller-')
        self.addCleanup(self.temp.cleanup)
        self.index = load_index_module(Path(self.temp.name) / 'files_index.json')
        self.messages = mock.Mock()
        self.threads = types.SimpleNamespace(Thread=mock.Mock())
        self.old = {'old': ['old.sym']}
        self.app = types.SimpleNamespace(
            cfg={'sym_auto_update_interval': 60},
            global_file_index=self.old,
            _catalog_after_id=None,
            _catalog_closed=False,
            _catalog_rescan_requested=False,
            _index_automatic=False,
            _index_scan_root='',
            _index_failed_roots=set(),
            index_scanning=False,
            index_stop=threading.Event(),
            search_drive=variable('synthetic-root'),
            sym_auto_update_var=variable(True),
            btn_update_index=mock.Mock(),
            index_status_var=mock.Mock(),
            after=mock.Mock(return_value='timer-id'),
            after_cancel=mock.Mock(),
            _update_index_thread=mock.Mock(),
            _refresh_catalog_views=mock.Mock(),
            _persist=mock.Mock(),
            _cancel_first_tab_check=mock.Mock(),
            destroy=mock.Mock(),
        )
        namespace = {
            'file_index': self.index,
            'messagebox': self.messages,
            'logging': logging,
            'threading': self.threads,
            'tk': types.SimpleNamespace(TclError=RuntimeError),
            'ui_style': types.SimpleNamespace(C_WARNING='warning', C_DANGER='danger'),
        }
        for name in (
                '_cancel_catalog_timer', '_catalog_poll_delay', '_schedule_catalog_refresh',
                '_automatic_catalog_refresh', '_on_catalog_folder_changed',
                '_on_catalog_auto_changed', '_start_catalog_refresh', 'update_index',
                '_update_index_done', 'on_closing'):
            setattr(self.app, name, types.MethodType(method(name, namespace), self.app))

    def test_poll_interval_defaults_to_six_hours_without_hour_clamp(self):
        for value, expected in ((60, 60000), ('90', 90000), (0, 15000),
                                (-5, 15000), (21600, 21600000), (999999, 999999000),
                                (None, 21600000), ('invalid', 21600000)):
            self.app.cfg['sym_auto_update_interval'] = value
            self.assertEqual(self.app._catalog_poll_delay(), expected)

    def test_rescheduling_cancels_previous_timer(self):
        self.app._catalog_after_id = 'previous'
        self.app._schedule_catalog_refresh(delay=1500)
        self.app.after_cancel.assert_called_once_with('previous')
        self.app.after.assert_called_once_with(1500, self.app._automatic_catalog_refresh)
        self.assertEqual(self.app._catalog_after_id, 'timer-id')

    def test_disabled_or_closed_catalog_does_not_schedule(self):
        self.app.sym_auto_update_var.get.return_value = False
        self.app._schedule_catalog_refresh()
        self.app.after.assert_not_called()
        self.app.sym_auto_update_var.get.return_value = True
        self.app._catalog_closed = True
        self.app._schedule_catalog_refresh()
        self.app.after.assert_not_called()

    def test_automatic_tick_starts_one_background_refresh(self):
        self.app._start_catalog_refresh = mock.Mock()
        self.app._schedule_catalog_refresh = mock.Mock()
        self.app._automatic_catalog_refresh()
        self.app._start_catalog_refresh.assert_called_once_with(automatic=True)
        self.app._schedule_catalog_refresh.assert_called_once_with()

    def test_busy_or_empty_root_is_not_scanned_by_automatic_tick(self):
        self.app._start_catalog_refresh = mock.Mock()
        self.app._schedule_catalog_refresh = mock.Mock()
        self.app.index_scanning = True
        self.app._automatic_catalog_refresh()
        self.app._start_catalog_refresh.assert_not_called()
        self.app.index_scanning = False
        self.app.search_drive.get.return_value = ''
        self.app._automatic_catalog_refresh()
        self.app._start_catalog_refresh.assert_not_called()
        self.assertEqual(self.app._schedule_catalog_refresh.call_count, 2)

    def test_disabled_or_closed_tick_does_not_restart(self):
        self.app._start_catalog_refresh = mock.Mock()
        self.app._schedule_catalog_refresh = mock.Mock()
        self.app.sym_auto_update_var.get.return_value = False
        self.app._automatic_catalog_refresh()
        self.app.sym_auto_update_var.get.return_value = True
        self.app._catalog_closed = True
        self.app._automatic_catalog_refresh()
        self.app._start_catalog_refresh.assert_not_called()
        self.app._schedule_catalog_refresh.assert_not_called()

    def test_start_does_not_probe_directories_in_tk_thread(self):
        with mock.patch('os.path.isdir', side_effect=AssertionError('No UI filesystem probe')), \
             mock.patch('os.walk', side_effect=AssertionError('No UI directory walk')):
            self.app._start_catalog_refresh(automatic=True)
        self.assertTrue(self.app.index_scanning)
        self.assertTrue(self.app._index_automatic)
        self.assertEqual(self.app._index_scan_root, 'synthetic-root')
        self.threads.Thread.assert_called_once_with(
            target=self.app._update_index_thread, args=('synthetic-root',), daemon=True)
        self.threads.Thread.return_value.start.assert_called_once_with()
        self.messages.showwarning.assert_not_called()

    def test_manual_start_without_root_warns_without_worker(self):
        self.app.search_drive.get.return_value = ''
        self.app._start_catalog_refresh(automatic=False)
        self.threads.Thread.assert_not_called()
        self.messages.showwarning.assert_called_once()
        self.assertFalse(self.app.index_scanning)

    def test_folder_change_cancels_current_scan_and_requests_fresh_root(self):
        self.app.index_scanning = True
        self.app._schedule_catalog_refresh = mock.Mock()
        self.app._on_catalog_folder_changed()
        self.assertTrue(self.app.index_stop.is_set())
        self.assertTrue(self.app._catalog_rescan_requested)
        self.app._schedule_catalog_refresh.assert_called_once_with(delay=750)

    def test_disabling_auto_stops_only_an_automatic_worker(self):
        self.app.index_scanning = True
        self.app._index_automatic = True
        self.app.sym_auto_update_var.get.return_value = False
        self.app._catalog_after_id = 'previous'
        self.app._on_catalog_auto_changed()
        self.assertTrue(self.app.index_stop.is_set())
        self.assertIsNone(self.app._catalog_after_id)
        self.app.index_stop.clear()
        self.app._index_automatic = False
        self.app._on_catalog_auto_changed()
        self.assertFalse(self.app.index_stop.is_set())

    def test_update_button_cancels_busy_scan_instead_of_starting_another(self):
        self.app.index_scanning = True
        self.app.update_index()
        self.assertTrue(self.app.index_stop.is_set())
        self.threads.Thread.assert_not_called()
        self.app.btn_update_index.config.assert_called_once_with(
            text='Останавливаю...', state='disabled')

    def test_completion_accumulates_and_saves_before_publishing(self):
        self.app.index_scanning = True
        self.app._index_automatic = True
        incoming = {'new': ['new.sym']}
        expected = {'old': ['old.sym'], 'new': ['new.sym']}

        def save(value):
            self.assertIs(self.app.global_file_index, self.old)
            self.assertEqual(value, expected)
            self.app._refresh_catalog_views.assert_not_called()
            return True

        with mock.patch.object(self.index, 'save_index', side_effect=save):
            self.app._update_index_done(incoming, None)
        self.assertEqual(self.app.global_file_index, expected)
        self.assertEqual(self.old, {'old': ['old.sym']})
        self.assertEqual(incoming, {'new': ['new.sym']})
        self.app._refresh_catalog_views.assert_called_once_with()
        self.messages.showinfo.assert_not_called()
        self.messages.showerror.assert_not_called()

    def test_no_new_paths_does_not_rewrite_or_rebuild_catalog(self):
        with mock.patch.object(self.index, 'save_index') as save:
            self.app._update_index_done({'old': ['old.sym']}, None)
        save.assert_not_called()
        self.assertIs(self.app.global_file_index, self.old)
        self.app._refresh_catalog_views.assert_not_called()

    def test_smaller_snapshot_preserves_previous_files(self):
        self.app.global_file_index = {'old': ['old.sym'], 'new': ['new.sym']}
        original = self.app.global_file_index
        with mock.patch.object(self.index, 'save_index') as save:
            self.app._update_index_done({'new': ['new.sym']}, None)
        save.assert_not_called()
        self.assertIs(self.app.global_file_index, original)

    def test_late_cancel_and_changed_root_never_commit(self):
        self.app.index_stop.set()
        with mock.patch.object(self.index, 'save_index') as save:
            self.app._update_index_done({'new': ['new.sym']}, None)
        save.assert_not_called()
        self.assertIs(self.app.global_file_index, self.old)
        self.app._index_scan_root = 'previous-root'
        with mock.patch.object(self.index, 'save_index') as save:
            self.app._update_index_done({'new': ['new.sym']}, None)
        save.assert_not_called()
        self.assertIs(self.app.global_file_index, self.old)

    def test_auto_failure_retains_catalog_without_modal_dialog(self):
        self.app._index_automatic = True
        with mock.patch.object(self.index, 'save_index') as save:
            self.app._update_index_done(None, 'unavailable')
        save.assert_not_called()
        self.assertIs(self.app.global_file_index, self.old)
        self.messages.showerror.assert_not_called()

    def test_save_failure_does_not_publish_or_refresh(self):
        with mock.patch.object(self.index, 'save_index', return_value=False):
            self.app._update_index_done({'new': ['new.sym']}, None)
        self.assertIs(self.app.global_file_index, self.old)
        self.app._refresh_catalog_views.assert_not_called()
        self.messages.showerror.assert_called_once()

    def test_manual_addition_during_scan_is_not_lost(self):
        self.app.global_file_index = {'old': ['old.sym'], 'manual': ['manual.sym']}
        with mock.patch.object(self.index, 'save_index', return_value=True):
            self.app._update_index_done({'new': ['new.sym']}, None)
        self.assertEqual(self.app.global_file_index, {
            'old': ['old.sym'], 'manual': ['manual.sym'], 'new': ['new.sym']})

    def test_pending_root_refresh_is_queued_after_cancelled_worker(self):
        self.app._catalog_rescan_requested = True
        self.app._schedule_catalog_refresh = mock.Mock()
        self.app._update_index_done(None, None, cancelled=True)
        self.assertFalse(self.app._catalog_rescan_requested)
        self.app._schedule_catalog_refresh.assert_called_once_with(delay=250)

    def test_close_cancels_timer_and_worker_before_destroy(self):
        self.app._catalog_after_id = 'previous'
        self.app.index_scanning = True
        self.app.on_closing()
        self.assertTrue(self.app._catalog_closed)
        self.assertTrue(self.app.index_stop.is_set())
        self.app.after_cancel.assert_called_once_with('previous')
        self.app._persist.assert_called_once_with()
        self.app.destroy.assert_called_once_with()


class CatalogUiStructureTests(unittest.TestCase):
    def test_panel_and_search_use_shared_catalog_variables(self):
        source = (ROOT / 'ui.py').read_text(encoding='utf-8')
        tree = ast.parse(source)
        calls = [node for node in ast.walk(tree) if isinstance(node, ast.Call)
                 and isinstance(node.func, ast.Name) and node.func.id == 'SymPanel']
        self.assertEqual(len(calls), 1)
        keywords = {keyword.arg: keyword.value for keyword in calls[0].keywords}
        self.assertEqual(set(keywords), {
            'catalog_getter', 'refresh_catalog', 'folder_var',
            'catalog_status_var', 'auto_update_var', 'pending_getter'})
        self.assertEqual(keywords['folder_var'].attr, 'search_drive')
        self.assertEqual(keywords['auto_update_var'].attr, 'sym_auto_update_var')
        self.assertEqual(keywords['catalog_status_var'].attr, 'index_status_var')
        self.assertEqual(keywords['pending_getter'].attr, '_pending_link_names')
        self.assertIsInstance(keywords['catalog_getter'], ast.Lambda)
        self.assertEqual(keywords['catalog_getter'].body.attr, 'global_file_index')
        self.assertNotIn('ОБНОВИТЬ ИНДЕКС СЕРВЕРА', source)


if __name__ == '__main__':
    unittest.main()
