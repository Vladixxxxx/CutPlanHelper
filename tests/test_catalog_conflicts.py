"""Compact SYM catalog UI: in-memory Tk/storage helpers, no actual Tk/files."""
import copy
import importlib.util
from pathlib import Path
import unittest
from unittest.mock import Mock

ROOT = Path(__file__).absolute().parents[1]
HELPER_PATH = ROOT / 'tests' / 'test_sym_panel_catalog.py'
_spec = importlib.util.spec_from_file_location('_catalog_conflict_helpers', str(HELPER_PATH))
helpers = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(helpers)
A = r'C:\catalog\a\190.1.sym'
B = r'C:\catalog\b\190.1.sym'


class CatalogConflictTests(unittest.TestCase):
    def setUp(self):
        self.helper = helpers.CatalogPanelTests(methodName='runTest')
        self.helper.setUp()
        self.scope = self.helper.scope
        self.checked = []
        def check(path, probe=None):
            self.checked.append(path)
            return {'status': 'available', 'label': 'Файл найден и доступен', 'path': path,
                    'message': 'metadata only', 'candidates': [{'path': path, 'available': True, 'error': ''}]}
        self.scope['check_catalog_path'] = Mock(side_effect=check)

    def panel(self, **kwargs):
        return self.helper.panel_class(helpers.Widget(), self.helper.cfg,
                                      catalog_getter=self.helper.getter,
                                      refresh_catalog=self.helper.refresh,
                                      folder_var=self.helper.folder,
                                      catalog_status_var=self.helper.catalog_status,
                                      auto_update_var=self.helper.auto, **kwargs)

    def select(self, panel, path=B):
        return self.helper.select_path(panel, path)

    def test_different_folders_same_code_are_informational_not_conflict(self):
        panel = self.panel()
        repeats = [issue for issue in panel.issues if issue['kind'] == 'дубликат']
        self.assertTrue(repeats)
        self.assertTrue(all(issue['severity'] == 'info' for issue in repeats))
        self.assertEqual(panel.issue_tree.options['height'], 3)
        self.assertEqual(panel.issue_tree.get_children(), ())
        self.assertTrue(all('bad' not in row['tags'] for row in panel.tree.rows.values()))
        self.assertIn('Конфликтов: 0', panel.conflict_summary_var.get())
        self.helper.assert_no_scan_or_autosave()
        self.assertEqual(self.checked, [])

    def test_catalog_state_multiple_saved_variants_marks_paths_as_conflicts(self):
        rows = [{'code': '190.1', 'path': A}, {'code': '190.1', 'path': B}]
        links = {'190.1|01-123-24': {'excel_name': '190.1 (01-123-24)', 'source': 'manual',
                                    'variants': [{'source': 'manual', 'server_name': '190.1', 'server_path': A},
                                                 {'source': 'manual', 'server_name': '190.1', 'server_path': B}]}}
        before = copy.deepcopy((rows, links))
        decorated = self.scope['catalog_state'](rows, links)
        self.assertTrue(all(row['has_conflict'] for row in decorated))
        self.assertTrue(all(row['excel_names'] == ['190.1 (01-123-24)'] for row in decorated))
        self.assertEqual((rows, links), before)
        self.assertEqual(self.checked, [])

    def test_confirmed_unavailable_is_only_marked_after_explicit_metadata_result(self):
        rows = [{'code': '190.1', 'path': A}]
        links = {'190.1|': {'source': 'manual', 'server_name': '190.1', 'server_path': A}}
        before = self.scope['catalog_state'](rows, links)
        self.assertFalse(before[0]['has_conflict'])
        self.assertIn('ещё не проверен', before[0]['catalog_state'])
        key = self.scope['_path_key'](A)
        after = self.scope['catalog_state'](rows, links, {key: {'available': False, 'error': 'offline'}})
        self.assertTrue(after[0]['has_conflict'])
        self.assertIn('Недоступен', after[0]['catalog_state'])
        self.assertEqual(self.checked, [])

    def test_filters_path_name_status_notice_and_restore_hidden_selection(self):
        panel = self.panel()
        self.select(panel)
        panel.filter_var.set('catalog\\b')
        self.assertEqual(len(panel.tree.rows), 1)
        self.assertEqual(panel.current_record()['path'], B)
        panel.filter_var.set('не подтверждено')
        self.assertEqual(len(panel.tree.rows), 2)
        panel.filter_var.set('nothing-matches')
        self.assertEqual(len(panel.tree.rows), 0)
        panel.filter_var.set('')
        self.assertEqual(panel.current_record()['path'], B)
        self.helper.assert_no_scan_or_autosave()

    def test_pending_getter_uses_current_excel_names_and_explicit_empty_stays_empty(self):
        current = ['190.1 (01-123-24)']
        getter = Mock(side_effect=lambda: list(current))
        panel = self.panel(pending_getter=getter)
        dialog = Mock(return_value='dialog')
        self.scope['LinkDialog'] = dialog
        panel.open_link_dialog()
        self.assertEqual(dialog.call_args.args[2], current)
        current[:] = ['new-row']
        panel.open_link_dialog()
        self.assertEqual(dialog.call_args.args[2], ['new-row'])
        panel.open_link_dialog([])
        self.assertEqual(dialog.call_args.args[2], [])
        self.assertEqual(getter.call_count, 2)
        self.helper.assert_no_scan_or_autosave()

    def test_confirm_current_saves_only_selected_exact_path_after_check(self):
        panel = self.panel()
        self.select(panel)
        panel.excel_name_var.set('LR 900.1 [01-123-24]')
        self.assertTrue(panel.confirm_current())
        self.assertEqual(self.checked, [B])
        self.helper.link_store.remember.assert_called_once_with(
            'LR 900.1 [01-123-24]', '190.1', server_path=B, source='manual')
        self.helper.names.remember_alias.assert_not_called()
        self.helper.names.remember_name.assert_not_called()
        self.assertEqual(panel.current_record()['path'], B)

    def test_unavailable_confirmation_cannot_write_memory(self):
        panel = self.panel()
        self.select(panel)
        self.scope['check_catalog_path'].return_value = None
        self.scope['check_catalog_path'].side_effect = lambda path, probe=None: {
            'status': 'unavailable', 'label': 'недоступен', 'message': 'offline',
            'candidates': [{'path': path, 'available': False, 'error': 'offline'}]}
        self.assertFalse(panel.confirm_current())
        self.helper.link_store.remember.assert_not_called()
        self.helper.names.remember_alias.assert_not_called()
        self.helper.messages.showwarning.assert_called_once()

    def test_name_save_failure_not_reported_as_success(self):
        panel = self.panel()
        self.select(panel)
        panel.name_var.set('cannot-save')
        self.helper.names.remember_name = Mock(return_value=None)
        self.assertFalse(panel.save_name())
        self.helper.messages.showerror.assert_called_once()
        self.assertNotIn('Запомнено', panel.status_var.get())

    def test_link_dialog_selects_stored_path_not_first_identical_filename(self):
        self.helper.links.clear()
        self.helper.links['order'] = {'source': 'manual', 'server_name': '190.1', 'server_path': B}
        panel = self.panel()
        dialog = self.helper.link_class(panel, panel.table, ['order'])
        dialog.pending_tree.selection_set('0')
        dialog.on_pick_excel()
        self.assertEqual(dialog.server_tree.selection(), ('s1',))
        self.assertEqual(self.checked, [])

    def test_link_dialog_multiple_variants_never_preselects_first(self):
        self.helper.links.clear()
        self.helper.links['order'] = {'source': 'manual', 'variants': [
            {'source': 'manual', 'server_name': '190.1', 'server_path': A},
            {'source': 'manual', 'server_name': '190.1', 'server_path': B}]}
        panel = self.panel()
        dialog = self.helper.link_class(panel, panel.table, ['order'])
        dialog.pending_tree.selection_set('0')
        dialog.server_tree.selection_set('s0')
        dialog.on_pick_excel()
        self.assertEqual(dialog.server_tree.selection(), ())
        self.assertIn('НЕСКОЛЬКО', dialog.pending_tree.item('0', 'values')[1])
        self.assertEqual(self.checked, [])

    def test_link_dialog_manual_confirmation_notice_safe_and_save_failure_visible(self):
        panel = self.panel()
        original = 'LR 900.1 (01-123-24)'
        dialog = self.helper.link_class(panel, panel.table, [original])
        dialog.pending_tree.selection_set('0')
        dialog.server_tree.selection_set('s1')
        self.assertTrue(dialog.on_pick_server())
        self.assertEqual(self.checked, [B])
        self.helper.link_store.remember.assert_called_once_with(original, '190.1', server_path=B, source='manual')
        self.helper.names.remember_alias.assert_not_called()
        self.helper.names.remember_name.assert_not_called()
        self.helper.link_store.remember = Mock(return_value=None)
        dialog.server_tree.selection_set('s0')
        self.assertFalse(dialog.on_pick_server())
        self.helper.messages.showerror.assert_called_once()

    def test_link_dialog_duplicate_names_keep_the_selected_row_index(self):
        panel = self.panel()
        dialog = self.helper.link_class(panel, panel.table, ['same-order', 'same-order'])
        dialog.pending_tree.selection_set('1')
        dialog.server_tree.selection_set('s1')
        self.assertTrue(dialog.on_pick_server())
        self.assertEqual(dialog.pending_tree.selection(), ('1',))
        self.helper.link_store.remember.assert_called_once_with('same-order', '190.1', server_path=B, source='manual')

    def test_link_dialog_multiple_source_rows_cannot_silently_confirm_first(self):
        panel = self.panel()
        dialog = self.helper.link_class(panel, panel.table, ['first-order', 'second-order'])
        dialog.pending_tree.selection_set(('0', '1'))
        dialog.server_tree.selection_set('s1')
        self.assertFalse(dialog.on_pick_server())
        self.assertEqual(self.checked, [])
        self.helper.link_store.remember.assert_not_called()

    def test_catalog_multiple_paths_cannot_silently_confirm_first(self):
        panel = self.panel()
        panel.tree.selection_set(panel.tree.get_children())
        panel.excel_name_var.set('LR 900.1 (01-123-24)')
        self.assertFalse(panel.confirm_current())
        self.assertEqual(self.checked, [])
        self.helper.link_store.remember.assert_not_called()

    def test_link_dialog_multiple_rows_cannot_silently_forget_first(self):
        panel = self.panel()
        dialog = self.helper.link_class(panel, panel.table, ['first-order', 'second-order'])
        dialog.pending_tree.selection_set(('0', '1'))
        self.assertFalse(dialog.forget())
        self.helper.link_store.forget.assert_not_called()
        self.helper.messages.showwarning.assert_called_once()

    def test_explicit_forget_variant_propagates_failure(self):
        panel = self.panel()
        dialog = self.helper.link_class(panel, panel.table, ['order'])
        dialog.pending_tree.selection_set('0')
        dialog.server_tree.selection_set('s1')
        self.helper.link_store.forget = Mock(return_value=False)
        self.assertFalse(dialog.forget(variant_only=True))
        self.helper.link_store.forget.assert_called_once_with('order', server_path=B)
        self.helper.messages.showerror.assert_called_once()

    def test_sort_keeps_exact_selection_without_scanning(self):
        panel = self.panel()
        self.select(panel)
        panel.sort_catalog('path')
        self.assertEqual(panel.current_record()['path'], B)
        self.helper.assert_no_scan_or_autosave()


if __name__ == '__main__':
    unittest.main()
