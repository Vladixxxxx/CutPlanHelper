"""Catalog search must select an exact found path, not the first matching code."""
import copy
import importlib.util
from pathlib import Path
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
HELPER = ROOT / 'tests' / 'test_sym_panel_catalog.py'
spec = importlib.util.spec_from_file_location('_catalog_find_helpers', str(HELPER))
helpers = importlib.util.module_from_spec(spec)
spec.loader.exec_module(helpers)
A = r'C:\catalog\a\190.1 (01-123-24).sym'
B = r'C:\catalog\b\190.1 (02-123-24).sym'


class CatalogFindSelectionTests(unittest.TestCase):
    def setUp(self):
        self.helper = helpers.CatalogPanelTests(methodName='runTest')
        self.helper.setUp()
        self.helper.state['index'] = {'190.1': [A, B]}
        self.panel = self.helper.panel()

    def find(self, path=B, query='LR 190.1 (02-123-24)'):
        found = next(row for row in self.panel.table if row['path'] == path)
        self.helper.names.find_code.return_value = found
        with mock.patch('tkinter.simpledialog.askstring', return_value=query):
            return self.panel.find_by_code()

    def check_selected(self, path=B):
        self.assertEqual(self.panel.current_record()['path'], path)
        self.assertEqual(self.panel.tree.focus(), self.panel.tree.selection()[0])
        self.helper.assert_no_scan_or_autosave()

    def test_notice_qualified_search_selects_exact_found_path(self):
        self.find()
        self.check_selected()

    def test_hidden_by_text_filter_is_revealed_without_selecting_absent_row(self):
        self.panel.filter_var.set('does-not-match-any-row')
        self.assertEqual(self.panel.tree.get_children(), ())
        self.find()
        self.assertEqual(self.panel.filter_var.get(), '')
        self.check_selected()

    def test_hidden_by_conflict_filter_is_revealed(self):
        self.panel.only_conflicts_var.set(True)
        self.panel.fill_tree()
        self.assertEqual(self.panel.tree.get_children(), ())
        self.find()
        self.assertFalse(self.panel.only_conflicts_var.get())
        self.check_selected()

    def test_selection_remains_exact_after_sorting(self):
        self.panel.sort_catalog('path')
        self.assertEqual(self.panel.table[0]['path'], B)
        self.find(path=A, query='190.1 (01-123-24)')
        self.check_selected(A)

    def test_cancel_does_not_change_selection_or_search(self):
        self.helper.select_path(self.panel, A)
        self.helper.names.find_code.reset_mock()
        with mock.patch('tkinter.simpledialog.askstring', return_value=''):
            self.panel.find_by_code()
        self.helper.names.find_code.assert_not_called()
        self.assertEqual(self.panel.current_record()['path'], A)
        self.helper.assert_no_scan_or_autosave()

    def test_missing_result_keeps_previous_exact_selection(self):
        self.helper.select_path(self.panel, B)
        self.helper.names.find_code.return_value = None
        with mock.patch('tkinter.simpledialog.askstring', return_value='missing'):
            self.panel.find_by_code()
        self.assertEqual(self.panel.current_record()['path'], B)
        self.helper.messages.showinfo.assert_called_once()
        self.helper.assert_no_scan_or_autosave()

    def test_out_of_catalog_result_never_falls_back_to_first_code(self):
        self.helper.names.find_code.return_value = dict(self.panel.table[1], path=r'C:\not-in-catalog\190.1.sym')
        with mock.patch('tkinter.simpledialog.askstring', return_value='190.1'):
            self.panel.find_by_code()
        self.assertEqual(self.panel.tree.selection(), ())
        self.helper.messages.showwarning.assert_called_once()
        self.helper.assert_no_scan_or_autosave()

    def test_found_copy_is_resolved_by_its_exact_path_not_object_identity(self):
        self.helper.names.find_code.return_value = copy.deepcopy(self.panel.table[1])
        with mock.patch('tkinter.simpledialog.askstring', return_value='LR 190.1 (02-123-24)'):
            self.panel.find_by_code()
        self.check_selected()


if __name__ == '__main__':
    unittest.main()
