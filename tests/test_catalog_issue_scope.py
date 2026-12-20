"""Warnings for one SYM path/revision must not mark every matching drawing code."""
import importlib.util
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
HELPER = ROOT / 'tests' / 'test_sym_panel_catalog.py'
spec = importlib.util.spec_from_file_location('_catalog_issue_scope_helpers', str(HELPER))
helpers = importlib.util.module_from_spec(spec)
spec.loader.exec_module(helpers)
A = r'C:\catalog\a\190.1 (01-123-24).sym'
B = r'C:\catalog\b\190.1 (02-123-24).sym'


def warning(**kwargs):
    result = {'kind': 'проверка', 'code': '190.1', 'text': 'synthetic warning',
              'suggestions': [], 'severity': 'warning'}
    result.update(kwargs)
    return result


class CatalogIssueScopeTests(unittest.TestCase):
    def setUp(self):
        self.helper = helpers.CatalogPanelTests(methodName='runTest')
        self.helper.setUp()
        self.helper.state['index'] = {'190.1': [A, B]}

    def panel(self, issue):
        self.helper.names.audit.return_value = [issue]
        self.helper.names.audit.side_effect = None
        return self.helper.panel()

    def bad_paths(self, panel):
        return {panel.record_by_iid(iid)['path'] for iid in panel.tree.get_children()
                if 'bad' in panel.tree.item(iid, 'tags')}

    def test_exact_path_warning_does_not_mark_other_notice(self):
        panel = self.panel(warning(path=A))
        self.assertEqual(self.bad_paths(panel), {A})
        self.helper.assert_no_scan_or_autosave()

    def test_notice_qualified_warning_does_not_mark_other_notice(self):
        panel = self.panel(warning(notice='01-123-24'))
        self.assertEqual(self.bad_paths(panel), {A})
        self.helper.assert_no_scan_or_autosave()

    def test_memory_pair_warning_marks_the_bound_path_not_original_code(self):
        key = '900.1|05-123-24'
        self.helper.links = {key: {'excel_name': '900.1 (05-123-24)', 'source': 'manual',
                                  'server_name': '190.1 (01-123-24)', 'server_path': A}}
        panel = self.panel(warning(code='900.1', notice='05-123-24', memory_key=key))
        self.assertEqual(self.bad_paths(panel), {A})
        self.helper.assert_no_scan_or_autosave()

    def test_generic_code_warning_still_applies_to_all_of_that_code(self):
        panel = self.panel(warning())
        self.assertEqual(self.bad_paths(panel), {A, B})
        self.helper.assert_no_scan_or_autosave()

    def test_conflict_filter_uses_same_exact_scope_as_red_highlight(self):
        panel = self.panel(warning(path=A))
        panel.only_conflicts_var.set(True)
        panel.fill_tree()
        self.assertEqual([panel.record_by_iid(iid)['path'] for iid in panel.tree.get_children()], [A])
        self.helper.assert_no_scan_or_autosave()

    def test_information_only_duplicate_never_marks_conflict(self):
        panel = self.panel(warning(kind='дубликат', severity='info'))
        self.assertEqual(self.bad_paths(panel), set())
        panel.only_conflicts_var.set(True)
        panel.fill_tree()
        self.assertEqual(panel.tree.get_children(), ())
        self.helper.assert_no_scan_or_autosave()


if __name__ == '__main__':
    unittest.main()
