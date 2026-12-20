"""Controller tests: inline names, exact group ownership and pending edit safety."""
import ast
import copy
import ntpath
import os
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import project_model
from rns_name_editor import RnsNameCell


def variable(value=''):
    result = types.SimpleNamespace(value=value)
    result.get = lambda: result.value
    result.set = lambda value: setattr(result, 'value', value)
    return result


def method(name, namespace):
    path = ROOT / 'project_workflow.py'
    tree = ast.parse(path.read_text(encoding='utf-8'))
    owner = next(node for node in tree.body if isinstance(node, ast.ClassDef) and node.name == 'ProjectWorkflow')
    node = copy.deepcopy(next(node for node in owner.body if isinstance(node, ast.FunctionDef) and node.name == name))
    scope = dict(namespace)
    exec(compile(ast.Module(body=[node], type_ignores=[]), str(path), 'exec'), scope)
    return scope[name]


class Cell:
    def __init__(self, name):
        self.saved_name = name
        self.value = variable(name)
        self.pending = False
        self.mark_error = mock.Mock()
        self.place = mock.Mock()
        self.place_forget = mock.Mock()
        self.lift = mock.Mock()
        self.destroy = mock.Mock()

    def set_saved_name(self, name):
        self.saved_name = name
        self.value.set(name)
        self.pending = False

    sync = RnsNameCell.sync

    def edit(self, name):
        self.value.set(name)
        self.pending = True


class InlineNameControllerTests(unittest.TestCase):
    def setUp(self):
        self.messages = mock.Mock()
        import rns_release
        self.namespace = {'project_model': project_model, 'ntpath': ntpath, 'os': os,
                          'rns_release': rns_release,
                          'messagebox': self.messages, 'RnsNameCell': mock.Mock()}
        self.app = types.SimpleNamespace(
            grouped_parts={'one': [], 'two': []},
            excel_meta={'rns_names': {'one': 'one.rns', 'two': 'two.rns'},
                        'group_info': {key: {'group_id': key, 'material_text': 'Лист', 'family': 'n304',
                                'thick': '0.8', 'sheet_size_found': True, 'sheet_size_status': 'found',
                                'sheet_x': 1800, 'sheet_y': 1250, 'tti': False, 'film': True} for key in ('one', 'two')}},
            current_group=variable('one'), target_rns_name=variable('one.rns'), project_name=variable('zapusk 911'),
            _project_batch_running=False, _project_data_revision=0, _project_dirty=False,
            _project_rns_cells={key: Cell(key + '.rns') for key in ('one', 'two')},
            project_save_info=variable(), _update_project_name_legend=mock.Mock(),
            _project_data_changed=mock.Mock(), refresh_tree=mock.Mock(), _notify_project_context=mock.Mock(),
            _schedule_project_name_layout=mock.Mock())
        for name in ('apply_project_rns_name', '_flush_project_rns_names', '_refresh_project_names'):
            setattr(self.app, name, types.MethodType(method(name, self.namespace), self.app))

    def test_commit_uses_the_edited_groups_key_not_current_selection(self):
        self.app._project_rns_cells['two'].edit('P8 zapusk 911-1800х1250-0.8n')
        self.assertTrue(self.app.apply_project_rns_name(key='two'))
        self.assertEqual(self.app.excel_meta['rns_names']['one'], 'one.rns')
        self.assertEqual(self.app.excel_meta['rns_names']['two'], 'P8 zapusk 911-1800х1250-0.8n.rns')
        self.assertEqual(self.app.target_rns_name.get(), 'one.rns')
        self.assertFalse(self.app._project_rns_cells['two'].pending)
        self.app._project_data_changed.assert_called_once_with(recheck=False)

    def test_duplicate_and_invalid_names_do_not_replace_saved_name(self):
        cell = self.app._project_rns_cells['one']
        for invalid in ('TWO.RNS', '../bad.rns', 'CON.rns', '', 'bad?.rns'):
            with self.subTest(name=invalid):
                cell.edit(invalid)
                self.assertFalse(self.app.apply_project_rns_name(key='one', show_error=False))
                self.assertEqual(self.app.excel_meta['rns_names']['one'], 'one.rns')
                self.assertTrue(cell.pending)
        cell.mark_error.assert_called()
        self.messages.showwarning.assert_not_called()

    def test_all_pending_fields_are_flushed_without_selection_change(self):
        self.app._project_rns_cells['one'].edit('changed-one')
        self.app._project_rns_cells['two'].edit('changed-two')
        self.assertTrue(self.app._flush_project_rns_names())
        self.assertEqual(self.app.excel_meta['rns_names'], {'one': 'changed-one.rns', 'two': 'changed-two.rns'})
        self.assertEqual(self.app.current_group.get(), 'one')
        self.assertTrue(self.app._project_dirty)
        self.app.refresh_tree.assert_called_once()
        self.app._notify_project_context.assert_called_once()

    def test_refresh_reuses_cells_and_preserves_uncommitted_typing(self):
        cell = self.app._project_rns_cells['one']
        cell.edit('unfinished manual input')
        self.app._refresh_project_names()
        self.assertIs(self.app._project_rns_cells['one'], cell)
        self.assertEqual(cell.value.get(), 'unfinished manual input')
        self.assertTrue(cell.pending)
        self.namespace['RnsNameCell'].assert_not_called()

    def test_batch_does_not_accept_new_name(self):
        self.app._project_batch_running = True
        self.app._project_rns_cells['one'].edit('not-during-release')
        self.assertFalse(self.app.apply_project_rns_name(key='one'))
        self.assertEqual(self.app.excel_meta['rns_names']['one'], 'one.rns')

    def test_legend_explains_selected_size_code_and_pending_edit(self):
        self.app._project_name_legend = mock.Mock()
        self.app.project_legend_var = variable()
        self.app.project_name_hint_var = variable()
        self.app._project_rns_cells['one'].edit('manual')
        method('_update_project_name_legend', self.namespace)(self.app)
        text = self.app.project_legend_var.get()
        self.assertIn('1800x1250', text)
        self.assertIn('суффикс n', text)
        self.assertIn('zapusk 911-1800x1250-0.8n.rns', text)
        self.assertIn('ещё не сохранена', text)
        self.app._project_name_legend.pack.assert_called_once()
        self.app.current_group.set('')
        method('_update_project_name_legend', self.namespace)(self.app)
        self.app._project_name_legend.pack_forget.assert_called_once()

    def test_fields_follow_their_own_visible_rows_and_hidden_rows_have_no_overlay(self):
        self.app.tree = mock.Mock()
        self.app.tree.winfo_width.return_value = 850
        self.app.tree.winfo_height.return_value = 500
        self.app.tree.exists.return_value = True
        self.app.tree.bbox.side_effect = [(350, 24, 310, 24), ()]
        method('_layout_project_name_cells', self.namespace)(self.app)
        self.app._project_rns_cells['one'].place.assert_called_once_with(x=352, y=26, width=306, height=20)
        self.app._project_rns_cells['two'].place_forget.assert_called_once()

    def test_save_commits_active_field_before_writing_workbook(self):
        with tempfile.TemporaryDirectory(prefix='inline-save-test-') as folder:
            writer = mock.Mock(return_value={'target': os.path.join(folder, 'working.xlsx'), 'rows': 0})
            namespace = dict(self.namespace,
                             project_paths=types.SimpleNamespace(ensure_project_folder=lambda root, server='': root),
                             project_excel=types.SimpleNamespace(write_project_excel=writer, fixed_path=lambda root: os.path.join(root, 'working.xlsx')))
            self.app.search_drive = variable('')
            self.app.fixed_excel_path = os.path.join(folder, 'working.xlsx')
            self.app.last_excel_path = os.path.join(folder, 'original.xlsx')
            self.app._project_source_fingerprint = 'private-fixture'
            self.app._first_tab_input_launch = '911'
            self.app._project_loading = False
            self.app._project_save_after = None
            self.app.after_cancel = mock.Mock()
            self.app._project_root = mock.Mock(return_value=folder)
            self.app.create_backup_var = variable(True)
            self.app.cfg = {}
            self.app._project_rns_cells['one'].edit('persist-me')
            self.assertTrue(method('_project_save_now', namespace)(self.app))
            self.assertEqual(writer.call_args[0][2]['rns_names']['one'], 'persist-me.rns')
            self.assertFalse(self.app._project_dirty)

    def test_invalid_pending_field_blocks_save_and_switching_projects(self):
        self.app._project_rns_cells['one'].edit('../invalid')
        self.assertFalse(self.app._flush_project_rns_names())
        self.app._project_dirty = True
        self.app._project_save_now = mock.Mock(return_value=False)
        parser = mock.Mock()
        namespace = dict(self.namespace, excel_parser=types.SimpleNamespace(parse_excel=parser))
        self.assertFalse(method('_load_project_file', namespace)(self.app, 'another.xlsx'))
        parser.assert_not_called()

    def test_quantity_double_click_uses_new_display_column(self):
        self.app.tree = mock.Mock()
        self.app.tree.identify_row.return_value = 'part-1'
        self.app.tree.identify_column.return_value = '#5'
        self.app._project_group_iids = {}
        item = {'excel_name': 'LR 1'}
        self.app._first_tab_table_map = {'part-1': item}
        self.app.edit_first_tab_quantity = mock.Mock()
        self.app.choose_first_tab_symbol = mock.Mock()
        method('manual_select_item', self.namespace)(self.app, types.SimpleNamespace(x=200, y=30))
        self.app.edit_first_tab_quantity.assert_called_once_with(item)
        self.app.choose_first_tab_symbol.assert_not_called()

    def test_explicit_name_commit_persists_manual_origin_even_when_text_is_unchanged(self):
        self.app.excel_meta['rns_name_state'] = {'one': project_model.make_rns_name_state('one.rns')}
        self.assertTrue(self.app.apply_project_rns_name(key='one'))
        self.assertEqual(self.app.excel_meta['rns_name_state']['one'], {'source': 'manual'})
        self.app._project_data_changed.assert_called_once_with(recheck=False)

    def test_pending_field_flush_marks_each_changed_name_manual(self):
        self.app._project_rns_cells['one'].edit('manual-one')
        self.app._project_rns_cells['two'].edit('manual-two')
        self.assertTrue(self.app._flush_project_rns_names())
        self.assertEqual(self.app.excel_meta['rns_name_state'], {'one': {'source': 'manual'}, 'two': {'source': 'manual'}})

    def test_reset_to_suggestion_records_auto_origin(self):
        self.app.excel_meta['rns_name_state'] = {'one': {'source': 'manual'}}
        method('reset_project_rns_name', self.namespace)(self.app)
        name = self.app.excel_meta['rns_names']['one']
        self.assertEqual(self.app.excel_meta['rns_name_state']['one'], project_model.make_rns_name_state(name))

    def test_first_tab_builds_only_one_tree_and_no_duplicate_rns_list(self):
        source = (ROOT / 'project_workflow.py').read_text(encoding='utf-8')
        tree = ast.parse(source)
        create = next(node for node in ast.walk(tree) if isinstance(node, ast.FunctionDef) and node.name == 'create_main_tab')
        trees = [node for node in ast.walk(create) if isinstance(node, ast.Call)
                 and isinstance(node.func, ast.Attribute) and node.func.attr == 'Treeview']
        self.assertEqual(len(trees), 1)
        self.assertNotIn('rns_names_tree', source)
        self.assertIn("'rns_name', 'num'", source)


if __name__ == '__main__':
    unittest.main()
