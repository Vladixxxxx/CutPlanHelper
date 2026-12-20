"""Pure batch-edit, exact-path, incremental-table and batch-memory contracts."""
import ast
import builtins
import copy
from contextlib import ExitStack
import ntpath
import os
from pathlib import Path
import sys
import threading
import types
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).absolute().parent.parent
CONFIG_BEFORE = sys.modules.get('config_store')
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / 'tests'))
import project_edits
import project_model
import quantity_validation
from tree_sync import sync_tree
import test_sym_resolution as helpers

RESOLVER, LINKS, INDEX, LOAD_FORBIDDEN = helpers.load_resolver()
LINK_SCOPE = LINKS.__dict__
LINK_SCOPE.update(copy=copy, ntpath=ntpath,
                  time=types.SimpleNamespace(strftime=lambda *args: '2026-11-09T12:00:00'),
                  sym_names=types.SimpleNamespace(_STORE_LOCK=threading.RLock()))
helpers.extract('sym_links.py', ('_path_key', 'entry_variants', '_snapshot_entry',
                '_hit_count', '_aggregate', 'remember_many'),
                assignments=('SOURCE_MANUAL',), namespace=LINK_SCOPE)
_first = ast.parse((ROOT / 'first_tab_workflow.py').read_text(encoding='utf-8-sig'))
_owner = next(n for n in _first.body if isinstance(n, ast.ClassDef) and n.name == 'FirstTabWorkflow')
_predicate = next(n for n in _owner.body if isinstance(n, ast.FunctionDef) and n.name == '_first_tab_item_problem')
_scope = {'quantity_validation': quantity_validation}
exec(compile(ast.Module(body=[_predicate], type_ignores=[]), 'first_tab_workflow.py', 'exec'), _scope)
item_problem = _scope['_first_tab_item_problem']
assert sys.modules.get('config_store') is CONFIG_BEFORE

A = r'C:\catalog\a\LR 190.1 (01-22).sym'
B = r'C:\catalog\b\LR 190.1 (01-22).sym'
C = r'C:\catalog\c\LR 200.1.sym'
D = r'C:\catalog\d\LR 300.1.sym'


def source(row, raw):
    value = quantity_validation.validate_quantity(raw)
    return dict(row=row, qty_col=13, qty_raw=str(raw), qty_value=value['value'],
                qty_valid=value['valid'], qty_error=value['error'], qty_edited=False)


def position(iid, name, qty, path, group, row, confirmed=True):
    value = quantity_validation.validate_quantity(qty)
    item = dict(row_id=iid, excel_name=name, part_name=name, group_key=group,
                qty=value['value'], qty_valid=value['valid'], qty_error=value['error'],
                qty_sources=[source(row, qty)], lr_sources=[dict(row=row, position=0, name=name)],
                note='', server_path=path, server_name=ntpath.splitext(ntpath.basename(path))[0],
                resolution_state='available', status='Файл найден и доступен',
                resolution_result=dict(status='available', path=path, candidates=[dict(path=path)]),
                attributes=dict(box_x=300., box_y=20., area=1000., orient='7', priority='5'),
                attributes_error='', attributes_stamp=(1, 2, 100, 200, 300))
    if confirmed:
        item.update(confirmed_path=path, project_path=path, confirmed_name=item['server_name'])
    return item


def info(key, family='fe37', material='steel'):
    return dict(group_id='g-' + key, family=family, thick='1.0', material_text=material,
                sheet_x=2500, sheet_y=1250, sheet_size_found=True, sheet_size_status='found',
                sheet_size_text='2500x1250', tti=False, film=False)


def model(duplicates=False, automatic=False):
    groups = {'steel': [position('p1', 'LR 190.1 (01-22)', '2', A, 'steel', 2, not automatic)],
              'spare': [position('p3', 'LR 200.1', '5', C, 'spare', 4)],
              'aluminium': [position('p4', 'LR 300.1', '1', D, 'aluminium', 5)]}
    if duplicates:
        groups['steel'].append(position('p2', 'LR 190.1 (02-22)', '3', B, 'steel', 3))
        for item in groups['steel']:
            item['duplicate_decision'] = 'pending'
    names = {key: key + '.rns' for key in groups}
    meta = dict(normalized=True,
                group_info={'steel': info('steel'), 'spare': info('spare'),
                            'aluminium': info('aluminium', 'al', 'aluminium')},
                rns_names=names,
                rns_name_state={key: project_model.make_rns_name_state(name) for key, name in names.items()},
                rows=[item['qty_sources'][0] for rows in groups.values() for item in rows])
    return groups, meta


class PureCase(unittest.TestCase):
    def setUp(self):
        self.forbidden = Mock(side_effect=AssertionError('Unexpected filesystem access in pure test'))
        self.guard = ExitStack()
        self.addCleanup(self.guard.close)
        self.guard.enter_context(patch.object(builtins, 'open', self.forbidden))
        for name in ('stat', 'walk', 'scandir', 'listdir', 'mkdir', 'makedirs'):
            self.guard.enter_context(patch.object(os, name, self.forbidden))

    def tearDown(self):
        self.forbidden.assert_not_called()
        LOAD_FORBIDDEN.assert_not_called()
        self.assertIs(sys.modules.get('config_store'), CONFIG_BEFORE)


class DraftTests(PureCase):
    def draft(self, **kwargs):
        self.groups, self.meta = model(**kwargs)
        self.original = copy.deepcopy((self.groups, self.meta))
        return project_edits.ProjectEditDraft(self.groups, self.meta, 'zapusk 42')

    def unchanged_original(self):
        self.assertEqual((self.groups, self.meta), self.original)

    def snapshot(self, draft):
        return copy.deepcopy((draft.groups, draft.meta, draft.symbol_rows, draft.moved_rows, draft.sheet_groups))

    def test_deepcopy_preserves_shared_sources_not_originals(self):
        draft = self.draft()
        self.assertIs(draft.position('p1')['qty_sources'][0], draft.meta['rows'][0])
        self.assertIsNot(draft.meta['rows'][0], self.meta['rows'][0])
        self.assertEqual(draft.changes(), (set(), set()))
        self.assertEqual(draft.check_rows(), set())
        self.unchanged_original()

    def test_noop_automatic_position_is_not_confirmed(self):
        draft = self.draft(automatic=True)
        draft.set_position('p1', '2', A, '', 'steel')
        self.assertEqual(draft.changes(), (set(), set()))
        self.assertEqual(draft.check_rows(), set())
        self.assertNotIn('confirmed_path', draft.position('p1'))
        self.unchanged_original()

    def test_qty_note_edit_has_no_sym_check_or_implicit_confirmation(self):
        draft = self.draft(automatic=True)
        attrs = copy.deepcopy(draft.position('p1')['attributes'])
        draft.set_position('p1', '7', A, 'Информация', 'steel')
        item = draft.position('p1')
        self.assertEqual((item['qty'], item['note']), ('7', 'Информация'))
        self.assertNotIn('confirmed_path', item)
        self.assertFalse(item.get('_manual_link_pending'))
        self.assertEqual(item['attributes'], attrs)
        self.assertEqual(item['resolution_state'], 'available')
        self.assertEqual(draft.check_rows(), set())
        self.assertEqual(item['original_qty_sources'][0]['qty_raw'], '2')
        self.assertEqual(draft.changes(), ({'p1'}, {'steel'}))
        self.unchanged_original()

    def test_same_path_explicit_confirmation_selects_one_row(self):
        draft = self.draft(automatic=True)
        draft.set_position('p1', '2', A, '', 'steel', confirm_path=True)
        item = draft.position('p1')
        self.assertEqual(item['confirmed_path'], A)
        self.assertTrue(item['_manual_link_pending'])
        self.assertEqual(item['resolution_state'], 'pending')
        self.assertEqual(draft.check_rows(), {'p1'})
        self.unchanged_original()

    def test_symbol_replacement_clears_stale_attributes_and_errors(self):
        draft = self.draft()
        draft.position('p1')['attributes_error'] = 'old error'
        draft.set_symbol('p1', B)
        item = draft.position('p1')
        self.assertEqual(item['confirmed_path'], B)
        self.assertEqual(item['confirmed_name'], 'LR 190.1 (01-22)')
        self.assertEqual(item['attributes'], {})
        self.assertEqual(item['attributes_error'], '')
        self.assertIsNone(item['attributes_stamp'])
        self.assertEqual(item['resolution_result'], {})
        self.assertEqual(item['server_path'], '')
        self.assertTrue(item['attributes_stale'])
        self.assertEqual(draft.check_rows(), {'p1'})
        self.unchanged_original()

    def test_clear_after_selection_restores_corrected_lookup(self):
        draft = self.draft(automatic=True)
        draft.position('p1')['lookup_name'] = 'LR 999.1 (03-22)'
        draft.set_symbol('p1', B)
        self.assertNotIn('lookup_name', draft.position('p1'))
        draft.set_symbol('p1', '')
        item = draft.position('p1')
        self.assertEqual(item['lookup_name'], 'LR 999.1 (03-22)')
        self.assertEqual(item['confirmed_path'], '')
        self.assertEqual(item['project_path'], '')
        self.assertFalse(item['_manual_link_pending'])
        self.unchanged_original()

    def test_clear_imported_path_retains_existing_lookup(self):
        draft = self.draft()
        draft.position('p1')['lookup_name'] = 'LR 999.1'
        draft.set_symbol('p1', '')
        self.assertEqual(draft.position('p1')['lookup_name'], 'LR 999.1')
        self.unchanged_original()

    def test_invalid_position_edit_is_atomic(self):
        for qty, path, target in [('0', B, 'spare'), ('3.5', B, 'spare'),
                                  ('9', 'relative.sym', 'spare'), ('9', r'C:\folder', 'spare'),
                                  ('9', B, 'aluminium'), ('9', B, 'missing')]:
            with self.subTest(qty=qty, path=path, target=target):
                draft = self.draft()
                before = self.snapshot(draft)
                with self.assertRaises(ValueError):
                    draft.set_position('p1', qty, path, 'must not appear', target)
                self.assertEqual(self.snapshot(draft), before)
                self.unchanged_original()

    def test_mixed_material_bulk_move_moves_none(self):
        draft = self.draft()
        before = self.snapshot(draft)
        with self.assertRaises(ValueError):
            draft.move(['p1', 'p4'], 'spare')
        self.assertEqual(self.snapshot(draft), before)
        self.unchanged_original()

    def test_move_preserves_identity_sources_and_tracks_both_groups(self):
        draft = self.draft()
        item = draft.position('p1')
        sources = item['qty_sources']
        draft.move(['p1'], 'spare')
        self.assertIs(draft.position('p1'), item)
        self.assertIs(item['qty_sources'], sources)
        self.assertEqual(item['group_key'], 'spare')
        self.assertTrue(item['attributes_stale'])
        self.assertEqual(draft.check_rows(), {'p1'})
        self.assertEqual(draft.changes(), ({'p1'}, {'steel', 'spare'}))
        self.unchanged_original()

    def test_keep_duplicates_preserves_row_specific_paths(self):
        draft = self.draft(duplicates=True)
        rows = draft.decide_duplicates('p2', 'keep')
        self.assertEqual([row['row_id'] for row in rows], ['p1', 'p2'])
        self.assertEqual([row['confirmed_path'] for row in rows], [A, B])
        self.assertTrue(all(row['duplicate_decision'] == 'keep' for row in rows))
        self.assertEqual(draft.check_rows(), set())
        self.unchanged_original()

    def test_merge_preserves_first_iid_sum_sources_and_requires_choice(self):
        draft = self.draft(duplicates=True)
        for row in draft.groups['steel']:
            row.update(lookup_name='LR 999.1', _symbol_lookup_before='old', _manual_link_pending=True, link_persisted=True)
        merged = draft.decide_duplicates('p2', 'merge')[0]
        self.assertEqual(merged['row_id'], 'p1')
        self.assertIs(draft.position('p1'), merged)
        with self.assertRaises(ValueError):
            draft.position('p2')
        self.assertEqual(merged['qty'], '5')
        self.assertEqual(len(merged['qty_sources']), 2)
        self.assertEqual([row['row'] for row in merged['lr_sources']], [2, 3])
        self.assertTrue(merged['requires_common_symbol'])
        for field in ('confirmed_path', 'confirmed_name', 'project_path', 'server_path', 'server_name',
                      'lookup_name', '_symbol_lookup_before', '_manual_link_pending', 'link_persisted',
                      'attributes', 'attributes_error', 'attributes_stamp'):
            self.assertFalse(merged.get(field), field)
        self.assertEqual(draft.check_rows(), {'p1'})
        self.unchanged_original()

    def test_merge_select_clear_requires_common_choice_again(self):
        draft = self.draft(duplicates=True)
        merged = draft.decide_duplicates('p1', 'merge')[0]
        draft.set_symbol('p1', B)
        self.assertTrue(merged['requires_common_symbol'])
        self.assertFalse(any('общий SYM' in error for error in project_model.group_issues([merged], draft.meta['group_info']['steel'])))
        draft.set_symbol('p1', '')
        self.assertTrue(merged['requires_common_symbol'])
        self.assertTrue(any('общий SYM' in error for error in project_model.group_issues([merged], draft.meta['group_info']['steel'])))
        self.unchanged_original()

    def test_information_note_does_not_keep_confirmed_merge_red(self):
        draft = self.draft(duplicates=True)
        merged = draft.decide_duplicates('p1', 'merge')[0]
        note = merged['note']
        draft.set_symbol('p1', B)
        merged.update(resolution_state='available', server_path=B, attributes_error='')
        self.assertEqual(merged['note'], note)
        self.assertFalse(item_problem(None, merged))
        self.assertEqual(project_model.group_issues([merged], draft.meta['group_info']['steel']), [])
        self.unchanged_original()

    def test_manual_name_origin_and_auto_reset_are_explicit(self):
        draft = self.draft()
        draft.rename('steel', 'steel.rns', source='manual')
        self.assertEqual(draft.meta['rns_name_state']['steel'], {'source': 'manual'})
        suggested = project_model.default_rns_name('zapusk 42', draft.meta['group_info']['steel'])
        draft.rename('steel', suggested, source='auto')
        self.assertEqual(draft.meta['rns_name_state']['steel'], project_model.make_rns_name_state(suggested, 'auto'))
        self.assertEqual(draft.meta['rns_names']['spare'], 'spare.rns')
        self.assertEqual(draft.check_rows(), set())
        self.unchanged_original()

    def test_invalid_name_size_or_origin_keeps_entire_group(self):
        for name, x, y, origin in [('SPARE.RNS', 3000, 1500, None), ('../bad', 3000, 1500, None),
                                   ('new', 0, 1500, None), ('new', 3000, 'nan', None),
                                   ('new', 3000, 1500, 'unknown')]:
            with self.subTest(name=name, x=x, y=y, origin=origin):
                draft = self.draft()
                before = self.snapshot(draft)
                with self.assertRaises(ValueError):
                    draft.set_group('steel', name, x, y, True, True, name_source=origin)
                self.assertEqual(self.snapshot(draft), before)
                self.unchanged_original()

    def test_sheet_changes_check_only_affected_group_rows(self):
        draft = self.draft(duplicates=True)
        draft.set_group('steel', 'new', 1500, 3000, True, True, name_source='auto')
        info = draft.meta['group_info']['steel']
        self.assertEqual((info['sheet_x'], info['sheet_y']), (3000, 1500))
        self.assertEqual(info['sheet_size_text'], '3000x1500')
        self.assertEqual(draft.check_rows(), {'p1', 'p2'})
        self.assertEqual(draft.meta['rns_name_state']['steel']['source'], 'auto')
        self.unchanged_original()

    def test_subgroup_is_only_a_draft_with_unique_name_and_id(self):
        draft = self.draft()
        key = draft.subgroup('steel', 3000, 1500, True, False)
        self.assertEqual(draft.groups[key], [])
        self.assertNotEqual(draft.meta['group_info'][key]['group_id'], draft.meta['group_info']['steel']['group_id'])
        names = [ntpath.normcase(name) for name in draft.meta['rns_names'].values()]
        self.assertEqual(len(names), len(set(names)))
        self.assertEqual(draft.check_rows(), set())
        self.unchanged_original()


class Tree:
    def __init__(self):
        self.nodes, self.children, self.writes = {}, {'': []}, []
        self.selected, self.focused = ('p2',), 'p2'
        self.yview, self.xview = (0.3, 0.6), (0.2, 0.7)
    def exists(self, iid): return iid == '' or iid in self.nodes
    def insert(self, parent, where, iid, **values):
        assert iid not in self.nodes and self.exists(parent)
        self.nodes[iid] = dict(parent=parent, **values)
        self.children.setdefault(iid, [])
        self.children[parent].append(iid)
        self.writes.append(('insert', iid))
    def item(self, iid, option=None, **values):
        if values:
            self.nodes[iid].update(values)
            self.writes.append(('item', iid))
        return self.nodes[iid][option] if option else dict(self.nodes[iid])
    def get_children(self, parent=''): return tuple(self.children.get(parent, ()))
    def move(self, iid, parent, index):
        self.children[self.nodes[iid]['parent']].remove(iid)
        self.children[parent].insert(index, iid)
        self.nodes[iid]['parent'] = parent
        self.writes.append(('move', iid))
    def delete(self, iid):
        self.writes.append(('delete', iid))
        for child in list(self.children[iid]): self.delete(child)
        self.children[self.nodes[iid]['parent']].remove(iid)
        del self.children[iid]
        del self.nodes[iid]
        self.selected = tuple(row for row in self.selected if row != iid)
        if self.focused == iid: self.focused = ''
    def state(self): return self.selected, self.focused, self.yview, self.xview


def rows():
    return [('g1', '', 'First', ('one.rns',), ('group',), True),
            ('p1', 'g1', '', ('LR190', 2, None), ('available',), False),
            ('p2', 'g1', '', ('LR190', 3, A), ('available',), False),
            ('g2', '', 'Second', ('two.rns',), ('group',), True),
            ('p3', 'g2', '', ('LR200', 5, C), ('available',), False)]


class TreeTests(PureCase):
    def tree(self):
        tree, cache = Tree(), {}
        sync_tree(tree, rows(), cache)
        tree.nodes['g1']['open'] = False
        tree.writes.clear()
        return tree, cache
    def test_noop_has_no_tk_writes_and_keeps_selection_views_collapse(self):
        tree, cache = self.tree(); state = tree.state()
        sync_tree(tree, rows(), cache)
        self.assertEqual(tree.writes, [])
        self.assertEqual(tree.state(), state)
        self.assertFalse(tree.nodes['g1']['open'])
        self.assertEqual(tree.nodes['p1']['values'], ('LR190', '2', ''))
    def test_single_value_change_updates_exactly_one_row(self):
        tree, cache = self.tree(); state = tree.state(); desired = rows()
        desired[1] = ('p1', 'g1', '', ('LR190', 7, None), ('problem',), False)
        sync_tree(tree, desired, cache)
        self.assertEqual(tree.writes, [('item', 'p1')])
        self.assertEqual(tree.state(), state)
        self.assertFalse(tree.nodes['g1']['open'])
    def test_move_survives_obsolete_parent_deletion(self):
        tree, cache = self.tree(); tree.selected, tree.focused = ('p1',), 'p1'; state = tree.state()
        desired = [rows()[3], rows()[4], ('p1', 'g2', '', ('LR190', 2, None), ('available',), False)]
        sync_tree(tree, desired, cache)
        self.assertTrue(tree.exists('p1')); self.assertFalse(tree.exists('g1'))
        self.assertEqual(tree.get_children('g2'), ('p3', 'p1'))
        self.assertLess(tree.writes.index(('move', 'p1')), tree.writes.index(('delete', 'g1')))
        self.assertEqual(tree.state(), state)
    def test_filter_restore_keeps_ids_and_surviving_selection(self):
        tree, cache = self.tree(); state = tree.state()
        sync_tree(tree, [row for row in rows() if row[0] != 'p1'], cache)
        self.assertNotIn('p1', cache); self.assertEqual(tree.state(), state)
        tree.writes.clear(); sync_tree(tree, rows(), cache)
        self.assertEqual(tree.get_children('g1'), ('p1', 'p2'))
        self.assertEqual([op for op in tree.writes if op[0] == 'insert'], [('insert', 'p1')])
        self.assertEqual(tree.state(), state)
    def test_reorder_moves_without_recreating_rows(self):
        tree, cache = self.tree(); desired = rows(); desired[1], desired[2] = desired[2], desired[1]
        sync_tree(tree, desired, cache)
        self.assertEqual(tree.get_children('g1'), ('p2', 'p1'))
        self.assertTrue(all(op[0] == 'move' for op in tree.writes))
        tree.writes.clear(); sync_tree(tree, desired, cache); self.assertEqual(tree.writes, [])
    def test_duplicate_id_rejected_and_input_rows_unchanged(self):
        tree, cache = self.tree(); desired = rows(); before = copy.deepcopy(desired)
        sync_tree(tree, desired, cache); self.assertEqual(desired, before)
        with self.assertRaises(ValueError): sync_tree(tree, desired + [desired[1]], cache)


class ExactTests(PureCase):
    def test_only_explicitly_selected_path_is_probed(self):
        probe = Mock(return_value=True)
        with patch.dict(RESOLVER.resolve_exact_path.__globals__, {'find_candidates': self.forbidden}):
            result = RESOLVER.resolve_exact_path(B, probe=probe, cache={})
        self.assertEqual((result['status'], result['path'], result['source']), ('available', B, 'manual'))
        self.assertEqual([row['path'] for row in result['candidates']], [B])
        probe.assert_called_once_with(B)
    def test_unavailable_selection_has_no_fallback(self):
        for failure in [False, PermissionError('denied'), FileNotFoundError('gone')]:
            with self.subTest(failure=failure):
                probe = Mock(side_effect=failure) if isinstance(failure, Exception) else Mock(return_value=failure)
                result = RESOLVER.resolve_exact_path(B, probe=probe)
                self.assertEqual((result['status'], result['path']), ('unavailable', B))
                self.assertEqual(len(result['candidates']), 1)
                self.assertTrue(result['candidates'][0]['error']); probe.assert_called_once_with(B)
    def test_quotes_and_windows_aliases_share_detached_batch_cache(self):
        probe, cache = Mock(return_value=True), {}
        first = RESOLVER.resolve_exact_path(' "' + B + '" ', probe=probe, cache=cache)
        first['candidates'][0].update(available=False, error='caller change')
        second = RESOLVER.resolve_exact_path(B.replace('\\', '/').upper(), probe=probe, cache=cache)
        self.assertEqual(second['status'], 'available'); self.assertEqual(second['candidates'][0]['error'], '')
        probe.assert_called_once_with(B)
        self.assertEqual(RESOLVER.resolve_exact_path(B, probe=lambda path: False, cache={})['status'], 'unavailable')
    def test_non_sym_or_empty_path_never_calls_probe(self):
        probe = Mock(return_value=True)
        for path in ['', B[:-4] + '.pdf']:
            self.assertEqual(RESOLVER.resolve_exact_path(path, probe=probe)['status'], 'unavailable')
        probe.assert_not_called()


class BatchMemoryTests(PureCase):
    def setUp(self):
        super().setUp()
        key = LINKS.make_key('190.1 (01-22)')
        self.store = {key: dict(excel_name='190.1 (01-22)', server_name='old', server_path=A,
                               source='manual', confirmed=True, hits=1, vendor={'keep': [1, 2]}),
                      'unrelated|': {'opaque': ['keep']}}
        self.load = Mock(side_effect=lambda: copy.deepcopy(self.store)); self.save_ok = True
        def save(snapshot):
            if not self.save_ok: return False
            self.store = copy.deepcopy(snapshot); return True
        self.save = Mock(side_effect=save)
        self.guard.enter_context(patch.dict(LINK_SCOPE, {'load_links': self.load, '_save': self.save}))
    def test_batch_writes_once_preserving_conflicts_and_unknown_fields(self):
        batch = [('190.1 (01-22)', 'selected', B), ('200.1', 'new', C)]; before = copy.deepcopy(batch)
        result = LINKS.remember_many(batch)
        self.load.assert_called_once_with(); self.save.assert_called_once(); self.assertEqual(batch, before)
        entry = self.store[LINKS.make_key(batch[0][0])]
        self.assertEqual(entry['vendor'], {'keep': [1, 2]}); self.assertEqual(self.store['unrelated|'], {'opaque': ['keep']})
        self.assertTrue(entry['ambiguous']); self.assertEqual({row['server_path'] for row in entry['variants']}, {A, B})
        self.assertEqual([row['server_path'] for row in result], [B, C])
    def test_notice_separation_and_windows_alias_deduplication(self):
        LINKS.remember_many([('190.1 [01-22]', 'same', A.replace('\\', '/').upper()), ('190.1 (02-22)', 'other', B)])
        first = self.store[LINKS.make_key('190.1 (01-22)')]; second = self.store[LINKS.make_key('190.1 [02-22]')]
        self.assertEqual(len(first['variants']), 1); self.assertFalse(first['ambiguous'])
        self.assertEqual(second['server_path'], B); self.save.assert_called_once()
    def test_failed_atomic_save_commits_none(self):
        before = copy.deepcopy(self.store); self.save_ok = False
        self.assertIsNone(LINKS.remember_many([('190.1 (01-22)', 'selected', B), ('200.1', 'new', C)]))
        self.assertEqual(self.store, before); self.save.assert_called_once()
    def test_invalid_record_prevents_loading_or_partial_commit(self):
        before = copy.deepcopy(self.store)
        self.assertIsNone(LINKS.remember_many([('190.1 (01-22)', 'selected', B), ('200.1', 'bad', C[:-4] + '.pdf')]))
        self.assertEqual(self.store, before); self.load.assert_not_called(); self.save.assert_not_called()
    def test_empty_batch_has_no_storage_access(self):
        self.assertEqual(LINKS.remember_many([]), []); self.load.assert_not_called(); self.save.assert_not_called()
    def test_returned_results_do_not_mutate_committed_data(self):
        result = LINKS.remember_many([('190.1 (01-22)', 'selected', B)]); before = copy.deepcopy(self.store)
        result[0]['server_path'] = 'caller change'; result[0]['variants'][0]['server_path'] = 'nested caller change'
        self.assertEqual(self.store, before)
    def test_old_automatic_hint_is_history_not_confirmation(self):
        key = LINKS.make_key('200.1')
        self.store[key] = dict(excel_name='200.1', server_name='automatic', server_path=A, source='index', unknown='keep')
        LINKS.remember_many([('200.1', 'selected', C)]); entry = self.store[key]
        self.assertEqual(entry['unknown'], 'keep'); self.assertEqual(entry['legacy_record']['server_path'], A)
        self.assertEqual([row['server_path'] for row in entry['variants']], [C]); self.assertTrue(entry['confirmed'])


if __name__ == '__main__':
    unittest.main(verbosity=2)
