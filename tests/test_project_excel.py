"""Flat project lists and group decisions on private temporary data only."""
import copy
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import openpyxl
import excel_parser
import lr_duplicates
import project_excel
import project_model
import quantity_validation

MATERIAL = '01.00006910225 Лист нержавеющий 1,0х1250х2500мм AISI 304L с пленкой для лазерной резки'


def position(row=10, qty='2', notice='01-123-24'):
    checked = quantity_validation.validate_quantity(qty)
    source = {'row': row, 'qty_col': 13, 'qty_raw': checked['raw'], 'qty_value': checked['value'],
              'qty_valid': checked['valid'], 'qty_error': checked['error'], 'qty_edited': False}
    name = '10.1 (%s)' % notice
    return {'excel_name': name, 'part_name': name, 'qty': checked['value'] or checked['raw'],
            'qty_sources': [source], 'lr_sources': [{'row': row, 'position': 0, 'name': name}],
            'note': '', 'status': 'Ожидает проверки'}


def model(items=None):
    key = MATERIAL + '  |  БЕЗ ТТИ'
    items = items if items is not None else [position()]
    groups = {key: items}
    meta = {'group_info': {key: {'family': 'n304', 'thick': '1.0', 'sheet_x': 2500, 'sheet_y': 1250,
                                'sheet_size_found': True, 'sheet_size_text': '2500x1250',
                                'sheet_size_status': 'found', 'material_row': 5}}, 'rows': []}
    project_model.ensure_project_groups(groups, meta)
    project_model.ensure_rns_names(groups, meta, 'zapusk 42')
    return groups, meta


class ProjectModelTests(unittest.TestCase):
    def test_identity_notices_round_square_and_compact_nc(self):
        values = ('LR 10.1 (01-123-24)', 'lr 10.1 [ 01-123-24 ]',
                  'LR 10.1_01-123-24_.sym', 'LR10.1 _01-123-24_')
        self.assertEqual({project_model.part_identity(value) for value in values}, {'10.1|01-123-24'})
        self.assertNotEqual(project_model.part_identity(values[0]), project_model.part_identity('10.1 (02-123-24)'))

    def test_enrichment_keeps_model_and_shared_quantity_references(self):
        item = position()
        source = item['qty_sources'][0]
        groups, meta = model([item])
        self.assertIs(next(iter(groups.values()))[0], item)
        self.assertIs(item['qty_sources'][0], source)
        info = meta['group_info'][next(iter(groups))]
        self.assertTrue(info['film_possible'])
        self.assertTrue(info['film'])
        self.assertFalse(info['tti'])
        self.assertEqual(info['material_order'], 1)

    def test_move_only_changes_group_not_symbol_or_quantities(self):
        item = position()
        item.update(confirmed_path=r'C:\synthetic\LR 10.1.sym', confirmed_name='10.1')
        groups, meta = model([item])
        original = next(iter(groups))
        target = project_model.create_subgroup(groups, meta, original, 3000, 1500, True, False)
        project_model.ensure_rns_names(groups, meta, 'zapusk 42')
        before_sources = copy.deepcopy(item['qty_sources'])
        project_model.move_positions(groups, meta, [item['row_id']], target)
        self.assertEqual(groups[original], [])
        self.assertIs(groups[target][0], item)
        self.assertEqual(item['group_key'], target)
        self.assertEqual(item['qty_sources'], before_sources)
        self.assertEqual(item['confirmed_path'], r'C:\synthetic\LR 10.1.sym')
        self.assertEqual(meta['group_info'][target]['sheet_size_text'], '3000x1500')
        self.assertTrue(meta['group_info'][target]['tti'])
        self.assertFalse(meta['group_info'][target]['film'])

    def test_wrong_thickness_move_is_rejected_before_any_mutation(self):
        item = position()
        groups, meta = model([item])
        original = next(iter(groups))
        target = project_model.create_subgroup(groups, meta, original, 3000, 1500, False, True)
        meta['group_info'][target]['thick'] = '2.0'
        before = copy.deepcopy(groups)
        with self.assertRaises(ValueError):
            project_model.move_positions(groups, meta, [item['row_id']], target)
        self.assertEqual(groups, before)

    def test_rns_name_manual_override_survives_refresh_and_duplicate_defaults(self):
        groups, meta = model()
        original = next(iter(groups))
        meta['rns_names'][original] = 'my_custom.rns'
        target = project_model.create_subgroup(groups, meta, original, 2500, 1250, False, True)
        project_model.ensure_rns_names(groups, meta, 'zapusk 42')
        self.assertEqual(meta['rns_names'][original], 'my_custom.rns')
        self.assertNotEqual(meta['rns_names'][original], meta['rns_names'][target])
        for invalid in ('../bad.rns', 'CON.rns', 'bad?.rns', 'NUL.rns'):
            with self.subTest(name=invalid), self.assertRaises(ValueError):
                project_model.validate_rns_name(invalid)

    def test_duplicate_decisions_keep_both_or_merge_with_common_symbol_required(self):
        groups, meta = model([position(qty='2'), position(11, '3', '02-123-24')])
        group, code, members = lr_duplicates.find_batches(groups)[0]
        self.assertEqual(code, '10.1')
        self.assertTrue(all(row['duplicate_decision'] == 'pending' for row in members))
        lr_duplicates.decide(groups, group, members, 'keep')
        self.assertEqual(len(groups[group]), 2)
        self.assertTrue(all(row['duplicate_decision'] == 'keep' for row in members))
        merged = lr_duplicates.decide(groups, group, members, 'merge')[0]
        self.assertEqual(len(groups[group]), 1)
        self.assertEqual(merged['qty'], '5')
        self.assertEqual(len(merged['lr_sources']), 2)
        self.assertEqual(len(merged['qty_sources']), 2)
        self.assertTrue(merged['requires_common_symbol'])
        self.assertFalse(merged.get('confirmed_path'))


class ProjectExcelTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='cutplan-flat-tests-')
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name).resolve()
        self.original = self.root / 'original.xlsx'
        self.original.write_bytes(b'unchanged original manufacturing input')
        self.target = self.root / 'Перечень_исправленный.xlsx'

    def write(self, groups, meta, **kwargs):
        return project_excel.write_project_excel(str(self.target), groups, meta,
                                                 launch='42', source_file=str(self.original),
                                                 source_fingerprint='verified-source-fingerprint', **kwargs)

    def test_flat_roundtrip_all_rows_types_empty_groups_and_manual_names(self):
        groups, meta = model([position(), position(11, '3', '02-123-24')])
        key = next(iter(groups))
        target_group = project_model.create_subgroup(groups, meta, key, 3000, 1500, True, False)
        project_model.ensure_rns_names(groups, meta, 'zapusk 42')
        meta['rns_names'][key] = 'confirmed_name.rns'
        result = self.write(groups, meta)
        self.assertEqual((result['rows'], result['groups']), (2, 2))
        reopened, count, launch, parsed = excel_parser.parse_excel(str(self.target), preserve_positions=True)
        self.assertEqual((count, launch), (2, '42'))
        self.assertEqual(parsed['rns_names'][key], 'confirmed_name.rns')
        self.assertEqual(reopened[target_group], [])
        self.assertEqual([row['qty'] for row in reopened[key]], ['2', '3'])
        self.assertEqual(self.original.read_bytes(), b'unchanged original manufacturing input')
        book = openpyxl.load_workbook(self.target, read_only=False, data_only=False)
        try:
            self.assertEqual(book.active.merged_cells.ranges, set())
            self.assertEqual(book.active['M2'].data_type, 'n')
            self.assertEqual(book.active['F2'].data_type, 'b')
            self.assertEqual(book[project_excel.META_SHEET].sheet_state, 'hidden')
        finally:
            book.close()

    def test_invalid_quantity_remains_visible_not_default_one_or_zero(self):
        groups, meta = model([position(qty='0')])
        self.write(groups, meta)
        loaded = project_excel.read_project_excel(str(self.target))
        row = next(iter(loaded[0].values()))[0]
        self.assertFalse(row['qty_valid'])
        self.assertEqual(row['qty'], '0')
        self.assertTrue(row['qty_error'])

    def test_project_binding_is_not_promoted_to_global_confirmation(self):
        item = position()
        item.update(server_name='LR 10.1 (01-123-24)', server_path=r'C:\synthetic\LR 10.1 (01-123-24).sym')
        groups, meta = model([item])
        self.write(groups, meta)
        row = next(iter(project_excel.read_project_excel(str(self.target))[0].values()))[0]
        self.assertEqual(row['confirmed_path'], '')
        self.assertEqual(row['project_path'], item['server_path'])
        self.assertEqual(row['resolution_state'], 'pending')

    def test_explicit_corrected_name_edit_invalidates_old_symbol_binding(self):
        item = position()
        item.update(server_name='LR 10.1 (01-123-24)', server_path=r'C:\synthetic\LR 10.1 (01-123-24).sym',
                    confirmed_path=r'C:\synthetic\LR 10.1 (01-123-24).sym', confirmed_name='LR 10.1 (01-123-24)')
        groups, meta = model([item])
        self.write(groups, meta)
        book = openpyxl.load_workbook(self.target)
        book.active['J2'] = 'LR 20.1 (03-123-24)'
        book.save(self.target)
        book.close()
        row = next(iter(project_excel.read_project_excel(str(self.target))[0].values()))[0]
        self.assertEqual(row['confirmed_path'], '')
        self.assertEqual(row['project_path'], '')
        self.assertEqual(row['lookup_name'], 'LR 20.1 (03-123-24)')
        self.assertIn('10.1', row['excel_name'])

    def test_large_provenance_is_not_truncated_by_excel_cell_limit(self):
        item = position()
        item['attributes'] = {'comments': 'длинная история ' * 4000}
        groups, meta = model([item])
        self.write(groups, meta)
        row = next(iter(project_excel.read_project_excel(str(self.target))[0].values()))[0]
        self.assertEqual(row['attributes']['comments'], item['attributes']['comments'])

    def test_source_cannot_be_overwritten(self):
        groups, meta = model()
        with self.assertRaises(ValueError):
            project_excel.write_project_excel(str(self.original), groups, meta, source_file=str(self.original))
        self.assertEqual(self.original.read_bytes(), b'unchanged original manufacturing input')

    def test_repeated_atomic_write_and_failed_replace_keep_last_complete_file(self):
        groups, meta = model()
        self.write(groups, meta)
        self.write(groups, meta)
        before = self.target.read_bytes()
        with mock.patch.object(project_excel.os, 'replace', side_effect=OSError('synthetic replace error')):
            with self.assertRaises(OSError):
                self.write(groups, meta)
        self.assertEqual(self.target.read_bytes(), before)
        self.assertEqual(list(self.root.glob('.cutplan-project-*')), [])
        self.assertEqual(self.original.read_bytes(), b'unchanged original manufacturing input')


if __name__ == '__main__':
    unittest.main()
