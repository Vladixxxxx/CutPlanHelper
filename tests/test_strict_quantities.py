"""Strict-quantity tests: synthetic XLSX, temp copies and mocked failures only."""
from copy import copy, deepcopy
import hashlib
import math
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock


ROOT = Path(__file__).absolute().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import excel_fix
import excel_parser
from quantity_validation import (
    validate_quantity, refresh_item_quantities, apply_quantity_edit, quantity_corrections,
)


class QuantityValidationTests(unittest.TestCase):
    def test_positive_integers_and_integral_float_decimal_text_are_canonical(self):
        cases = ((5, '5'), (5.0, '5'), ('5', '5'), ('5.0', '5'), ('5,0', '5'),
                 (' 005,000 ', '5'), ('+5', '5'), (10 ** 30, str(10 ** 30)))
        for raw, expected in cases:
            with self.subTest(raw=raw):
                result = validate_quantity(raw)
                self.assertTrue(result['valid'])
                self.assertEqual(result['value'], expected)
                self.assertEqual(result['error'], '')
                self.assertEqual(result['raw'], str(raw))

    def test_spaces_nbsp_thousands_require_exact_groups(self):
        for raw in ('1 000', '1\u00a0000,0', '12 345 678.000', '1\u202f000'):
            with self.subTest(raw=raw):
                result = validate_quantity(raw)
                self.assertTrue(result['valid'])
                self.assertEqual(int(result['value']), int(raw.replace(' ', '').replace('\u00a0', '')
                                                           .replace('\u202f', '').split(',')[0].split('.')[0]))
        for raw in ('1 00', '1234 567', '1 000 00', '1  000', '1\t000', '1.234,00', '1,234.00'):
            with self.subTest(raw=raw):
                self.assertFalse(validate_quantity(raw)['valid'])

    def test_invalid_values_never_get_default_one_or_fraction_truncation(self):
        values = (None, '', '  ', False, True, 0, 0.0, '0', '0.0', '0,0', -1, -1.0,
                  '-5', -0.5, 1.5, '5.1', '5,01', '5.00000000000000000000000001',
                  float('nan'), float('inf'), -float('inf'), 'NaN', 'inf', 'Infinity',
                  'abc', [], {}, '1e3')
        for raw in values:
            with self.subTest(raw=raw):
                result = validate_quantity(raw)
                self.assertFalse(result['valid'])
                self.assertIsNone(result['value'])
                self.assertTrue(result['error'])
                self.assertRegex(result['error'], '[А-Яа-яёЁ]')

    def test_bool_is_not_an_integer_and_raw_is_preserved(self):
        self.assertEqual(validate_quantity(False)['raw'], 'False')
        self.assertFalse(validate_quantity(True)['valid'])
        self.assertEqual(validate_quantity(None)['raw'], '')
        text = ' 1\u00a0000,00 '
        self.assertEqual(validate_quantity(text)['raw'], text)
        self.assertEqual(validate_quantity(text)['value'], '1000')

    def test_legacy_items_without_sources_are_still_validated_strictly(self):
        items = [{'qty': '5,0'}, {'qty': 'bad'}, {'qty': '0'}, {'qty': None}]
        self.assertIs(refresh_item_quantities(items), items)
        self.assertEqual(items[0]['qty'], '5')
        self.assertTrue(items[0]['qty_valid'])
        self.assertEqual(items[1]['qty'], 'bad')
        self.assertFalse(items[1]['qty_valid'])
        self.assertFalse(items[2]['qty_valid'])
        self.assertEqual(items[3]['qty'], '—')


class SyntheticExcelCase(unittest.TestCase):
    HEADER = '01.00002 Лист х/к 1,0х1500х3000мм'

    def setUp(self):
        base = ROOT / 'qa' / 'temp' / 'strict-quantities'
        base.mkdir(parents=True, exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(prefix='synthetic-', dir=str(base))
        self.root = Path(self.temp.name)
        self.assertEqual(os.path.commonpath([str(base.absolute()), str(self.root.absolute())]),
                         str(base.absolute()))
        self.addCleanup(self.temp.cleanup)
        self.source = self.root / 'source.xlsx'
        self.target = self.root / 'corrected.xlsx'

    def make_source(self, rows, merged=None):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(['Запуск в производство № 321'])
        ws.append(['Дец. №', 'Сервисные файлы', 'Кол-во по запуску, шт.',
                   'Технологической инструкции'])
        ws.append([self.HEADER])
        for row in rows:
            ws.append(row)
        cell = ws['C4']
        cell.font = Font(name='Arial', size=13, bold=True, italic=True, color='AA0033')
        cell.fill = PatternFill('solid', fgColor='00CCFF')
        cell.border = Border(left=Side(style='thin', color='112233'))
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
        cell.number_format = '0'
        if merged:
            ws.merge_cells(merged)
        wb.save(self.source)
        wb.close()
        self.original = self.source.read_bytes()

    def parse_source(self):
        original_hash = hashlib.sha256(self.original).digest()
        with mock.patch.object(os, 'walk', side_effect=AssertionError('Unexpected scan')):
            result = excel_parser.parse_excel(str(self.source))
        self.assertEqual(hashlib.sha256(self.source.read_bytes()).digest(), original_hash)
        self.assertEqual(len(result), 4)
        return result

    def all_items(self, groups):
        return [item for items in groups.values() for item in items]

    def assert_source_untouched(self):
        self.assertEqual(self.source.read_bytes(), self.original)

    def read_cell(self, path, address):
        wb = openpyxl.load_workbook(path)
        try:
            cell = wb.active[address]
            style = (copy(cell.font), copy(cell.fill), copy(cell.border),
                     copy(cell.alignment), cell.number_format, copy(cell.protection))
            return cell.value, cell.data_type, style
        finally:
            wb.close()


class StrictExcelParserTests(SyntheticExcelCase):
    def test_zero_false_empty_fraction_bad_formula_and_ls_only_rows_survive(self):
        raw_values = (0, False, None, '', 1.5, 'bad', '=SUM(1,2)', None, True)
        rows = [['LS %d' % (10 + n), None if n == 7 else 'LR %d' % (10 + n), raw, '']
                for n, raw in enumerate(raw_values)]
        self.make_source(rows)
        groups, added, launch, meta = self.parse_source()
        items = self.all_items(groups)
        self.assertEqual((added, len(items), len(meta['rows'])), (9, 9, 9))
        self.assertEqual(launch, '321')
        self.assertEqual(items[0]['qty'], '0')
        self.assertEqual(items[1]['qty'], 'False')
        self.assertEqual(items[2]['qty'], '—')
        self.assertEqual(items[8]['qty'], 'True')
        self.assertTrue(all(not item['qty_valid'] and item['qty_error'] for item in items))
        for item, source in zip(items, meta['rows']):
            self.assertIs(item['qty_sources'][0], source)
            self.assertEqual(source['qty_col'], 3)
            self.assertIsNone(source['qty_value'])
            self.assertIs(source['qty_valid'], False)
            self.assertIs(source['qty_edited'], False)
            self.assertTrue(source['qty_error'])
        self.assertEqual(meta['rows'][0]['qty_raw'], '0')
        self.assertEqual(meta['rows'][1]['qty_raw'], 'False')
        self.assertEqual(meta['rows'][6]['qty_raw'], '')  # Formula has no cached result.
        self.assertEqual(items[7]['part_name'], '17')
        self.assertIn('НЕТ LR', items[7]['note'])
        self.assertIsNone(meta['rows'][7]['lr_col'])
        key = next(iter(groups))
        self.assertEqual(meta['group_info'][key]['sheet_size_text'], '3000x1500')
        self.assertTrue(meta['group_info'][key]['sheet_size_found'])

    def test_material_and_non_part_header_rows_are_not_quantity_errors(self):
        self.make_source([['Дополнительная инструкция без количества'],
                          ['LS 10', 'LR 10', 5, 'ТТИ']])
        groups, added, _launch, meta = self.parse_source()
        self.assertEqual(added, 1)
        self.assertEqual(len(meta['rows']), 1)
        self.assertEqual(meta['rows'][0]['row'], 5)
        item = self.all_items(groups)[0]
        self.assertTrue(item['qty_valid'])
        self.assertEqual(item['qty'], '5')
        key = self.HEADER + '  |  С ТТИ'
        self.assertEqual(meta['group_info'][key]['material_row'], 3)
        self.assertEqual(meta['group_info'][key]['rns_code'], '1.0-nofoil')

    def test_valid_names_aggregate_but_each_invalid_position_stays_visible(self):
        self.make_source([['LS 10', 'LR 10', raw, ''] for raw in (3, '4,0', 0, None, 2.5, 2)])
        groups, added, _launch, meta = self.parse_source()
        items = self.all_items(groups)
        self.assertEqual(added, 4)
        self.assertEqual(len(items), 4)
        valid = [item for item in items if item['qty_valid']]
        invalid = [item for item in items if not item['qty_valid']]
        self.assertEqual(len(valid), 1)
        self.assertEqual(valid[0]['qty'], '9')
        self.assertEqual(len(valid[0]['qty_sources']), 3)
        for source, position in zip(valid[0]['qty_sources'], (0, 1, 5)):
            self.assertIs(source, meta['rows'][position])
        self.assertEqual([item['qty'] for item in invalid], ['0', '—', '2.5'])
        self.assertEqual(len(meta['rows']), 6)
        self.assertTrue(all(len(item['qty_sources']) == 1 for item in invalid))

    def test_duplicate_lr_segments_retain_source_multiplicity_after_edit(self):
        self.make_source([['LS 10', 'LR 10; LR 10; LR 20', 3, '']])
        groups, added, _launch, meta = self.parse_source()
        ten, twenty = self.all_items(groups)
        self.assertEqual(added, 2)
        self.assertEqual((ten['qty'], twenty['qty']), ('6', '3'))
        self.assertIs(ten['qty_sources'][0], meta['rows'][0])
        self.assertIs(ten['qty_sources'][1], meta['rows'][0])
        self.assertIs(twenty['qty_sources'][0], meta['rows'][0])
        apply_quantity_edit(groups, 4, '5,0')
        self.assertEqual((ten['qty'], twenty['qty']), ('10', '5'))
        self.assertEqual(len(ten['qty_sources']), 2)
        self.assertEqual(quantity_corrections(meta), [{'row': 4, 'col': 3, 'value': '5'}])

    def test_invalid_repeated_segments_do_not_merge_and_still_edit_together(self):
        self.make_source([['LS 10', 'LR 10; LR 10', 0, '']])
        groups, added, _launch, meta = self.parse_source()
        items = self.all_items(groups)
        self.assertEqual(added, 2)
        self.assertTrue(all(not item['qty_valid'] for item in items))
        self.assertIs(items[0]['qty_sources'][0], items[1]['qty_sources'][0])
        apply_quantity_edit(groups, 4, 3)
        self.assertEqual([item['qty'] for item in items], ['3', '3'])
        self.assertEqual(len(items), 2)
        self.assertEqual(meta['rows'][0]['qty_raw'], '0')

    def test_row_edit_updates_every_lr_group_and_same_row_source_copy(self):
        self.make_source([['LS 10', 'LR 10; LR 20', None, '']])
        groups, _added, _launch, meta = self.parse_source()
        source = meta['rows'][0]
        copied_source = dict(source)
        groups['synthetic-other-group'] = [{'part_name': 'ALT', 'qty': '—',
                                           'qty_sources': [copied_source]}]
        self.assertEqual(apply_quantity_edit(groups, '4', '5.0'), '5')
        for item in self.all_items(groups):
            self.assertEqual(item['qty'], '5')
            self.assertTrue(item['qty_valid'])
            self.assertEqual(item['qty_error'], '')
        for item_source in (source, copied_source):
            self.assertEqual(item_source['qty_value'], '5')
            self.assertTrue(item_source['qty_edited'])
            self.assertEqual(item_source['qty_raw'], '')
        self.assertEqual(quantity_corrections(meta), [{'row': 4, 'col': 3, 'value': '5'}])
        self.assert_source_untouched()

    def test_aggregate_refresh_after_edit_keeps_unedited_source_amount(self):
        self.make_source([['LS 10', 'LR 10', 3, ''], ['LS 10', 'LR 10', 4, '']])
        groups, _added, _launch, meta = self.parse_source()
        apply_quantity_edit(groups, 4, 5)
        item = self.all_items(groups)[0]
        self.assertEqual(item['qty'], '9')
        self.assertEqual([source['qty_raw'] for source in item['qty_sources']], ['3', '4'])
        self.assertEqual([source['qty_value'] for source in item['qty_sources']], ['5', '4'])
        self.assertFalse(meta['rows'][1]['qty_edited'])

    def test_unknown_row_and_invalid_edit_do_not_mutate_state(self):
        self.make_source([['LS 10', 'LR 10', 3, '']])
        groups, _added, _launch, meta = self.parse_source()
        before = deepcopy(groups)
        for row, value in ((99, 5), (4, '5.5'), (4, False), (0, 5)):
            with self.subTest(row=row, value=value):
                with self.assertRaises(ValueError):
                    apply_quantity_edit(groups, row, value)
                self.assertEqual(groups, before)
                self.assertFalse(meta['rows'][0]['qty_edited'])

    def test_corrections_only_include_edited_rows_and_validate_again(self):
        self.make_source([['LS 10', 'LR 10', 3, ''], ['LS 20', 'LR 20', 0, '']])
        groups, _added, _launch, meta = self.parse_source()
        self.assertEqual(quantity_corrections(meta), [])
        apply_quantity_edit(groups, 5, '2,0')
        self.assertEqual(quantity_corrections(meta), [{'row': 5, 'col': 3, 'value': '2'}])
        self.assertEqual(meta['rows'][1]['qty_raw'], '0')
        meta['rows'][1]['qty_value'] = '2.5'
        refresh_item_quantities(self.all_items(groups))
        self.assertFalse(self.all_items(groups)[1]['qty_valid'])
        with self.assertRaises(ValueError):
            quantity_corrections(meta)

    def test_corrections_deduplicate_cells_but_reject_conflicts_or_bad_columns(self):
        self.make_source([['LS 10', 'LR 10', 3, '']])
        groups, _added, _launch, meta = self.parse_source()
        apply_quantity_edit(groups, 4, 5)
        source = meta['rows'][0]
        self.assertEqual(quantity_corrections({'rows': [source, source]}),
                         [{'row': 4, 'col': 3, 'value': '5'}])
        conflict = dict(source, qty_value='6')
        with self.assertRaises(ValueError):
            quantity_corrections({'rows': [source, conflict]})
        with self.assertRaises(ValueError):
            quantity_corrections({'rows': [dict(source, qty_col=0)]})


class StrictExcelCopyTests(SyntheticExcelCase):
    def test_corrected_copy_writes_numeric_quantity_preserves_style_and_source(self):
        self.make_source([['LS 10', 'LR 10 (note)', '=SUM(1,2)', '']])
        groups, _added, _launch, meta = self.parse_source()
        _old, _kind, style = self.read_cell(self.source, 'C4')
        apply_quantity_edit(groups, 4, '5,0')
        result = excel_fix.write_fixed_excel(
            str(self.source), meta['rows'], lambda name: 'newPart', str(self.target),
            quantity_changes=quantity_corrections(meta))
        value, kind, actual_style = self.read_cell(self.target, 'C4')
        self.assertEqual(value, 5)
        self.assertIs(type(value), int)
        self.assertEqual(kind, 'n')
        self.assertEqual(actual_style, style)
        self.assertEqual(self.read_cell(self.target, 'B4')[0], 'LR newPart (note)')
        self.assertEqual(result['quantity_changed'], [{'row': 4, 'col': 3,
                                                      'old': '=SUM(1,2)', 'new': 5}])
        self.assert_source_untouched()

    def test_bool_cell_is_not_skipped_just_because_true_equals_one(self):
        self.make_source([['LS 10', 'LR 10', True, '']])
        result = excel_fix.write_fixed_excel(
            str(self.source), [], lambda name: None, str(self.target),
            quantity_changes=[{'row': 4, 'col': 3, 'value': 1}])
        value, kind, _style = self.read_cell(self.target, 'C4')
        self.assertIs(type(value), int)
        self.assertEqual((value, kind), (1, 'n'))
        self.assertEqual(result['quantity_changed'][0]['old'], True)
        self.assert_source_untouched()

    def test_invalid_changes_are_all_rejected_before_any_workbook_load(self):
        self.make_source([['LS 10', 'LR 10', 3, '']])
        invalid = ([{'row': 4, 'col': 3, 'value': 0}],
                   [{'row': 4, 'col': 3, 'value': '5.5'}],
                   [{'row': 4, 'col': 3, 'value': False}],
                   [{'row': 0, 'col': 3, 'value': 5}],
                   [{'row': True, 'col': 3, 'value': 5}],
                   [{'row': 4, 'col': 3.5, 'value': 5}],
                   [{'row': 1048577, 'col': 3, 'value': 5}],
                   [{'row': 4, 'col': 16385, 'value': 5}],
                   [{'row': 4, 'col': 3, 'value': 5}, {'row': 5, 'col': 3, 'value': None}],
                   [{'row': 4, 'col': 3, 'value': 5}, {'row': 4, 'col': 3, 'value': 6}])
        for changes in invalid:
            with self.subTest(changes=changes):
                with mock.patch.object(excel_fix, 'fix_excel_archive') as archive, \
                     mock.patch.object(excel_fix.openpyxl, 'load_workbook') as load:
                    with self.assertRaises(ValueError):
                        excel_fix.write_fixed_excel(str(self.source), [], lambda name: None,
                                                    str(self.target), quantity_changes=changes)
                    archive.assert_not_called()
                    load.assert_not_called()
                self.assertFalse(self.target.exists())
                self.assert_source_untouched()

    def test_merged_quantity_cell_is_rejected_before_resolver_or_save(self):
        self.make_source([['LS 10', 'LR 10', 3, ''], ['LS 20', 'LR 20', None, '']],
                         merged='C4:C5')
        resolver = mock.Mock(return_value='newPart')
        for row in (4, 5):
            with self.subTest(row=row):
                with self.assertRaisesRegex(ValueError, 'объединённой'):
                    excel_fix.write_fixed_excel(
                        str(self.source), [{'row': 4, 'lr_col': 2}], resolver, str(self.target),
                        quantity_changes=[{'row': row, 'col': 3, 'value': 5}])
                self.assertFalse(self.target.exists())
                self.assert_source_untouched()
        resolver.assert_not_called()

    def test_old_four_argument_call_preserves_original_quantity(self):
        self.make_source([['LS 10', 'LR 10', '5,0', '']])
        _groups, _added, _launch, meta = self.parse_source()
        result = excel_fix.write_fixed_excel(str(self.source), meta['rows'],
                                            lambda name: 'newPart', str(self.target))
        self.assertEqual(result['quantity_changed'], [])
        self.assertEqual(self.read_cell(self.target, 'C4')[0], '5,0')
        self.assert_source_untouched()

    def test_existing_target_gets_the_same_unique_backup_protection(self):
        self.make_source([['LS 10', 'LR 10', 0, '']])
        excel_fix.write_fixed_excel(str(self.source), [], lambda name: None, str(self.target),
                                    quantity_changes=[{'row': 4, 'col': 3, 'value': 3}])
        old_target = self.target.read_bytes()
        result = excel_fix.write_fixed_excel(
            str(self.source), [], lambda name: None, str(self.target),
            quantity_changes=[{'row': 4, 'col': 3, 'value': 4}])
        backup = Path(result['backup'])
        self.assertTrue(backup.name.startswith(self.target.name + '.'))
        self.assertTrue(backup.name.endswith('.bak'))
        self.assertEqual(backup.read_bytes(), old_target)
        self.assertEqual(self.read_cell(self.target, 'C4')[0], 4)
        self.assert_source_untouched()

    def test_atomic_replace_failure_preserves_source_and_existing_target(self):
        self.make_source([['LS 10', 'LR 10', 0, '']])
        old_target = b'PREVIOUS TARGET BYTES'
        self.target.write_bytes(old_target)
        with mock.patch.object(excel_fix.os, 'replace', side_effect=PermissionError('locked')):
            with self.assertRaises(PermissionError):
                excel_fix.write_fixed_excel(
                    str(self.source), [], lambda name: None, str(self.target),
                    quantity_changes=[{'row': 4, 'col': 3, 'value': 5}])
        self.assertEqual(self.target.read_bytes(), old_target)
        self.assertFalse(any(path.name.startswith('.excel-fix-') for path in self.root.iterdir()))
        self.assert_source_untouched()

    def test_atomic_fsync_failure_preserves_source_and_existing_target(self):
        self.make_source([['LS 10', 'LR 10', 0, '']])
        old_target = b'PREVIOUS TARGET BYTES'
        self.target.write_bytes(old_target)
        with mock.patch.object(excel_fix.os, 'fsync', side_effect=OSError('disk failure')):
            with self.assertRaises(OSError):
                excel_fix.write_fixed_excel(
                    str(self.source), [], lambda name: None, str(self.target),
                    quantity_changes=[{'row': 4, 'col': 3, 'value': 5}])
        self.assertEqual(self.target.read_bytes(), old_target)
        self.assertFalse(any(path.name.startswith('.excel-fix-') for path in self.root.iterdir()))
        self.assert_source_untouched()


if __name__ == '__main__':
    unittest.main()
