"""Sheet-size parsing regressions: synthetic XLSX only, no user folders/SYM reads."""
import hashlib
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock


ROOT = Path(__file__).absolute().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import naming
import excel_parser
import openpyxl


class SheetSpecTests(unittest.TestCase):
    def assert_size(self, text, x, y, thick=None):
        info = naming.parse_material_row(text)
        self.assertTrue(info['sheet_size_found'], text)
        self.assertEqual(info['sheet_size_status'], 'found')
        self.assertEqual((info['sheet_x'], info['sheet_y']), (x, y))
        if thick is not None:
            self.assertEqual(info['thick'], thick)
        return info

    def test_separators_decimal_styles_and_both_triple_orders(self):
        for separator in ('x', 'X', 'х', 'Х', '×', '*'):
            for decimal in ('1.0', '1,0'):
                for numbers in ((decimal, '1500', '3000'),
                                ('3000', '1500', decimal),
                                (decimal, '3000', '1500'),
                                ('1500', '3000', decimal)):
                    with self.subTest(separator=separator, numbers=numbers):
                        text = 'Лист ' + (' \u00a0' + separator + '\u00a0 ').join(numbers) + 'мм.'
                        info = self.assert_size(text, 3000, 1500, '1.0')
                        self.assertEqual(info['sheet_size_text'], '3000x1500')

    def test_decimal_sheet_sides_are_formatted_without_trailing_zeroes(self):
        info = self.assert_size('Лист 1,0×1500,0×3000.00', 3000, 1500, '1.0')
        self.assertEqual(info['sheet_size_text'], '3000x1500')
        self.assertIsInstance(info['sheet_x'], int)
        self.assertIsInstance(info['sheet_y'], int)
        info = self.assert_size('Лист 1,5*1250,5*2500.25', 2500.25, 1250.5, '1.5')
        self.assertEqual(info['sheet_size_text'], '2500.25x1250.5')

    def test_explicit_standard_size_is_not_the_fallback(self):
        explicit = self.assert_size('Лист 1,0х1250х2500', 2500, 1250, '1.0')
        missing = naming.parse_material_row('Лист х/к БТ-1,0 ГОСТ 19904-90')
        self.assertEqual((missing['sheet_x'], missing['sheet_y']), (2500, 1250))
        self.assertFalse(missing['sheet_size_found'])
        self.assertEqual(missing['sheet_size_status'], 'missing')
        self.assertEqual(missing['sheet_size_text'], '')
        self.assertEqual(missing['thick'], '1.0')
        self.assertEqual(explicit['sheet_size_text'], '2500x1250')

    def test_empty_and_unknown_material_keep_legacy_numeric_defaults(self):
        for text in ('', 'Неизвестный материал', 'лист'):
            with self.subTest(text=text):
                info = naming.parse_material_row(text)
                self.assertEqual(info['thick'], '0')
                self.assertEqual((info['sheet_x'], info['sheet_y']), (2500, 1250))
                self.assertFalse(info['sheet_size_found'])
                self.assertEqual(info['sheet_size_status'], 'missing')
                self.assertEqual(info['sheet_size_text'], '')

    def test_separate_thickness_markers_and_pair_orders(self):
        for marker in ('БТ-0,8', 'толщина: 0.8 мм', 't=0,8mm', 's 0.8'):
            for size in ('(2500х1250)', '(1250×2500)'):
                with self.subTest(marker=marker, size=size):
                    self.assert_size('Лист х/к %s ГОСТ 19904-90 %s' % (marker, size),
                                     2500, 1250, '0.8')

    def test_pair_does_not_become_thickness(self):
        self.assert_size('Лист (1250x2500) ГОСТ 19904-90', 2500, 1250, '0')

    def test_perforation_grade_and_gost_numbers_are_not_sheet_candidates(self):
        text = '01.00014 Лист перфор. ст.08X18H10 Rv 2,5х4,0 0,8х1000х2000 (AISI304)'
        self.assert_size(text, 2000, 1000, '0.8')
        no_sheet = naming.parse_material_row(
            '01.00014 Лист перфор. ст.08X18H10 Rv 2,5х4,0 ГОСТ 19904-90')
        self.assertFalse(no_sheet['sheet_size_found'])
        self.assertEqual(no_sheet['thick'], '0')

    def test_primary_triple_wins_over_incidental_note_pairs(self):
        info = self.assert_size('Лист 1,0х1500х3000 (примечание: 250x400; Rv 2,5х4,0)',
                                3000, 1500, '1.0')
        self.assertEqual(info['sheet_size_text'], '3000x1500')
        self.assert_size('Лист 1,0х1500х3000 (пакет полиэтиленовый 250x400мм.)',
                         3000, 1500, '1.0')

    def test_repeated_and_swapped_triples_are_one_full_specification(self):
        text = ('Stainless steel sheet (size 1.0х1250x2500mm,) / '
                'Лист нержавеющий 1,00х2500х1250мм (AISI304)')
        info = self.assert_size(text, 2500, 1250, '1.0')
        self.assertEqual(info['family'], 'n304')
        self.assertEqual(info['folder_code'], '1.0n')
        self.assertEqual(info['sheet_size_text'], '2500x1250')
        self.assert_size('Лист 1,0х1250х2500 / 2500x1250x1.0', 2500, 1250, '1.0')

    def test_repeated_swapped_pairs_are_one_size(self):
        self.assert_size('Лист БТ-0,8 (2500х1250) / (1250x2500)', 2500, 1250, '0.8')

    def test_conflicting_full_specs_are_ambiguous(self):
        for text in ('Лист 1,0х1250х2500 / 1,0х1500х3000',
                     'Лист 1,0х1500х3000 / 2,0х1500х3000'):
            with self.subTest(text=text):
                info = naming.parse_material_row(text)
                self.assertFalse(info['sheet_size_found'])
                self.assertEqual(info['sheet_size_status'], 'ambiguous')
                self.assertEqual(info['sheet_size_text'], '')
                self.assertEqual((info['sheet_x'], info['sheet_y']), (2500, 1250))
                self.assertEqual(info['thick'], '1.0')

    def test_conflicting_pairs_with_separate_thickness_are_ambiguous(self):
        info = naming.parse_material_row('Лист БТ-0,8 (2500x1250) / (3000x1500)')
        self.assertFalse(info['sheet_size_found'])
        self.assertEqual(info['sheet_size_status'], 'ambiguous')
        self.assertEqual(info['thick'], '0.8')

    def test_explicit_second_sheet_format_is_not_an_incidental_note(self):
        info = naming.parse_material_row('Лист 1,0х1250х2500; формат: 3000x1500')
        self.assertFalse(info['sheet_size_found'])
        self.assertEqual(info['sheet_size_status'], 'ambiguous')

    def test_real_header_shapes_include_zinc_marker_and_parenthesized_spec(self):
        cases = [
            ('01.00006930225 Лист нержавеющий 3,0х1500х3000мм. (08Х18Н11 / AISI 304 L)',
             3000, 1500, '3.0'),
            ('01.0902302 Лист алюминиевый АМг3М 2х1200х3000мм ГОСТ21631-76',
             3000, 1200, '2'),
            ('01.000010 Лист х/к БТ-0,8 ГОСТ19904-90 К260В (2500х1250)',
             2500, 1250, '0.8'),
            ('01.0000701 Лист оцинкованный А-НО-0,7х1250х2500мм. ст08пс. ГОСТ14918-80',
             2500, 1250, '0.7'),
            ('01.000068 Лист нерж.12Х18Н10Т (8,0х1430х2290мм) ГОСТ5582-75',
             2290, 1430, '8.0'),
            ('01.0000891560 Лист г/к 10,0х1500х6000 ст.10-20 ГОСТ19903-74',
             6000, 1500, '10.0'),
        ]
        for text, x, y, thick in cases:
            with self.subTest(text=text):
                self.assert_size(text, x, y, thick)

    def test_all_confirmed_sizes_on_synthetic_headers(self):
        sizes = ((2500, 1250), (1500, 1250), (2400, 1250), (3000, 1500),
                 (3000, 1200), (3000, 1250), (2000, 1000), (1800, 1250),
                 (6000, 1500), (2290, 1430), (1250, 1000))
        for x, y in sizes:
            with self.subTest(size=(x, y)):
                info = self.assert_size('Лист 0,8х%dх%d' % (y, x), x, y, '0.8')
                self.assertEqual(info['sheet_size_text'], '%dx%d' % (x, y))

    def test_family_codes_tti_and_lexical_thickness_are_preserved(self):
        for material, family in (('х/к', 'fe37'), ('нержавеющий AISI304', 'n304'),
                                 ('нержавеющий AISI316', 'n316'),
                                 ('нержавеющий зеркальный', 'zerk'),
                                 ('алюминиевый', 'al'), ('оцинкованный', 'zn'),
                                 ('луженый', 'sn'), ('медный', 'cu')):
            text = 'Лист %s 1,0х1250х2500' % material
            with self.subTest(material=material):
                info = naming.parse_material_row(text, tti=True)
                self.assertEqual(info['thick'], '1.0')
                self.assertEqual(info['family'], family)
                self.assertEqual(info['folder_code'], '1.0' + naming.FAMILY_FOLDER_SUFFIX[family])
                self.assertEqual(info['rns_code'], '1.0' + naming.FAMILY_RNS_SUFFIX[family] + '-nofoil')
        self.assertEqual(naming.parse_material_row('Лист 1х1250х2500')['thick'], '1')
        self.assertEqual(naming.parse_material_row('Лист 1,00х1250х2500')['thick'], '1.00')

    def test_invalid_nonpositive_or_out_of_range_specs_do_not_look_found(self):
        for text in ('Лист -1x1250x2500', 'Лист 1x-1250x2500',
                     'Лист 1x1250x-2500', 'Лист 0x1250x2500',
                     'Лист 1x0x2500', 'Лист 1x1250x100000',
                     'Лист 1x1250x2500x2', 'Лист 2,5x4,0'):
            with self.subTest(text=text):
                self.assertFalse(naming.parse_material_row(text)['sheet_size_found'])

    def test_penopolystyrene_and_package_instruction_are_not_material_truth(self):
        text = ('ПКИ: Плита пенополистирольная ПСБ-С М35 2000х1000х20; '
                'Пакет полиэтиленовый ПНД 250х400мм. (толщ.13мкм)')
        self.assertFalse(naming.is_material_header(text))
        info = naming.parse_material_row(text)
        self.assertFalse(info['sheet_size_found'])
        self.assertEqual(info['sheet_size_status'], 'missing')
        self.assertTrue(naming.is_material_header('01.00002 Лист х/к 1,0х1250х2500'))


class ExcelSheetMetadataTests(unittest.TestCase):
    def setUp(self):
        base = ROOT / 'qa' / 'temp' / 'sheet-size-parsing'
        base.mkdir(parents=True, exist_ok=True)
        self.temp = tempfile.TemporaryDirectory(prefix='synthetic-', dir=str(base))
        self.root = Path(self.temp.name)
        self.assertEqual(os.path.commonpath([str(base.absolute()), str(self.root.absolute())]),
                         str(base.absolute()))
        self.addCleanup(self.temp.cleanup)
        self.source = self.root / 'source.xlsx'

    def make_workbook(self, rows):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(['Запуск в производство № 321'])
        ws.append(['Дец. №', 'Сервисные файлы', 'Кол-во по запуску, шт.',
                   'Технологической инструкции'])
        for row in rows:
            ws.append(row)
        wb.save(self.source)
        wb.close()

    def parse_source(self):
        original = hashlib.sha256(self.source.read_bytes()).digest()
        with mock.patch.object(os, 'walk', side_effect=AssertionError('Unexpected folder scan')):
            result = excel_parser.parse_excel(str(self.source))
        self.assertEqual(hashlib.sha256(self.source.read_bytes()).digest(), original)
        self.assertEqual({path.name for path in self.root.iterdir()}, {'source.xlsx'})
        self.assertEqual(len(result), 4)
        return result

    def test_short_group_key_and_lr_quantity_metadata_are_unchanged(self):
        header = '01.00002 Лист х/к 1,0х1250х2500мм'
        lr = '  LR 10; LR 20; LR 30;  '
        self.make_workbook([[header], ['LS 10', lr, 3, 'ТТИ']])
        groups, added, launch, meta = self.parse_source()
        key = header + '  |  С ТТИ'
        self.assertEqual(list(groups), [key])
        self.assertEqual(added, 3)
        self.assertEqual(launch, '321')
        self.assertEqual([item['part_name'] for item in groups[key]], ['10', '20', '30'])
        self.assertEqual([item['qty'] for item in groups[key]], ['3'] * 3)
        self.assertEqual(meta['col_serv'], 2)
        self.assertEqual(meta['rows'][0]['lr'], '10')
        self.assertEqual(meta['rows'][0]['lr_cell'], lr)
        self.assertEqual(meta['rows'][0]['material'], header)
        info = meta['group_info'][key]
        self.assertEqual(info['material_row'], 3)
        self.assertEqual(info['sheet_size_text'], '2500x1250')
        self.assertTrue(info['sheet_size_found'])
        self.assertEqual(info['rns_code'], '1.0-nofoil')

    def test_long_headers_keep_late_sizes_and_do_not_mix_groups(self):
        prefix = '01.00002 Лист х/к ' + 'подтверждённое описание ' * 12
        first = prefix + '1,0х1250х2500мм'
        second = prefix + '1,0х1500х3000мм'
        self.assertEqual(first[:180], second[:180])
        self.make_workbook([[first], ['LS 10', 'LR 10', 5, ''],
                            [second], ['LS 10', 'LR 10', 7, '']])
        groups, added, _launch, meta = self.parse_source()
        self.assertEqual(added, 2)
        self.assertEqual(len(groups), 2)
        first_key, second_key = first + '  |  БЕЗ ТТИ', second + '  |  БЕЗ ТТИ'
        self.assertEqual(groups[first_key][0]['qty'], '5')
        self.assertEqual(groups[second_key][0]['qty'], '7')
        self.assertEqual(meta['group_info'][first_key]['sheet_size_text'], '2500x1250')
        self.assertEqual(meta['group_info'][second_key]['sheet_size_text'], '3000x1500')
        self.assertEqual(meta['group_info'][first_key]['material_row'], 3)
        self.assertEqual(meta['group_info'][second_key]['material_row'], 5)
        self.assertEqual(meta['rows'][1]['material'], second)

    def test_tti_groups_have_the_same_size_but_distinct_legacy_rns_codes(self):
        header = 'Лист нержавеющий 1,0х1500х3000 (AISI316)'
        self.make_workbook([[header], ['LS 10', 'LR 10', 1, 'ТТИ'],
                            ['LS 20', 'LR 20', 2, ''], ['LS 30', 'LR 30', 3, 'abc.001']])
        groups, _added, _launch, meta = self.parse_source()
        self.assertEqual(len(groups), 2)
        with_tti = meta['group_info'][header + '  |  С ТТИ']
        without = meta['group_info'][header + '  |  БЕЗ ТТИ']
        self.assertEqual(with_tti['sheet_size_text'], without['sheet_size_text'])
        self.assertEqual(with_tti['rns_code'], '1.0n316-nofoil')
        self.assertEqual(without['rns_code'], '1.0n316')

    def test_unknown_material_still_returns_group_info_with_explicit_missing_status(self):
        self.make_workbook([['LS 10', 'LR 10', 1, '']])
        groups, _added, _launch, meta = self.parse_source()
        key = next(iter(groups))
        info = meta['group_info'][key]
        self.assertIsNone(info['material_row'])
        self.assertFalse(info['sheet_size_found'])
        self.assertEqual(info['sheet_size_status'], 'missing')
        self.assertEqual(info['sheet_size_text'], '')

    def test_penopolystyrene_instruction_does_not_replace_current_material(self):
        header = 'Лист х/к 1,0х1250х2500'
        instruction = 'ПКИ: Плита пенополистирольная 2000х1000х20; Пакет ПНД 250х400мм'
        self.make_workbook([[header], ['LS 10', 'LR 10', 2, ''],
                            [instruction], ['LS 10', 'LR 10', 3, '']])
        groups, added, _launch, meta = self.parse_source()
        key = header + '  |  БЕЗ ТТИ'
        self.assertEqual(list(groups), [key])
        self.assertEqual(added, 1)
        self.assertEqual(groups[key][0]['qty'], '5')
        self.assertEqual(meta['group_info'][key]['material_row'], 3)
        self.assertEqual(meta['group_info'][key]['sheet_size_text'], '2500x1250')

    def test_only_material_cell_is_used_not_arbitrary_neighbor_instructions(self):
        header = 'Лист БТ-0,8 (2500х1250)'
        neighbor = 'Пенополистирольная прокладка: 400x250. ' * 12
        self.make_workbook([[header, neighbor], ['LS 10', 'LR 10', 1, '']])
        groups, _added, _launch, meta = self.parse_source()
        key = header + '  |  БЕЗ ТТИ'
        self.assertEqual(list(groups), [key])
        self.assertEqual(meta['group_info'][key]['thick'], '0.8')
        self.assertEqual(meta['group_info'][key]['sheet_size_text'], '2500x1250')

    def test_ambiguous_header_is_preserved_but_never_marked_found(self):
        header = 'Лист 1,0х1250х2500 / 1,0х1500х3000'
        self.make_workbook([[header], ['LS 10', 'LR 10', 1, '']])
        groups, _added, _launch, meta = self.parse_source()
        key = next(iter(groups))
        self.assertFalse(meta['group_info'][key]['sheet_size_found'])
        self.assertEqual(meta['group_info'][key]['sheet_size_status'], 'ambiguous')
        self.assertEqual(meta['group_info'][key]['sheet_size_text'], '')


if __name__ == '__main__':
    unittest.main()
