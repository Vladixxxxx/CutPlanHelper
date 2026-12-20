"""LS A identities, selected SYM round trips and rank-priority regressions."""
import copy
import os
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest import mock
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
_ISOLATION = tempfile.TemporaryDirectory(prefix='cph-lsa-import-')
os.environ.setdefault('CUTPLAN_DATA_DIR', str(Path(_ISOLATION.name) / 'data'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', str(Path(_ISOLATION.name) / 'templates'))

import fitz
import openpyxl
import excel_parser
import file_index
import naming
import pdf_editor
import pdf_report
import project_excel
import project_model
import rns_logic
import sym_names
import sym_parser
import sym_resolution
import ui
import verify_grouped

CODE = '480.024.00.04221'
NAME = 'LS A ' + CODE
MATERIAL = 'Лист нержавеющий 1,5х1250х2500мм AISI304 с пленкой LASER-FILM'


def make_sym(path, name=NAME, area=1960653.639):
    text = ('<RadanCompoundDocument><RadanAttributes>'
            '<Attr num="110" value="%s"/><Attr num="119" value="AISI-1.8kW"/>'
            '<Attr num="120" value="1.5"/><Attr num="169" value="mm"/>'
            '<Attr num="165" value="1880.964946"/><Attr num="166" value="1165.273709"/>'
            '<Attr num="162" value="%s"/><Attr num="122" value="7"/>'
            '</RadanAttributes></RadanCompoundDocument>') % (escape(name), area)
    Path(path).write_text(text, encoding='utf-8')
    return str(path)


def make_source(path, designation=NAME):
    book = openpyxl.Workbook()
    sheet = book.active
    sheet['A1'] = 'Запуск в производство №942'
    sheet['L18'] = 'Сервисные файлы'
    sheet['W18'] = '№ Технологической инструкции'
    sheet['AB18'] = 'Кол-во по Запуску, шт.'
    sheet['B24'] = MATERIAL
    sheet['C25'] = designation
    sheet['G25'] = 'Панель верхняя'
    sheet['AB25'] = 2
    book.save(path)
    book.close()


class LsaWorkflowTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix='cph-lsa-workflow-')
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.local = make_sym(self.root / (NAME + '.sym'))
        self.source = self.root / 'source.xlsx'
        make_source(self.source)

    def context(self):
        groups, count, launch, meta = excel_parser.parse_excel(self.source, preserve_positions=True)
        project_model.ensure_project_groups(groups, meta)
        project_model.ensure_rns_names(groups, meta, 'zapusk 942')
        item = next(iter(groups.values()))[0]
        item.update(part_name=NAME, server_name=NAME, server_path=self.local,
                    project_path=self.local, found_path=self.local, status='Файл найден и доступен',
                    resolution_state='available', attributes=sym_parser.parse_sym_attributes(self.local))
        return groups, meta, item

    def test_letter_is_preserved_and_cyrillic_a_is_the_same_identity(self):
        for value in ('LS A ' + CODE, 'LS А ' + CODE, 'ЛС А ' + CODE, 'LS A' + CODE):
            with self.subTest(value=value):
                self.assertEqual(naming.ls_token(value), 'A ' + CODE)
                self.assertEqual(project_model.part_identity(value), 'A' + CODE + '|')
                self.assertEqual(sym_names.canon_code(value), 'A' + CODE)
        self.assertNotEqual(project_model.part_identity(NAME), project_model.part_identity('LR ' + CODE))

    def test_source_without_lr_does_not_invent_a_bare_lr(self):
        groups, count, launch, meta = excel_parser.parse_excel(self.source, preserve_positions=True)
        item = next(iter(groups.values()))[0]
        self.assertEqual((count, launch), (1, '942'))
        self.assertEqual(item['part_name'], NAME)
        self.assertEqual(meta['rows'][0]['ls'], 'A ' + CODE)
        self.assertIn('НЕТ LR', item['note'])

    def test_bare_server_lr_cannot_beat_a_local_lettered_drawing(self):
        wrong = make_sym(self.root / ('LR ' + CODE + '.sym'), 'LR ' + CODE, 2092671.69)
        result = sym_resolution.resolve_symbol(NAME, {CODE.lower(): [wrong]},
            local_index={('A' + CODE).lower(): [self.local]}, links={})
        self.assertEqual(result['path'], self.local)
        self.assertEqual(result['status'], 'available')
        self.assertNotIn(wrong, [c['path'] for c in result['candidates']])

    def test_cyrillic_local_filename_and_duplicate_correct_variants_are_not_silently_selected(self):
        second = make_sym(self.root / ('LS А ' + CODE + '.sym'), 'LS А ' + CODE)
        result = sym_resolution.resolve_symbol(NAME, {},
            local_index={('A' + CODE).lower(): [self.local, second]}, links={})
        self.assertEqual(result['status'], 'ambiguous')
        self.assertEqual(result['path'], '')

    def test_explicit_manual_path_is_still_honoured_not_auto_replaced(self):
        wrong = make_sym(self.root / ('LR ' + CODE + '.sym'), 'LR ' + CODE)
        result = sym_resolution.resolve_symbol(NAME, {}, local_index={('A' + CODE).lower(): [self.local]},
            links={}, preferred_path=wrong)
        self.assertEqual(result['path'], wrong)
        self.assertEqual(result['source'], 'manual')

    def test_local_rescan_preserves_letter_and_numbered_variant_bucket(self):
        make_sym(self.root / ('LR ' + CODE + ' 1.sym'), 'LR ' + CODE + ' 1')
        owner = types.SimpleNamespace(local_sym_dir=types.SimpleNamespace(get=lambda: str(self.root)),
            local_sym_index={}, local_sym_info=mock.Mock())
        ui.RadanApp.rescan_local_sym(owner)
        self.assertIn(('A' + CODE).lower(), owner.local_sym_index)
        self.assertEqual(owner.local_sym_index[('A' + CODE).lower()], [self.local])
        self.assertNotIn(self.local, owner.local_sym_index.get(CODE.lower(), []))

    def test_working_excel_round_trip_keeps_full_name_path_and_report_membership(self):
        groups, meta, item = self.context()
        working = self.root / 'working.xlsx'
        project_excel.write_project_excel(working, groups, meta, '942', str(self.source), backup=False)
        book = openpyxl.load_workbook(working)
        self.assertEqual(book['Перечень']['J2'].value, NAME)
        book.close()
        reread, count, launch, saved = project_excel.read_project_excel(working)
        selected = next(iter(reread.values()))[0]
        self.assertEqual(selected['server_name'], NAME)
        self.assertEqual(selected['server_path'], self.local)
        context = {'grouped_parts': reread, 'group_info': saved['group_info'], 'rns_names': saved['rns_names']}
        self.assertIn(project_model.part_identity(NAME), pdf_report.project_part_index(context))
        self.assertEqual((count, launch), (1, '942'))

    def test_old_lr_ls_artifact_repairs_only_when_selected_provenance_proves_it(self):
        groups, meta, item = self.context()
        working = self.root / 'working.xlsx'
        project_excel.write_project_excel(working, groups, meta, '942', str(self.source), backup=False)
        book = openpyxl.load_workbook(working)
        book['Перечень']['J2'] = 'LR ' + NAME
        book.save(working)
        book.close()
        selected = next(iter(project_excel.read_project_excel(working)[0].values()))[0]
        self.assertEqual(selected['server_name'], NAME)
        self.assertEqual(selected['server_path'], self.local)
        book = openpyxl.load_workbook(working)
        book['Перечень']['J2'] = 'LS A 480.024.00.99999'
        book.save(working)
        book.close()
        selected = next(iter(project_excel.read_project_excel(working)[0].values()))[0]
        self.assertEqual(selected['server_path'], '')
        self.assertEqual(selected['lookup_name'], 'LS A 480.024.00.99999')

    def test_actual_ls_pdf_matches_selected_ls_even_with_historical_no_lr_note(self):
        groups, meta, item = self.context()
        pdf = self.root / 'card.pdf'
        with fitz.open() as book:
            page = book.new_page()
            page.insert_text((25, 50), NAME + ' 2')
            book.save(str(pdf))
        records = pdf_editor.parse_pdf_part_records(str(pdf))
        self.assertEqual([(r['prefix'], r['name'], r['qty']) for r in records], [('LS', 'A ' + CODE, 2)])
        context = {'grouped_parts': groups, 'group_info': meta['group_info'], 'rns_names': meta['rns_names']}
        matched, errors = pdf_report.match_pdf_group(records, {'draw_name': 'card', 'w': 2500, 'h': 1250}, context)
        self.assertEqual(matched, next(iter(groups)))
        self.assertEqual(errors, [])
        unbound = copy.deepcopy(context)
        for selected in next(iter(unbound['grouped_parts'].values())):
            for field in ('server_path', 'project_path', 'found_path'):
                selected[field] = ''
        self.assertNotIn(project_model.part_identity(NAME), pdf_report.project_part_index(unbound))

    def test_pdf_parts_include_the_nonempty_continuation_page(self):
        pdf = self.root / 'continuation.pdf'
        with fitz.open() as book:
            for _ in range(2):
                book.new_page()
            book[0].insert_text((25, 50), 'Drawing Name first page')
            book[1].insert_text((25, 50), NAME + ' 2')
            book.save(str(pdf))
        records = pdf_editor.parse_pdf_part_records(str(pdf))
        self.assertEqual([(r['prefix'], r['name'], r['qty']) for r in records], [('LS', 'A ' + CODE, 2)])

    def test_verification_displays_ls_a_and_exact_counts_without_false_missing_rows(self):
        groups, meta, item = self.context()
        working = self.root / 'working.xlsx'
        project_excel.write_project_excel(working, groups, meta, '942', str(self.source), backup=False)
        name = next(iter(meta['rns_names'].values()))
        schedule = ('<RadanSchedule><JobDetails><JobName>job</JobName><SheetSource><Sheet>'
            '<Material>AISI304</Material><Thickness>1.5</Thickness><ThickUnits>mm</ThickUnits>'
            '<SheetX>2500</SheetX><SheetY>1250</SheetY><SheetUnits>mm</SheetUnits></Sheet></SheetSource>'
            '</JobDetails><Parts><Part><Symbol>%s</Symbol><Number>2</Number><Priority>5</Priority>'
            '<Material>AISI304</Material><Thickness>1.5</Thickness><ThickUnits>mm</ThickUnits>'
            '</Part></Parts></RadanSchedule>') % escape(self.local)
        (self.root / name).write_text(schedule, encoding='utf-8')
        drg = '<RadanCompoundDocument><Part><FilePath>%s</FilePath><NumOff>2</NumOff></Part><NumberSheets>1</NumberSheets></RadanCompoundDocument>' % escape(self.local)
        (self.root / 'card.drg').write_text(drg, encoding='utf-8')
        result = verify_grouped.compare_project(str(self.root), str(working))
        self.assertEqual(result['errors'], [])
        self.assertEqual(len(result['rows']), 1)
        self.assertEqual(result['rows'][0]['display'], NAME)
        self.assertEqual([result['rows'][0][key] for key in ('excel', 'rns', 'drg')], [2, 2, 2])
        self.assertEqual(result['rows'][0]['status'], 'OK')


class PriorityRankRegressionTests(unittest.TestCase):
    def test_942_outlier_does_not_collapse_the_other_parts_to_nine(self):
        areas = [1960653.639, 124544.0017, 88536.57298, 83925.71895, 73563.72736,
                 46006.44174, 20984.28849, 9161.519793, 892.9357737]
        result = rns_logic.assign_group_priorities([{'area': a} for a in areas])
        self.assertEqual([r['priority'] for r in result], [str(i) for i in range(1, 10)])

    def test_equal_displayed_areas_share_rank_despite_export_roundoff(self):
        result = rns_logic.assign_group_priorities([{'area': 1000000}, {'area': 9161.519793},
            {'area': 9161.519818}, {'area': 500}])
        self.assertEqual([r['priority'] for r in result], ['1', '5', '5', '9'])

    def test_linear_mode_remains_explicit_and_unknown_distribution_is_rejected(self):
        items = [{'area': 1}, {'area': 5.5}, {'area': 8.5}, {'area': 9}]
        self.assertEqual([r['priority'] for r in rns_logic.assign_group_priorities(items)], ['9', '6', '4', '1'])
        self.assertEqual([r['priority'] for r in rns_logic.assign_group_priorities(items,
            {'priority_distribution': 'linear'})], ['9', '5', '2', '1'])
        with self.assertRaises(ValueError):
            rns_logic.assign_group_priorities(items, {'priority_distribution': 'unknown'})


if __name__ == '__main__':
    unittest.main()
