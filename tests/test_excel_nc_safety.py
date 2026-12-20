"""Regression tests use synthetic temp XLSX/NC, fake resolvers and mocked walks."""
from copy import copy
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest
from unittest import mock

APP_ROOT = Path(__file__).resolve().parents[1]
if str(APP_ROOT) not in sys.path:
    sys.path.insert(0, str(APP_ROOT))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import excel_fix
import excel_parser
import nc_organizer


def resolver_for(mapping):
    def resolve(name):
        # This resolver is deliberately local and never accesses SYM/config data.
        core = re.split(r'\s*[\(\[]', name, maxsplit=1)[0].strip()
        return mapping.get(core)
    return resolve


class ExcelSafetyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='cph-excel-test-')
        self.addCleanup(self.temp.cleanup)
        self.source = Path(self.temp.name) / 'source.xlsx'
        self.target = Path(self.temp.name) / 'corrected.xlsx'

    def make_source(self, value='LR 10; LR 20; LR 30;'):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(['Дец. №', 'Сервисные файлы', 'Кол-во по запуску, шт.',
                   'Технологической инструкции'])
        ws.append(['LS 10', value, 3, 'ТТИ'])
        cell = ws['B2']
        cell.font = Font(name='Arial', size=13, bold=True, italic=True, color='AA0033')
        cell.fill = PatternFill('solid', fgColor='00CCFF')
        cell.border = Border(left=Side(style='thin', color='112233'))
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
        cell.number_format = '@'
        wb.save(self.source)
        wb.close()
        return [{'row': 2, 'lr_col': 2, 'lr': '10', 'lr_cell': value}]

    def read_value(self, path):
        wb = openpyxl.load_workbook(path)
        try:
            return wb.active['B2'].value
        finally:
            wb.close()

    def test_parser_retains_full_lr_cell_and_old_token(self):
        value = '  LR 10; LR 20; LR 30;  '
        self.make_source(value)
        groups, added, launch, meta = excel_parser.parse_excel(str(self.source))
        self.assertEqual(meta['rows'][0]['lr'], '10')
        self.assertEqual(meta['rows'][0]['lr_cell'], value)
        self.assertEqual(added, 3)

    def test_all_lr_segments_are_rewritten_without_losing_non_lr(self):
        rows = self.make_source('LR 10; LR 20; LR 30; LS 40; комментарий;')
        before = self.source.read_bytes()
        result = excel_fix.write_fixed_excel(
            str(self.source), rows, resolver_for({'10': '11', '20': '21', '30': '31'}),
            str(self.target))
        self.assertEqual(self.read_value(self.target),
                         'LR 11; LR 21; LR 31; LS 40; комментарий;')
        self.assertEqual(self.source.read_bytes(), before)
        self.assertEqual(len(result['changed']), 1)
        self.assertIsNone(result['backup'])
        self.assertTrue({'target', 'changed', 'unchanged', 'skipped', 'total'} <= set(result))

    def test_annotations_spacing_and_semicolons_in_notes_survive(self):
        value = '  LR 10 (гнуть; LR 999);  LR 20 [note] ; комментарий;'
        rows = self.make_source(value)
        resolve = mock.Mock(side_effect=resolver_for({'10': '11', '20': '21'}))
        excel_fix.write_fixed_excel(str(self.source), rows, resolve, str(self.target))
        self.assertEqual(self.read_value(self.target),
                         '  LR 11 (гнуть; LR 999);  LR 21 [note] ; комментарий;')
        self.assertEqual(resolve.call_count, 2)

    def test_unresolved_segment_stays_and_is_reported(self):
        rows = self.make_source('LR 10; LR 20; LS 30;')
        result = excel_fix.write_fixed_excel(
            str(self.source), rows, resolver_for({'10': '11'}), str(self.target))
        self.assertEqual(self.read_value(self.target), 'LR 11; LR 20; LS 30;')
        self.assertEqual(len(result['skipped']), 1)
        self.assertEqual(result['skipped'][0]['original'], '20')

    def test_legacy_metadata_without_lr_cell_uses_full_actual_cell(self):
        rows = self.make_source('LR 10; LR 20;')
        rows[0].pop('lr_cell')
        excel_fix.write_fixed_excel(
            str(self.source), rows, resolver_for({'10': '11', '20': '21'}),
            str(self.target))
        self.assertEqual(self.read_value(self.target), 'LR 11; LR 21;')

    def test_changed_cell_retains_original_style(self):
        rows = self.make_source('LR 10 (note);')
        wb = openpyxl.load_workbook(self.source)
        cell = wb.active['B2']
        style = (copy(cell.font), copy(cell.fill), copy(cell.border),
                 copy(cell.alignment), cell.number_format, copy(cell.protection))
        wb.close()
        excel_fix.write_fixed_excel(str(self.source), rows,
                                    resolver_for({'10': '11'}), str(self.target))
        wb = openpyxl.load_workbook(self.target)
        try:
            cell = wb.active['B2']
            actual = (copy(cell.font), copy(cell.fill), copy(cell.border),
                      copy(cell.alignment), cell.number_format, copy(cell.protection))
            self.assertEqual(actual, style)
        finally:
            wb.close()

    def test_unchanged_name_retains_exact_original_text(self):
        value = '  lr  10 (note)  ;'
        rows = self.make_source(value)
        result = excel_fix.write_fixed_excel(
            str(self.source), rows, resolver_for({'10': '10'}), str(self.target))
        self.assertEqual(self.read_value(self.target), value)
        self.assertEqual(result['unchanged'], 1)
        self.assertEqual(result['changed'], [])

    @unittest.skipUnless(os.name == 'nt', 'Windows case-insensitive guard')
    def test_case_only_target_cannot_overwrite_source(self):
        rows = self.make_source('LR 10;')
        before = self.source.read_bytes()
        with mock.patch.object(excel_fix, 'fix_excel_archive') as archive:
            with self.assertRaises(ValueError):
                excel_fix.write_fixed_excel(
                    str(self.source), rows, resolver_for({'10': '11'}),
                    str(self.source).upper())
            archive.assert_not_called()
        self.assertEqual(self.source.read_bytes(), before)

    def test_samefile_alias_is_rejected_before_loading(self):
        rows = self.make_source('LR 10;')
        with mock.patch.object(excel_fix.os.path, 'samefile', return_value=True):
            with mock.patch.object(excel_fix, 'fix_excel_archive') as archive:
                with self.assertRaises(ValueError):
                    excel_fix.write_fixed_excel(
                        str(self.source), rows, resolver_for({'10': '11'}),
                        str(self.target))
                archive.assert_not_called()

    def test_failed_workbook_save_keeps_source_and_existing_target(self):
        rows = self.make_source('LR 10;')
        before = self.source.read_bytes()
        self.target.write_bytes(b'EXISTING TARGET')

        def broken_save(wb, path):
            Path(path).write_bytes(b'PARTIAL XLSX')
            raise OSError('synthetic write failure')

        with mock.patch.object(openpyxl.workbook.workbook.Workbook, 'save',
                               autospec=True, side_effect=broken_save):
            with self.assertRaises(OSError):
                excel_fix.write_fixed_excel(
                    str(self.source), rows, resolver_for({'10': '11'}), str(self.target))
        self.assertEqual(self.source.read_bytes(), before)
        self.assertEqual(self.target.read_bytes(), b'EXISTING TARGET')
        self.assertEqual(sorted(os.listdir(self.temp.name)), ['corrected.xlsx', 'source.xlsx'])

    def test_failed_replace_keeps_target_and_makes_complete_backup(self):
        rows = self.make_source('LR 10;')
        before = self.source.read_bytes()
        self.target.write_bytes(b'EXISTING TARGET')
        with mock.patch.object(excel_fix.os, 'replace',
                               side_effect=PermissionError('synthetic lock')):
            with self.assertRaises(PermissionError):
                excel_fix.write_fixed_excel(
                    str(self.source), rows, resolver_for({'10': '11'}), str(self.target))
        self.assertEqual(self.source.read_bytes(), before)
        self.assertEqual(self.target.read_bytes(), b'EXISTING TARGET')
        names = os.listdir(self.temp.name)
        self.assertFalse(any(n.startswith('.excel-fix-') for n in names))
        backups = [n for n in names if n.endswith('.bak')]
        self.assertEqual(len(backups), 1)
        self.assertEqual((Path(self.temp.name) / backups[0]).read_bytes(), b'EXISTING TARGET')

    def test_existing_target_backup_does_not_overwrite_an_older_backup(self):
        rows = self.make_source('LR 10;')
        self.target.write_bytes(b'EXISTING TARGET')
        older = Path(str(self.target) + '.bak')
        older.write_bytes(b'OLDER BACKUP')
        result = excel_fix.write_fixed_excel(
            str(self.source), rows, resolver_for({'10': '11'}), str(self.target))
        self.assertEqual(Path(result['backup']).read_bytes(), b'EXISTING TARGET')
        self.assertEqual(older.read_bytes(), b'OLDER BACKUP')
        self.assertEqual(self.read_value(self.target), 'LR 11;')


class NcSafetyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='cph-nc-test-')
        self.addCleanup(self.temp.cleanup)
        self.project = Path(self.temp.name) / 'project'
        self.project.mkdir()
        self.base = Path(self.temp.name) / 'output'
        self.source = self.project / 'a.nc'
        self.content = b'( Material: Steel-1.8, test )\nG01 X10\n'
        self.source.write_bytes(self.content)

    def target_path(self, base=None, machine='1.8', relative='a.nc'):
        base = self.base if base is None else base
        return base / 'Программы' / machine / 'project' / relative

    def run_root(self):
        with mock.patch.object(nc_organizer.os, 'walk',
                               return_value=[(str(self.project), [], ['a.nc'])]):
            return nc_organizer.organize_nc_files(str(self.project), str(self.base))

    def test_new_copy_and_identical_repeat_do_not_overwrite(self):
        first = self.run_root()
        target = self.target_path()
        self.assertEqual(target.read_bytes(), self.content)
        self.assertEqual(len(first['copied']), 1)
        with mock.patch.object(nc_organizer, '_copy_new') as copy_new:
            second = self.run_root()
            copy_new.assert_not_called()
        self.assertEqual(len(second['unchanged']), 1)
        self.assertEqual(second['copied'], [])
        self.assertEqual(second['skipped'], [])
        self.assertEqual(second['overwritten'], [])
        self.assertEqual(self.source.read_bytes(), self.content)

    def test_different_existing_target_is_conflict_not_overwrite(self):
        target = self.target_path()
        target.parent.mkdir(parents=True)
        target.write_bytes(b'MANUALLY EDITED NC')
        with self.assertLogs(level='WARNING'):
            result = self.run_root()
        self.assertEqual(target.read_bytes(), b'MANUALLY EDITED NC')
        self.assertEqual(self.source.read_bytes(), self.content)
        self.assertEqual(len(result['conflicts']), 1)
        self.assertEqual(result['skipped'][0]['reason'], 'conflict')
        self.assertEqual(result['copied'], [])
        self.assertEqual(result['overwritten'], [])

    def test_nested_output_is_pruned_and_repeat_does_not_grow(self):
        base = self.project / 'nested'
        base.mkdir()
        inputs = self.project / 'inputs'
        inputs.mkdir()
        second = inputs / 'b.nc'
        second.write_bytes(b'( Material: Steel-1.8, test )\nG01 X20\n')
        root = str(self.project)
        nested = str(base)
        source_subdir = str(inputs)

        def synthetic_walk(path, onerror):
            self.assertEqual(path, root)
            dirs = ['nested', 'inputs']
            yield root, dirs, ['a.nc']
            self.assertIn('nested', dirs)
            nested_dirs = ['Программы']
            yield nested, nested_dirs, []
            self.assertNotIn('Программы', nested_dirs)
            yield source_subdir, [], ['b.nc']

        with mock.patch.object(nc_organizer.os, 'walk', side_effect=synthetic_walk):
            first = nc_organizer.organize_nc_files(root, nested)
            second_run = nc_organizer.organize_nc_files(root, nested)
        self.assertEqual(len(first['copied']), 2)
        self.assertEqual(len(second_run['unchanged']), 2)
        self.assertEqual(second_run['copied'], [])
        self.assertEqual(second_run['conflicts'], [])
        self.assertEqual(self.target_path(base=base).read_bytes(), self.content)
        self.assertTrue(self.target_path(base=base, relative=os.path.join('inputs', 'b.nc')).is_file())
        forbidden_extra = self.target_path(base=base).parent / 'nested'
        self.assertFalse(forbidden_extra.exists())

    def test_even_a_mocked_output_root_is_skipped_without_reading_it(self):
        root = str(self.project)
        output = str(self.base / 'Программы')
        output_dirs = ['1.8']
        with mock.patch.object(nc_organizer.os, 'walk',
                               return_value=[(root, [], []), (output, output_dirs, ['a.nc'])]):
            with mock.patch.object(nc_organizer, 'read_head') as read_head:
                result = nc_organizer.organize_nc_files(root, str(self.base))
                read_head.assert_not_called()
        self.assertEqual(output_dirs, [])
        self.assertEqual(result['copied'], [])

    def test_target_created_by_competing_writer_is_not_overwritten(self):
        target = self.target_path()

        def race(source, destination):
            Path(destination).write_bytes(b'COMPETING WRITER')
            raise FileExistsError('synthetic race')

        with mock.patch.object(nc_organizer, '_copy_new', side_effect=race):
            with self.assertLogs(level='WARNING'):
                result = self.run_root()
        self.assertEqual(target.read_bytes(), b'COMPETING WRITER')
        self.assertEqual(len(result['conflicts']), 1)
        self.assertEqual(result['overwritten'], [])

    def test_failed_new_copy_cleans_partial_target_and_keeps_source(self):
        with mock.patch.object(nc_organizer.os, 'fsync',
                               side_effect=OSError('synthetic disk failure')):
            with self.assertLogs(level='ERROR'):
                result = self.run_root()
        self.assertEqual(self.source.read_bytes(), self.content)
        self.assertFalse(self.target_path().exists())
        self.assertEqual(result['copied'], [])
        self.assertEqual(len(result['skipped']), 1)

    def test_copy_new_exclusive_creation_never_changes_existing_file(self):
        target = self.target_path()
        target.parent.mkdir(parents=True)
        target.write_bytes(b'KEEP')
        with self.assertRaises(FileExistsError):
            nc_organizer._copy_new(str(self.source), str(target))
        self.assertEqual(target.read_bytes(), b'KEEP')

    def test_unrelated_programs_source_folder_is_not_actual_output(self):
        source_dir = self.project / 'Программы'
        source_dir.mkdir()
        (source_dir / 'b.nc').write_bytes(self.content)
        synthetic = [(str(self.project), ['Программы'], []),
                     (str(source_dir), [], ['b.nc'])]
        with mock.patch.object(nc_organizer.os, 'walk', return_value=synthetic):
            result = nc_organizer.organize_nc_files(str(self.project), str(self.base))
        self.assertEqual(len(result['copied']), 1)
        self.assertTrue(self.target_path(relative=os.path.join('Программы', 'b.nc')).is_file())


if __name__ == '__main__':
    unittest.main()
