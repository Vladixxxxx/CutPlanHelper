"""Legacy Excel PDF context regressions on new private workbooks only."""
import copy
import hashlib
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
_ISOLATION = tempfile.TemporaryDirectory(prefix='cph-pdf-legacy-import-', dir=str(ROOT / 'tests'))
os.environ.setdefault('CUTPLAN_DATA_DIR', os.path.join(_ISOLATION.name, 'data'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', os.path.join(_ISOLATION.name, 'templates'))

import openpyxl
import excel_parser
import pdf_report


class LegacyExcelPdfContextTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='legacy-excel-', dir=_ISOLATION.name)
        self.addCleanup(self.temp.cleanup)
        self.fixed = Path(self.temp.name) / 'source.xlsx'
        workbook = openpyxl.Workbook()
        try:
            sheet = workbook.active
            sheet.append(['Запуск в производство № 42'])
            sheet.append(['Сервисные файлы', 'Кол-во по запуску', 'Технологической инструкции'])
            sheet.append(['Лист х/к 1,0х1250х2500'])
            sheet.append(['LR 10.1 (01-001-24)', 2])
            workbook.save(str(self.fixed))
        finally:
            workbook.close()
        self.fingerprint = hashlib.sha256(self.fixed.read_bytes()).hexdigest()

    def parsed(self):
        return excel_parser.parse_excel(str(self.fixed), preserve_positions=True)

    def assert_rejected(self, prepared, errors, expected):
        self.assertTrue(any(expected in error for error in errors), errors)
        self.assertEqual(prepared['grouped_parts'], {})
        self.assertFalse(prepared.get('fixed_excel_fingerprint'))

    def test_real_legacy_reader_does_not_need_a_normalized_workbook_fingerprint(self):
        groups, _count, _launch, meta = self.parsed()
        self.assertTrue(groups)
        self.assertFalse(meta.get('normalized'))
        self.assertFalse(meta.get('working_fingerprint'))
        self.assertFalse(meta.get('working_signature'))
        prepared, errors = pdf_report.prepare_project_context(corrected_excel=str(self.fixed))
        self.assertEqual(errors, [])
        self.assertEqual(prepared['launch'], '42')
        self.assertEqual(prepared['fixed_excel_fingerprint'], self.fingerprint)
        self.assertEqual(len(prepared['grouped_parts']), 1)
        self.assertEqual(next(iter(prepared['grouped_parts'].values()))[0]['qty'], '2')
        self.assertEqual(hashlib.sha256(self.fixed.read_bytes()).hexdigest(), self.fingerprint)

    def test_originally_normalized_workbook_still_requires_reader_fingerprint(self):
        parsed = self.parsed()
        parsed[3]['normalized'] = True
        with mock.patch.object(excel_parser, 'parse_excel', return_value=parsed):
            prepared, errors = pdf_report.prepare_project_context(corrected_excel=str(self.fixed))
        self.assert_rejected(prepared, errors, 'не подтвердил отпечаток')

    def test_normalized_workbook_reader_hash_must_match_the_actual_file(self):
        parsed = self.parsed()
        parsed[3].update(normalized=True, working_fingerprint='WRONG READER HASH')
        with mock.patch.object(excel_parser, 'parse_excel', return_value=parsed):
            prepared, errors = pdf_report.prepare_project_context(corrected_excel=str(self.fixed))
        self.assert_rejected(prepared, errors, 'изменился во время чтения')

    def test_normalized_reader_signature_is_still_accepted(self):
        parsed = self.parsed()
        parsed[3].update(normalized=True, working_signature={'sha256': self.fingerprint})
        with mock.patch.object(excel_parser, 'parse_excel', return_value=parsed):
            prepared, errors = pdf_report.prepare_project_context(corrected_excel=str(self.fixed))
        self.assertEqual(errors, [])
        self.assertEqual(prepared['fixed_excel_fingerprint'], self.fingerprint)
        self.assertTrue(prepared['grouped_parts'])

    def test_legacy_file_changed_while_reading_is_not_accepted_as_current_facts(self):
        real_parser = excel_parser.parse_excel
        def changed(path, **kwargs):
            result = real_parser(path, **kwargs)
            self.fixed.write_bytes(b'changed after legacy workbook was read')
            return result
        with mock.patch.object(excel_parser, 'parse_excel', side_effect=changed):
            prepared, errors = pdf_report.prepare_project_context(corrected_excel=str(self.fixed))
        self.assert_rejected(prepared, errors, 'изменился во время чтения')

    def test_legacy_read_does_not_change_the_callers_context_or_reuse_stale_hash(self):
        context = {'fixed_excel': str(self.fixed), 'fixed_excel_fingerprint': 'STALE HASH',
                   'grouped_parts': {'old': [{'part_name': 'OLD'}]}, 'group_info': {}}
        before = copy.deepcopy(context)
        prepared, errors = pdf_report.prepare_project_context(context)
        self.assertEqual(errors, [])
        self.assertEqual(context, before)
        self.assertEqual(prepared['fixed_excel_fingerprint'], self.fingerprint)
        self.assertNotIn('old', prepared['grouped_parts'])


if __name__ == '__main__':
    unittest.main()
