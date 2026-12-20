"""PDF exact-context, source-version and configuration safeguards on private fixtures."""
import copy
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT), str(ROOT / 'tests')]
import fitz
import config_store
import pdf_editor
import pdf_report
import pdf_panel
import project_excel
import project_model
from test_pdf_workflow import context_for, builtin_fonts_only


def variable(value):
    result = types.SimpleNamespace(value=value)
    result.get = lambda: result.value
    result.set = lambda value: setattr(result, 'value', value)
    return result


def make_card(path, sheets='1', lr='38.0020 (11)', material='AISI321-1.8kW'):
    lines = ['Drawing Name card Issue 1', 'Material ' + material, 'Sheet Size 2500x1250',
             'Run Time 0 Hrs. 12 Min. 0 Sec.', 'LR ' + lr + ' 1']
    if sheets is not None:
        lines.insert(3, 'Number of Sheets ' + str(sheets))
    with fitz.open() as document:
        page = document.new_page(width=500, height=350)
        page.insert_text((20, 25), '\n'.join(lines), fontsize=10)
        data = document.tobytes()
    Path(path).write_bytes(data)
    return str(path)


def context(root, material='Лист нержавеющий 1,0х1250х2500 (AISI 321)'):
    value = context_for()
    value['root'] = str(root)
    value['group_info']['group-a'].update(material_text=material, family='n321', film=False)
    return value


class PdfContextSafetyTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory(prefix='pdf-context-safety-')
        self.addCleanup(work.cleanup)
        self.root = Path(work.name)
        self.raw = self.root / 'raw.pdf'
        make_card(self.raw)
        self.context = context(self.root)

    def working(self, value=None):
        value = copy.deepcopy(value or self.context)
        meta = {'group_info': value['group_info'], 'rns_names': value.get('rns_names', {})}
        project_model.ensure_project_groups(value['grouped_parts'], meta)
        target = self.root / 'Перечень_исправленный.xlsx'
        project_excel.write_project_excel(str(target), value['grouped_parts'], meta, '42', '', '', backup=False)
        return target

    def info(self):
        return pdf_report.describe_project_pdf(str(self.raw), self.context, settings={'excel_auto': True})

    def test_absent_or_bad_sheet_counts_are_unknown_with_visible_issue(self):
        for value in (None, '1.9', '0', '-2', 'NaN'):
            with self.subTest(value=value):
                make_card(self.raw, sheets=value)
                info = self.info()
                self.assertIsNone(info['num_sheets'])
                self.assertIsNone(pdf_report.report_row(info, 1)[4])
                self.assertTrue(any('Number of Sheets' in error for error in info['errors']))

    def test_integral_decimal_and_grouped_integer_counts_remain_exact(self):
        for value, expected in (('1.0', '1'), ('3', '3'), ('1 000', '1000')):
            make_card(self.raw, sheets=value)
            self.assertEqual(self.info()['num_sheets'], expected)

    def test_unknown_count_cannot_stamp_or_replace_an_existing_good_output(self):
        output = self.root / 'out.pdf'
        output.write_bytes(b'KEEP PRIOR OUTPUT')
        success, error = pdf_editor.overlay_parameters_on_pdf(str(self.raw), str(output), {'num_sheets': None}, [], None)
        self.assertFalse(success)
        self.assertIn('Количество листов', error)
        self.assertEqual(output.read_bytes(), b'KEEP PRIOR OUTPUT')
        self.assertEqual(list(self.root.glob('.cutplan-pdf-*')), [])

    def test_same_fixed_path_is_reparsed_instead_of_trusting_stale_in_memory_material(self):
        fixed = self.working()
        stale = copy.deepcopy(self.context)
        stale['fixed_excel'] = str(fixed)
        stale['fixed_excel_fingerprint'] = hashlib.sha256(fixed.read_bytes()).hexdigest()
        changed = copy.deepcopy(self.context)
        changed['group_info']['group-a'].update(material_text='Лист оцинкованный 1,0х1250х2500', family='zn')
        self.working(changed)
        prepared, errors = pdf_report.prepare_project_context(stale)
        self.assertEqual(errors, [])
        material = next(iter(prepared['group_info'].values()))['material_text']
        self.assertIn('оцинкованный', material)
        self.assertEqual(prepared['fixed_excel_fingerprint'], hashlib.sha256(fixed.read_bytes()).hexdigest())
        self.assertIn('AISI 321', stale['group_info']['group-a']['material_text'])

    def test_unsaved_context_is_not_presented_as_fixed_disk_facts(self):
        fixed = self.working()
        for flag in ('unsaved_changes', 'project_dirty'):
            with self.subTest(flag=flag):
                value = dict(self.context, fixed_excel=str(fixed), **{flag: True})
                with mock.patch('excel_parser.parse_excel') as parser:
                    prepared, errors = pdf_report.prepare_project_context(value)
                parser.assert_not_called()
                self.assertEqual(prepared['grouped_parts'], {})
                self.assertTrue(any('несохран' in error for error in errors))

    def test_missing_exact_fixed_does_not_fall_back_to_stale_groups(self):
        value = dict(self.context, fixed_excel=str(self.root / 'missing.xlsx'))
        prepared, errors = pdf_report.prepare_project_context(value)
        self.assertTrue(errors)
        self.assertEqual(prepared['grouped_parts'], {})

    def test_failed_exact_read_does_not_reuse_old_context_fingerprint(self):
        value = dict(self.context, fixed_excel=str(self.root / 'missing.xlsx'),
                     fixed_excel_fingerprint='OLD UNVERIFIED HASH')
        prepared, errors = pdf_report.prepare_project_context(value)
        self.assertTrue(errors)
        self.assertFalse(prepared.get('fixed_excel_fingerprint'))

    def test_report_carries_verified_excel_observation_and_context_revision(self):
        fixed = self.working()
        value = dict(self.context, fixed_excel=str(fixed), data_revision=7)
        result = pdf_report.build_project_report(str(self.root), context=value)
        self.assertEqual(result['fixed_excel'], str(fixed))
        self.assertEqual(result['data_revision'], 7)
        self.assertEqual(result['fixed_excel_fingerprint'], hashlib.sha256(fixed.read_bytes()).hexdigest())

    def test_excel_changed_during_report_drops_stale_proof_rows_and_printable_paths(self):
        fixed = self.working()
        value = dict(self.context, fixed_excel=str(fixed), data_revision=7)
        scan = pdf_report.scan_project_pdfs
        def changed(root):
            result = scan(root)
            fixed.write_bytes(b'changed after exact read')
            return result
        with mock.patch.object(pdf_report, 'scan_project_pdfs', side_effect=changed):
            result = pdf_report.build_project_report(str(self.root), context=value, include_planned=True)
        self.assertEqual(result['fixed_excel_fingerprint'], '')
        self.assertEqual(result['rows'], [])
        self.assertEqual(result['files'], [])
        self.assertTrue(any('изменился' in error for error in result['errors']))

    def test_context_only_legacy_API_still_works_without_inventing_a_disk_file(self):
        prepared, errors = pdf_report.prepare_project_context(self.context)
        self.assertEqual(errors, [])
        self.assertEqual(prepared['grouped_parts'], self.context['grouped_parts'])

    def test_root_switch_discards_old_file_state_before_a_worker_snapshot(self):
        other = self.root / 'other'; other.mkdir()
        owner = types.SimpleNamespace(project_context=self.context, input_dir=variable(str(self.root)),
            processing=False, printing=False, s={}, file_data={'raw.pdf': self.info()}, pdf_files=['raw.pdf'],
            current_filename='raw.pdf', processed_files=['old.pdf'], report_rows=[['OLD']],
            _resolved_context={'OLD': True}, _scan_signature=None, _files_signature=mock.Mock(return_value=()),
            load_file_list=mock.Mock())
        pdf_panel.PdfPanel.set_project_context(owner, context(other, 'Лист оцинкованный 1,0х1250х2500'))
        self.assertEqual(owner.file_data, {})
        self.assertEqual(owner.pdf_files, [])
        self.assertIsNone(owner.current_filename)
        self.assertEqual(owner._resolved_context, {})
        owner.load_file_list.assert_called_once()

    def test_same_basename_from_another_root_cannot_reuse_material_film_or_extra(self):
        other = self.root / 'other'; other.mkdir()
        fresh = other / 'raw.pdf'; make_card(fresh)
        old = self.info()
        old.update(manual_fields=['material', 'film', 'extra'], material='WRONG OLD MATERIAL', film=True, extra='ONLY A')
        new_context = context(other, 'Лист оцинкованный 1,0х1250х2500')
        new_context['group_info']['group-a']['film_possible'] = False
        owner = types.SimpleNamespace(input_dir=variable(str(other)), project_context=new_context,
                                      file_data={'raw.pdf': old}, s={'excel_auto': True})
        snapshot = pdf_panel.PdfPanel._snapshot_context(owner)
        self.assertEqual(snapshot['pdf_overrides'], {})
        result = pdf_report.describe_project_pdf(str(fresh), new_context, settings={'excel_auto': True},
                                                overrides=snapshot['pdf_overrides'].get('raw.pdf'))
        self.assertEqual(result['material'], 'оцинк.')
        self.assertFalse(result['film'])
        self.assertNotIn('extra', result)

    def test_same_source_manual_edits_survive_only_its_exact_file_version(self):
        info = self.info()
        info.update(manual_fields=['material'], material='KEEP MANUAL')
        owner = types.SimpleNamespace(input_dir=variable(str(self.root)), project_context=self.context,
                                      file_data={'raw.pdf': info}, s={'excel_auto': True})
        snapshot = pdf_panel.PdfPanel._snapshot_context(owner)
        override = snapshot['pdf_overrides']['raw.pdf']
        fresh = pdf_report.describe_project_pdf(str(self.raw), self.context, settings={'excel_auto': True}, overrides=override)
        self.assertEqual(fresh['material'], 'KEEP MANUAL')
        old_stat = self.raw.stat()
        make_card(self.raw, sheets='2')
        os.utime(str(self.raw), ns=(old_stat.st_atime_ns, old_stat.st_mtime_ns))
        changed = pdf_report.describe_project_pdf(str(self.raw), self.context, settings={'excel_auto': True}, overrides=override)
        self.assertNotEqual(changed['source_signature']['sha256'], info['source_signature']['sha256'])
        self.assertNotEqual(changed['material'], 'KEEP MANUAL')

    def test_replaced_source_after_load_cannot_write_old_group_or_material(self):
        info = self.info()
        info.update(out_name='out.pdf', x=30, y=220, lines=[])
        make_card(self.raw, lr='99.1', material='ZN-1.8kW')
        output = self.root / 'out.pdf'
        success, error = pdf_editor.overlay_parameters_on_pdf(str(self.raw), str(output), info, [], None)
        self.assertFalse(success)
        self.assertIn('изменился', error)
        self.assertFalse(output.exists())

    def test_source_modified_during_overlay_is_rejected_before_atomic_commit(self):
        info = self.info()
        output = self.root / 'out.pdf'; output.write_bytes(b'KEEP')
        replacement = self.root / 'replacement.pdf'
        make_card(replacement, lr='99.1')
        replacement_bytes = replacement.read_bytes()
        original_save = fitz.Document.save
        def save_then_change(document, target, **kwargs):
            result = original_save(document, target, **kwargs)
            self.raw.write_bytes(replacement_bytes)
            return result
        with builtin_fonts_only(), mock.patch.object(fitz.Document, 'save', new=save_then_change):
            success, error = pdf_editor.overlay_parameters_on_pdf(str(self.raw), str(output), info, [], None)
        self.assertFalse(success)
        self.assertIn('изменился', error)
        self.assertEqual(output.read_bytes(), b'KEEP')
        self.assertEqual(list(self.root.glob('.cutplan-pdf-*')), [])

    def test_fixed_excel_changed_during_overlay_is_rejected_before_commit(self):
        fixed = self.root / 'version-only.xlsx'; fixed.write_bytes(b'OLD WORKING VERSION')
        info = self.info()
        info.update(_fixed_excel_path=str(fixed), _fixed_excel_fingerprint=hashlib.sha256(fixed.read_bytes()).hexdigest())
        output = self.root / 'out.pdf'; output.write_bytes(b'KEEP')
        original_save = fitz.Document.save
        def save_then_change(document, target, **kwargs):
            result = original_save(document, target, **kwargs)
            fixed.write_bytes(b'NEW WORKING VERSION')
            return result
        with builtin_fonts_only(), mock.patch.object(fitz.Document, 'save', new=save_then_change):
            success, error = pdf_editor.overlay_parameters_on_pdf(str(self.raw), str(output), info, [], None)
        self.assertFalse(success)
        self.assertIn('Excel изменился', error)
        self.assertEqual(output.read_bytes(), b'KEEP')

    def test_process_preflight_refuses_unknown_count_and_unsaved_context_without_starting_thread(self):
        for count, dirty in ((None, False), ('1', True)):
            with self.subTest(count=count, dirty=dirty):
                owner = types.SimpleNamespace(processing=False, _loading=False, printing=False,
                    input_dir=variable(str(self.root)), pdf_files=['raw.pdf'],
                    file_data={'raw.pdf': {'group_key': 'group-a', 'num_sheets': count}}, on_option_change=mock.Mock(),
                    _snapshot_context=lambda: dict(self.context, unsaved_changes=dirty))
                with mock.patch.object(pdf_panel.messagebox, 'showwarning') as warn, \
                        mock.patch.object(pdf_panel.threading, 'Thread') as thread:
                    pdf_panel.PdfPanel._process(owner, is_batch=True)
                warn.assert_called_once()
                thread.assert_not_called()
                self.assertFalse((self.root / 'Отчеты').exists())

    def test_display_name_cleans_only_the_row_and_keeps_physical_names_and_paths(self):
        info = self.info()
        info['out_name'] = '1.3_01_P60 zapusk 913-0.6.pdf'
        before = copy.deepcopy(info)
        self.assertEqual(pdf_report.report_row(info, 1)[3], 'P60 zapusk 913-0.6')
        self.assertEqual(info, before)


class PdfSettingsStorageSafetyTests(unittest.TestCase):
    def test_startup_bad_config_guard_prevents_overwriting_even_a_restored_valid_file(self):
        with tempfile.TemporaryDirectory(prefix='pdf-settings-guard-') as folder:
            path = Path(folder) / 'config.json'; path.write_text('{"keep": 42}', encoding='utf-8')
            backup = Path(folder) / 'config.json.bak'; backup.write_bytes(b'KEEP BACKUP')
            top = types.SimpleNamespace(_config_error='damaged at startup', _persist=mock.Mock())
            owner = types.SimpleNamespace(winfo_toplevel=lambda: top, s={'defaults': True},
                                          project_context={'root': folder}, input_dir=variable(folder))
            before = path.read_bytes(), backup.read_bytes()
            with mock.patch.object(config_store, 'CONFIG_FILE', str(path)), \
                    mock.patch.object(config_store, 'save_config') as save:
                self.assertFalse(pdf_panel.PdfPanel.save_settings(owner))
            top._persist.assert_not_called(); save.assert_not_called()
            self.assertEqual((path.read_bytes(), backup.read_bytes()), before)

    def test_integrated_PDF_settings_route_through_shared_controller_and_committed_root(self):
        with tempfile.TemporaryDirectory(prefix='pdf-settings-route-') as folder:
            top = types.SimpleNamespace(_config_error='', _persist=mock.Mock(return_value=True))
            owner = types.SimpleNamespace(winfo_toplevel=lambda: top, s={},
                project_context={'root': folder}, input_dir=variable(str(Path(folder) / 'UNCOMMITTED')))
            with mock.patch.object(config_store, 'save_config') as save:
                self.assertTrue(pdf_panel.PdfPanel.save_settings(owner))
            self.assertEqual(owner.s['pdf_last_dir'], folder)
            top._persist.assert_called_once(); save.assert_not_called()

    def test_standalone_PDF_settings_propagate_central_corrupt_config_refusal(self):
        with tempfile.TemporaryDirectory(prefix='pdf-settings-corrupt-') as folder:
            path = Path(folder) / 'config.json'; path.write_bytes(b'{ BROKEN')
            backup = Path(folder) / 'config.json.bak'; backup.write_bytes(b'KEEP BACKUP')
            owner = types.SimpleNamespace(winfo_toplevel=lambda: types.SimpleNamespace(), s={},
                project_context={'root': folder}, input_dir=variable(folder))
            with mock.patch.object(config_store, 'CONFIG_FILE', str(path)), \
                    mock.patch.object(config_store, 'DATA_DIR', folder), \
                    mock.patch.object(config_store, 'TEMPLATES_DIR', str(Path(folder) / 'Templates')):
                self.assertFalse(pdf_panel.PdfPanel.save_settings(owner))
            self.assertEqual(path.read_bytes(), b'{ BROKEN')
            self.assertEqual(backup.read_bytes(), b'KEEP BACKUP')


if __name__ == '__main__':
    unittest.main()
