"""Settings routing and safe opening of archived projects on private fixtures."""
import copy
import hashlib
import os
from pathlib import Path
import sys
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT), str(ROOT / 'tests')]
import openpyxl
import config_store
import pdf_panel
import pdf_report
import project_excel
import project_paths
import project_settings
import project_workflow
import ui
import test_first_settings_audit_regressions as fixtures


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


class FolderFixtures(fixtures.AuditBase):
    def empty_app(self):
        app = self.app({}, {'group_info': {}, 'rns_names': {}})
        app._project_update_group_dropdown = mock.Mock()
        app._project_default_base = str(self.base / 'old default')
        app.cfg['base_copy_dir'] = app._project_default_base
        app.base_copy_dir.set(app._project_default_base)
        app._project_edit_dialog = None
        app.create_backup_var.set(False)
        app.project_root_info = fixtures.Variable()
        app.pdf_panel = types.SimpleNamespace(set_project_context=mock.Mock())
        app._notify_project_context = types.MethodType(project_workflow.ProjectWorkflow._notify_project_context, app)
        return app

    def source(self, number='947', folder='arbitrary input'):
        directory = self.base / folder
        directory.mkdir(parents=True, exist_ok=True)
        path = directory / 'incoming.xlsx'
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.append(['Запуск в производство № ' + number])
        sheet.append(['Дец. №', 'Сервисные файлы', 'Кол-во по запуску, шт.', 'Технологической инструкции'])
        sheet.append(['Лист нержавеющий AISI 321 1,0х1250х2500'])
        sheet.append(['LS 10.1', 'LR 10.1', 2, ''])
        book.save(str(path)); book.close()
        return path

    def archived(self, number='947', filename='Перечень_исправленный.xlsx', source_file=None):
        directory = self.base / 'archives' / ('zapusk ' + number)
        directory.mkdir(parents=True, exist_ok=True)
        path = directory / filename
        groups, meta = fixtures.model()
        project_excel.write_project_excel(str(path), groups, meta, number,
                                         source_file=source_file or '', backup=False)
        return path


class SettingsFolderRoutingTests(FolderFixtures):
    def test_visible_base_routes_new_launch_even_when_cached_base_is_old(self):
        app = self.empty_app()
        parent = self.base / 'chosen parent' / 'custom archive'
        app.base_copy_dir.set(str(parent))
        original = self.source()
        before = digest(original)
        self.assertTrue(app._load_project_file(str(original)))
        root = parent / 'zapusk 947'
        self.assertEqual(app._project_root(), str(root))
        self.assertEqual(Path(app.fixed_excel_path).parent, root)
        self.assertEqual(app.target_rns_dir.get(), str(root))
        self.assertEqual(app.check_folder.get(), str(root))
        self.assertFalse((parent / '2026').exists())
        self.assertFalse((original.parent / 'Перечень_исправленный.xlsx').exists())
        self.assertEqual(digest(original), before)
        app._begin_first_tab_check.assert_called_once()

    def test_autosave_keeps_new_base_but_does_not_relocate_current_project(self):
        app = self.empty_app()
        current = app._project_root()
        chosen = str(self.base / 'new parent')
        app.base_copy_dir.set(chosen)
        self.assertTrue(ui.RadanApp._persist(app))
        self.assertEqual(config_store.load_config()['base_copy_dir'], chosen)
        self.assertEqual(app.cfg['base_copy_dir'], chosen)
        self.assertEqual(app._project_default_base, chosen)
        self.assertEqual(app._project_root(), current)
        self.assertEqual(app.cfg['check_folder'], current)
        self.assertFalse(Path(chosen).exists())

    def test_failed_autosave_does_not_commit_base_cache(self):
        app = self.empty_app()
        old = copy.deepcopy(app.cfg)
        old_base = app._project_default_base
        app.base_copy_dir.set(str(self.base / 'new parent'))
        with mock.patch.object(config_store, 'save_config', return_value=False):
            self.assertFalse(ui.RadanApp._persist(app))
        self.assertEqual(app.cfg, old)
        self.assertEqual(app._project_default_base, old_base)

    def test_invalid_visible_base_never_falls_back_to_previous_folder(self):
        app = self.empty_app()
        app.base_copy_dir.set('relative path')
        source = self.source()
        old = app._project_root()
        self.assertFalse(app._load_project_file(str(source)))
        self.assertEqual(app._project_root(), old)
        self.assertFalse(Path(app._project_default_base).exists())
        self.assertFalse((source.parent / 'Перечень_исправленный.xlsx').exists())
        self.assertIn('полный путь', self.showerror.call_args[0][1])

    def test_base_only_settings_change_is_allowed_with_loaded_archive_without_recheck(self):
        app = self.empty_app()
        fixed = self.archived()
        self.assertTrue(app._load_project_file(str(fixed)))
        before = digest(fixed)
        old_root = app._project_root()
        chosen = str(self.base / 'next launches')
        app.base_copy_dir.set(chosen)
        self.assertTrue(project_settings.apply_settings(app))
        self.assertEqual(app.cfg['base_copy_dir'], chosen)
        self.assertEqual(app._project_default_base, chosen)
        self.assertEqual(app._project_root(), old_root)
        self.assertEqual(app.cfg['target_rns_dir'], old_root)
        self.assertEqual(app.cfg['check_folder'], old_root)
        self.assertEqual(digest(fixed), before)
        self.assertFalse(app._project_dirty)
        app._begin_first_tab_check.assert_not_called()
        self.assertTrue(app._load_project_file(str(self.source('948'))))
        self.assertEqual(app._project_root(), str(Path(chosen) / 'zapusk 948'))
        self.assertEqual(digest(fixed), before)

    def test_new_folder_exists_before_first_pdf_context_is_published(self):
        app = self.empty_app()
        app.base_copy_dir.set(str(self.base / 'outputs'))
        seen = []
        def publish(context):
            self.assertTrue(Path(context['root']).is_dir())
            self.assertTrue(Path(context['fixed_excel']).is_file())
            self.assertFalse(context['project_dirty'])
            seen.append(context)
        app.pdf_panel.set_project_context.side_effect = publish
        self.assertTrue(app._load_project_file(str(self.source())))
        self.assertTrue(seen)

    def test_base_cannot_point_into_symbol_database(self):
        symbols = self.base / 'symbols'
        with self.assertRaises(ValueError):
            project_paths.validate_base(str(symbols / 'new'), str(symbols))
        self.assertEqual(project_paths.validate_base(str(self.base)), str(self.base))


class ArchivedProjectOpeningTests(FolderFixtures):
    def test_first_open_of_working_excel_uses_selected_folder_not_default_base(self):
        app = self.empty_app()
        fixed = self.archived(source_file=str(self.base / 'missing old original.xlsx'))
        before = digest(fixed)
        base = app.base_copy_dir.get()
        with mock.patch.object(project_excel, 'write_project_excel', side_effect=AssertionError('view must not write')):
            self.assertTrue(app._load_project_file(str(fixed)))
        self.assertEqual(app._project_root(), str(fixed.parent))
        self.assertEqual(app.fixed_excel_path, str(fixed))
        self.assertEqual(app._project_context()['fixed_excel_fingerprint'], before)
        self.assertFalse(app._project_dirty)
        self.assertEqual(app.base_copy_dir.get(), base)
        self.assertEqual(digest(fixed), before)
        self.assertFalse(Path(base).exists())
        app._begin_first_tab_check.assert_not_called()
        context, errors = pdf_report.prepare_project_context(app._project_context())
        self.assertEqual(errors, [])
        self.assertTrue(context['grouped_parts'])

    def test_renamed_working_excel_without_source_opens_and_saves_at_same_path(self):
        app = self.empty_app()
        fixed = self.archived(filename='my existing project.xlsx')
        before = digest(fixed)
        self.assertTrue(app._load_project_file(str(fixed)))
        self.assertEqual(app.fixed_excel_path, str(fixed))
        self.assertEqual(app.last_excel_path, '')
        self.assertEqual(digest(fixed), before)
        self.assertFalse((fixed.parent / 'Перечень_исправленный.xlsx').exists())
        app._first_tab_items()[0]['note'] = 'an actual edit'
        app._project_dirty = True
        app._schedule_project_save()
        self.assertIsNotNone(app._project_save_after)
        self.assertTrue(app._project_save_now())
        self.assertEqual(project_excel.read_project_excel(str(fixed))[0]['g'][0]['note'], 'an actual edit')
        self.assertEqual(app.fixed_excel_path, str(fixed))

    def test_folder_button_uses_legacy_corrected_excel_without_exact_filename(self):
        app = self.empty_app()
        source = self.source('947', 'legacy project')
        fixed = source.parent / '947Перечень_исправленный.xlsx'
        fixed.write_bytes(source.read_bytes())
        # These are output/lock files, not manufacturing lists.
        (source.parent / 'Отчёт_карты.xlsx').write_bytes(b'not a list')
        (source.parent / '~$incoming.xlsx').write_bytes(b'lock')
        with mock.patch.object(project_workflow.filedialog, 'askdirectory', return_value=str(source.parent)), \
                mock.patch.object(project_workflow.filedialog, 'askopenfilename') as choose:
            self.assertTrue(app.open_project_folder())
        choose.assert_not_called()
        self.assertEqual(app._project_root(), str(source.parent))
        self.assertTrue(Path(app.fixed_excel_path).is_file())
        self.showerror.assert_not_called()

    def test_reports_folder_selection_normalizes_one_shared_project_root(self):
        app = self.empty_app()
        fixed = self.archived()
        reports = fixed.parent / 'отчеты'; reports.mkdir()
        self.assertTrue(app._project_choose_root(str(reports)))
        self.assertEqual(app._project_root(), str(fixed.parent))
        self.assertEqual(app.check_folder.get(), str(fixed.parent))
        self.assertEqual(app.target_rns_dir.get(), str(fixed.parent))
        self.assertEqual(app.pdf_panel.set_project_context.call_args[0][0]['root'], str(fixed.parent))

    def test_no_excel_archive_opens_without_inventing_list_or_leaving_old_context(self):
        app = self.empty_app()
        self.assertTrue(app._load_project_file(str(self.archived('969'))))
        app.last_check_result = {'launch': '969', 'rows': ['OLD']}
        directory = self.base / 'zapusk 613'; directory.mkdir()
        (directory / 'zapusk 631 -0.8.rns').write_bytes(b'foreign production data - keep')
        app._project_save_after = 'pending-old-save'
        self.assertTrue(app._project_choose_root(str(directory)))
        self.assertEqual(app._project_root(), str(directory))
        self.assertEqual(app.grouped_parts, {})
        self.assertEqual(app._first_tab_input_launch, '613')
        self.assertIn('613', app.first_tab_launch_var.get())
        self.assertIsNone(app.last_check_result)
        self.assertEqual(app.last_excel_path, '')
        self.assertEqual(app.fixed_excel_path, '')
        self.assertEqual(app._project_source_fingerprint, '')
        self.assertEqual(app._project_context()['grouped_parts'], {})
        self.assertEqual(app._project_context()['launch'], '613')
        self.assertFalse(app._project_dirty)
        self.assertIsNone(app._project_save_after)
        self.assertEqual(list(directory.iterdir()), [directory / 'zapusk 631 -0.8.rns'])
        self.showwarning.assert_not_called()
        self.showerror.assert_not_called()

    def test_multiple_lists_cancel_preserves_current_project(self):
        app = self.empty_app()
        fixed = self.archived()
        self.assertTrue(app._load_project_file(str(fixed)))
        directory = self.base / 'ambiguous'; directory.mkdir()
        for name in ('one.xlsx', 'two.xlsx'):
            (directory / name).write_bytes(b'fixture selection only')
        old = app._project_root()
        with mock.patch.object(project_workflow.filedialog, 'askopenfilename', return_value=''):
            self.assertFalse(app._project_choose_root(str(directory)))
        self.assertEqual(app._project_root(), old)
        self.assertEqual(app.fixed_excel_path, str(fixed))

    def test_folder_open_does_not_silently_use_an_outside_excel(self):
        app = self.empty_app()
        directory = self.base / 'ambiguous'; directory.mkdir()
        for name in ('one.xlsx', 'two.xlsx'):
            (directory / name).write_bytes(b'fixture selection only')
        outside = self.source()
        old = app._project_root()
        with mock.patch.object(project_workflow.filedialog, 'askopenfilename', return_value=str(outside)):
            self.assertFalse(app._project_choose_root(str(directory)))
        self.assertEqual(app._project_root(), old)
        self.assertIn('внутри указанной папки', self.showwarning.call_args[0][1])

    def test_clean_open_and_settings_do_not_probe_offline_source_or_sym_server(self):
        app = self.empty_app()
        app.search_drive.set(r'\\Srvl\production\2 - LR')
        fixed = self.archived(source_file=r'\\OfflineServer\old\original.xlsx')
        before = digest(fixed)
        with mock.patch.object(project_paths.os.path, 'realpath', side_effect=AssertionError('offline path probe')), \
                mock.patch.object(project_excel.os.path, 'samefile', side_effect=AssertionError('source provenance probe')):
            self.assertTrue(app._load_project_file(str(fixed)))
            self.assertTrue(ui.RadanApp._persist(app))
        self.assertEqual(digest(fixed), before)
        self.assertFalse(app._project_dirty)
        app._begin_first_tab_check.assert_not_called()

    def test_saved_current_root_is_not_rebuilt_from_future_base(self):
        working = self.archived('969')
        saved = {'base_copy_dir': str(self.base / 'future'), 'project_name': 'zapusk 969',
                 'target_rns_dir': str(self.base / 'stale target' / 'zapusk 969'),
                 'last_project_excel': str(working)}
        self.assertEqual(project_paths.saved_project_root(saved), str(working.parent))
        saved['last_project_excel'] = ''
        saved['target_rns_dir'] = str(working.parent)
        self.assertEqual(project_paths.saved_project_root(saved), str(working.parent))
        saved['target_rns_dir'] = str(self.base / 'zapusk 999')
        self.assertEqual(project_paths.saved_project_root(saved), '')

    def test_saved_root_inside_symbol_database_is_not_reopened_implicitly(self):
        root = self.base / 'symbols' / 'zapusk 969'
        saved = {'project_name': 'zapusk 969', 'target_rns_dir': str(root),
                 'last_project_excel': str(root / 'Перечень_исправленный.xlsx')}
        self.assertEqual(project_paths.saved_project_root(saved, str(root.parent)), '')

    def test_loading_project_clears_old_visual_check_and_active_worker_request(self):
        app = self.empty_app()
        app.check_tree = mock.Mock(get_children=mock.Mock(return_value=('old row',)))
        app.check_summary_var = fixtures.Variable('old summary')
        app.check_info_var = fixtures.Variable('old info')
        app.btn_run_check = mock.Mock()
        app._reset_check_result = types.MethodType(ui.RadanApp._reset_check_result, app)
        app.last_check_result = {'rows': ['old results']}
        app._active_check_request = ('old root', 'old file', 1, 1)
        self.assertTrue(app._load_project_file(str(self.archived())))
        self.assertIsNone(app.last_check_result)
        self.assertIsNone(app._active_check_request)
        app.check_tree.delete.assert_called_once_with('old row')
        self.assertEqual(app.check_summary_var.get(), '')
        self.assertIn('повторно', app.check_info_var.get())
        app.btn_run_check.config.assert_called_once_with(text='ВЫПОЛНИТЬ ПРОВЕРКУ', state='normal')

    def test_same_folder_reopen_can_discard_dirty_changes_when_excel_changed_outside(self):
        app = self.empty_app()
        fixed = self.archived()
        self.assertTrue(app._load_project_file(str(fixed)))
        book = openpyxl.load_workbook(str(fixed))
        book.active['T2'] = 'external change'
        book.save(str(fixed)); book.close()
        before = digest(fixed)
        app._project_dirty = True
        app._project_save_now = mock.Mock(return_value=False)
        self.askyesno.return_value = True
        self.assertTrue(app._project_choose_root(str(fixed.parent)))
        app._project_save_now.assert_not_called()
        self.askyesno.assert_called_once()
        self.assertEqual(app._first_tab_items()[0]['note'], 'external change')
        self.assertEqual(digest(fixed), before)
        self.assertFalse(app._project_dirty)

    def test_base_only_apply_keeps_no_excel_archive_in_its_selected_folder(self):
        app = self.empty_app()
        directory = self.base / 'zapusk 613'; directory.mkdir()
        self.assertTrue(app._project_choose_root(str(directory)))
        chosen = str(self.base / 'new launch parent')
        app.base_copy_dir.set(chosen)
        self.assertTrue(project_settings.apply_settings(app))
        self.assertEqual(app._project_root(), str(directory))
        self.assertEqual(app.cfg['target_rns_dir'], str(directory))
        self.assertEqual(app.cfg['check_folder'], str(directory))
        self.assertEqual(app.cfg['base_copy_dir'], chosen)
        self.assertFalse(Path(chosen).exists())
        self.assertFalse(app._project_dirty)

    def test_switch_to_check_tab_keeps_explicit_root_with_a_different_base(self):
        app = self.empty_app()
        fixed = self.archived()
        self.assertTrue(app._load_project_file(str(fixed)))
        app._project_dir_path = types.MethodType(ui.RadanApp._project_dir_path, app)
        app.notebook = mock.Mock(select=mock.Mock(return_value='check tab'))
        app.tab_check, app.tab_pdf, app.tab_sym = 'check tab', 'pdf tab', 'sym tab'
        app.check_folder.set(str(self.base / 'wrong stale root'))
        ui.RadanApp._on_tab_changed(app)
        self.assertEqual(app.check_folder.get(), str(fixed.parent))
        self.assertEqual(app._project_dir_path(), str(fixed.parent))
        self.assertNotEqual(app._project_dir_path(), str(Path(app.base_copy_dir.get()) / app.project_name.get()))

    def test_close_flushes_actual_edit_without_original_source_file(self):
        app = self.empty_app()
        fixed = self.archived(filename='renamed working.xlsx')
        self.assertTrue(app._load_project_file(str(fixed)))
        self.assertEqual(app.last_excel_path, '')
        app._first_tab_items()[0]['note'] = 'save on close without source'
        app._project_dirty = True
        app._schedule_project_save()
        self.assertTrue(app._project_can_close())
        self.assertFalse(app._project_dirty)
        self.assertIsNone(app._project_save_after)
        self.assertEqual(project_excel.read_project_excel(str(fixed))[0]['g'][0]['note'], 'save on close without source')

    def test_close_does_not_silently_discard_failed_save_without_original_source(self):
        app = self.empty_app()
        self.assertTrue(app._load_project_file(str(self.archived())))
        self.assertEqual(app.last_excel_path, '')
        app._project_dirty = True
        app._project_save_now = mock.Mock(return_value=False)
        self.askyesno.return_value = False
        self.assertFalse(app._project_can_close())
        app._project_save_now.assert_called_once_with(silent=True)
        self.askyesno.assert_called_once()
        self.assertTrue(app._project_dirty)

    def test_current_check_folder_uses_opened_project_not_future_base(self):
        app = self.empty_app()
        fixed = self.archived()
        self.assertTrue(app._load_project_file(str(fixed)))
        app.check_folder.set(str(self.base / 'wrong'))
        ui.RadanApp.set_check_folder_current(app)
        self.assertEqual(app.check_folder.get(), str(fixed.parent))
        chosen = str(self.base / 'other project')
        app._project_choose_root = mock.Mock(return_value=True)
        with mock.patch.object(ui.filedialog, 'askdirectory', return_value=chosen):
            self.assertTrue(ui.RadanApp.browse_check_folder(app))
        app._project_choose_root.assert_called_once_with(chosen)


class PdfFolderEntryTests(unittest.TestCase):
    def test_rejected_entry_restores_committed_pdf_folder_without_private_fallback(self):
        old, selected = 'old project', 'typed other project'
        owner = types.SimpleNamespace(project_context={'root': old}, input_dir=fixtures.Variable(selected),
                                      _project_folder_changed_cb=mock.Mock(return_value=False),
                                      set_project_folder=mock.Mock(), save_settings=mock.Mock())
        self.assertFalse(pdf_panel.PdfPanel.choose_project_folder(owner, selected))
        owner._project_folder_changed_cb.assert_called_once_with(selected)
        self.assertEqual(owner.input_dir.get(), old)
        owner.set_project_folder.assert_not_called()
        owner.save_settings.assert_not_called()

    def test_accepted_entry_delegates_to_main_project_controller(self):
        selected = 'chosen project'
        owner = types.SimpleNamespace(project_context={'root': 'old project'}, input_dir=fixtures.Variable(selected),
                                      _project_folder_changed_cb=mock.Mock(return_value=True),
                                      set_project_folder=mock.Mock(), save_settings=mock.Mock())
        self.assertTrue(pdf_panel.PdfPanel.choose_project_folder(owner, selected))
        owner._project_folder_changed_cb.assert_called_once_with(selected)
        owner.set_project_folder.assert_not_called()
        owner.save_settings.assert_called_once_with()


if __name__ == '__main__':
    unittest.main(verbosity=2)
