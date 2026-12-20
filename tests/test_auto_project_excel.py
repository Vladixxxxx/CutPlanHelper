"""Automatic working-Excel regressions; private temporary fixtures only."""
import copy
import hashlib
import os
from pathlib import Path
import sys
from unittest import mock
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / 'tests'))
import openpyxl
import project_excel
import project_model
import quantity_validation
from project_edits import ProjectEditDraft
import test_first_settings_audit_regressions as fixtures


class AutoWorkbookTests(fixtures.AuditBase):
    def prepared(self):
        app = self.app()
        folder = self.base / 'A'
        folder.mkdir(exist_ok=True)
        book = openpyxl.Workbook()
        book.active['A1'] = 'ORIGINAL SOURCE MUST NOT CHANGE'
        book.save(app.last_excel_path)
        book.close()
        self.source_bytes = Path(app.last_excel_path).read_bytes()
        app._project_source_fingerprint = hashlib.sha256(self.source_bytes).hexdigest()
        app.create_backup_var.set(False)
        for key, rows in app.grouped_parts.items():
            for item in rows:
                item['group_key'] = key
        app._project_dirty = True
        app._project_edit_dialog = None
        self.jobs, self.cancelled = {}, []
        self.counter = 0
        def after(delay, callback):
            self.counter += 1
            identifier = 'save-%d' % self.counter
            self.jobs[identifier] = (delay, callback)
            return identifier
        def cancel(identifier):
            self.cancelled.append(identifier)
            self.jobs.pop(identifier, None)
        app.after, app.after_cancel = after, cancel
        return app

    def fire(self):
        jobs, self.jobs = self.jobs, {}
        for delay, callback in jobs.values():
            callback()

    def assert_source_unchanged(self, app):
        self.assertEqual(Path(app.last_excel_path).read_bytes(), self.source_bytes)

    def test_auto_save_creates_working_copy_in_existing_folder_and_keeps_source(self):
        app = self.prepared()
        directories = {p for p in self.base.rglob('*') if p.is_dir()}
        app._schedule_project_save()
        self.assertEqual(len(self.jobs), 1)
        self.assertFalse(Path(app.fixed_excel_path).exists())
        self.fire()
        self.assertTrue(Path(app.fixed_excel_path).is_file())
        self.assertFalse(app._project_dirty)
        loaded = project_excel.read_project_excel(app.fixed_excel_path)
        self.assertEqual(loaded[0]['g'][0]['qty'], '2')
        self.assertEqual(directories, {p for p in self.base.rglob('*') if p.is_dir()})
        self.assert_source_unchanged(app)
        self.assertFalse(Path(app.fixed_excel_path + '.bak').exists())

    def test_repeated_schedule_coalesces_to_one_write(self):
        app = self.prepared()
        writer = mock.Mock(wraps=app._project_save_now)
        app._project_save_now = writer
        app._schedule_project_save()
        first = app._project_save_after
        app._schedule_project_save()
        self.assertIn(first, self.cancelled)
        self.assertEqual(len(self.jobs), 1)
        self.fire()
        writer.assert_called_once_with(silent=True)
        self.assert_source_unchanged(app)

    def test_typing_and_staging_do_not_save_until_apply_and_editor_close(self):
        app = self.prepared()
        draft = ProjectEditDraft(app.grouped_parts, app.excel_meta, app.project_name.get())
        row = app.grouped_parts['g'][0]
        draft.set_position(row['row_id'], '7', '', 'new note')
        draft.rename('g', 'new schedule')
        self.assertFalse(self.jobs)
        self.assertFalse(Path(app.fixed_excel_path).exists())
        self.assertEqual(row['qty'], '2')
        dialog = mock.Mock()
        dialog.winfo_exists.return_value = True
        app._project_edit_dialog = dialog
        epoch = (app._first_tab_dataset_generation, app._project_data_revision)
        self.assertTrue(app._apply_project_draft(draft, epoch))
        self.assertFalse(self.jobs)
        app._project_edit_dialog = None
        app._schedule_project_save()
        self.fire()
        saved = project_excel.read_project_excel(app.fixed_excel_path)
        self.assertEqual(saved[0]['g'][0]['qty'], '7')
        self.assertEqual(saved[3]['rns_names']['g'], 'new schedule.rns')
        app._begin_first_tab_check.assert_not_called()
        self.assert_source_unchanged(app)

    def test_pending_save_does_not_save_an_open_draft(self):
        app = self.prepared()
        app._schedule_project_save()
        app._project_edit_dialog = mock.Mock(winfo_exists=mock.Mock(return_value=True))
        self.fire()
        self.assertFalse(Path(app.fixed_excel_path).exists())
        app._project_edit_dialog = None
        app._schedule_project_save()
        self.fire()
        self.assertTrue(Path(app.fixed_excel_path).exists())
        self.assert_source_unchanged(app)

    def test_check_completion_schedules_save_but_inflight_check_does_not(self):
        app = self.prepared()
        app._first_tab_check_running = True
        app._schedule_project_save()
        self.assertFalse(self.jobs)
        app._project_check_done(1, 1, [], '', None)
        self.assertEqual(len(self.jobs), 1)
        self.fire()
        self.assertTrue(Path(app.fixed_excel_path).exists())
        self.assert_source_unchanged(app)

    def test_missing_project_folder_is_created_without_source_folder_fallback(self):
        app = self.prepared()
        missing = self.base / 'zapusk 42'
        app._project_committed_root = str(missing)
        app.fixed_excel_path = project_excel.fixed_path(str(missing))
        app.target_rns_dir.set(str(self.base / 'A'))
        self.assertFalse(missing.exists())
        app._schedule_project_save()
        self.fire()
        self.assertTrue(missing.is_dir())
        self.assertEqual(Path(app.fixed_excel_path).parent, missing)
        self.assertEqual(app._project_context()['root'], str(missing))
        self.assertFalse((self.base / 'A' / 'Перечень_исправленный.xlsx').exists())
        self.assert_source_unchanged(app)

    def test_external_workbook_change_is_not_overwritten_by_auto_save(self):
        app = self.prepared()
        app._schedule_project_save(); self.fire()
        book = openpyxl.load_workbook(app.fixed_excel_path)
        book.active['M2'] = 99
        book.save(app.fixed_excel_path); book.close()
        external = Path(app.fixed_excel_path).read_bytes()
        app.grouped_parts['g'][0]['note'] = 'pending app change'
        app._project_dirty = True
        app._schedule_project_save(); self.fire()
        self.assertEqual(Path(app.fixed_excel_path).read_bytes(), external)
        self.assertTrue(app._project_dirty)
        self.assertIn('вне программы', app.project_save_info.get())
        self.assert_source_unchanged(app)

    def test_unknown_existing_workbook_is_not_overwritten(self):
        app = self.prepared()
        book = openpyxl.Workbook()
        book.active['A1'] = 'UNRELATED WORKBOOK'
        book.save(app.fixed_excel_path); book.close()
        external = Path(app.fixed_excel_path).read_bytes()
        app._schedule_project_save(); self.fire()
        self.assertEqual(Path(app.fixed_excel_path).read_bytes(), external)
        self.assertTrue(app._project_dirty)
        self.assert_source_unchanged(app)

    def test_close_flushes_pending_save_without_creating_directories(self):
        app = self.prepared()
        app._schedule_project_save()
        self.assertTrue(app._project_can_close())
        self.assertFalse(self.jobs)
        self.assertTrue(Path(app.fixed_excel_path).exists())
        self.assert_source_unchanged(app)

    def test_load_creates_and_reuses_auto_copy_in_launch_folder(self):
        app = self.prepared()
        groups, meta = fixtures.model()
        meta['normalized'] = False
        source = app.last_excel_path
        with mock.patch.object(fixtures.project_workflow.excel_parser, 'parse_excel', return_value=(groups, 1, '42', meta)):
            self.assertTrue(app._load_project_file(source))
        self.assertTrue(Path(app.fixed_excel_path).is_file())
        self.fire()
        self.assertTrue(Path(app.fixed_excel_path).is_file())
        self.assertTrue((self.base / 'zapusk 42').is_dir())
        self.assertEqual(Path(app.fixed_excel_path).parent, self.base / 'zapusk 42')
        self.assertEqual(app.target_rns_dir.get(), str(self.base / 'zapusk 42'))
        saved_path = app.fixed_excel_path
        item = app._first_tab_items()[0]
        edited = ProjectEditDraft(app.grouped_parts, app.excel_meta, app.project_name.get())
        edited.set_position(item['row_id'], '8', '')
        epoch = (app._first_tab_dataset_generation, app._project_data_revision)
        self.assertTrue(app._apply_project_draft(edited, epoch))
        self.fire()
        groups, meta = fixtures.model(); meta['normalized'] = False
        with mock.patch.object(fixtures.project_workflow.excel_parser, 'parse_excel', return_value=(groups, 1, '42', meta)):
            self.assertTrue(app._load_project_file(source))
        self.assertEqual(app._first_tab_items()[0]['qty'], '8')
        self.assertEqual(app.fixed_excel_path, saved_path)
        self.assert_source_unchanged(app)


if __name__ == '__main__':
    unittest.main(verbosity=2)
