"""Launch routing end-to-end on private Excel/SYM/RNS fixtures only."""
import copy
import os
from pathlib import Path
import threading
import types
import unittest
from unittest import mock
import xml.etree.ElementTree as ET

import openpyxl
import project_excel
import project_paths
import project_workflow
import test_first_settings_audit_regressions as fixtures


class LaunchDestinationTests(fixtures.AuditBase):
    def source(self, launch='947', folder='arbitrary input', qty=2):
        root = self.base / folder
        root.mkdir(parents=True, exist_ok=True)
        path = root / 'incoming.xlsx'
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.append(['Запуск в производство № ' + launch if launch else 'Перечень без номера'])
        sheet.append(['Дец. №', 'Сервисные файлы', 'Кол-во по запуску, шт.', 'Технологической инструкции'])
        sheet.append(['Лист нержавеющий AISI 321 1,0х1250х2500'])
        sheet.append(['LS 10.1', 'LR 10.1', qty, ''])
        book.save(str(path))
        book.close()
        return path

    def empty_app(self):
        app = self.app({}, {})
        self.output_base = self.base / 'output' / '2026'
        app.cfg['base_copy_dir'] = str(self.output_base)
        app.base_copy_dir.set(str(self.output_base))
        app._project_default_base = str(self.output_base)
        app.create_backup_var.set(False)
        app._project_dirty = False
        app._project_update_group_dropdown = mock.Mock()
        app._project_edit_dialog = None
        return app

    def load(self, path):
        app = self.empty_app()
        before = path.read_bytes()
        self.assertTrue(app._load_project_file(str(path)))
        self.assertEqual(path.read_bytes(), before)
        return app

    def test_source_location_never_selects_the_output_even_if_named_zapusk(self):
        for number, folder in enumerate(('arbitrary input', 'zapusk 999', 'network copy'), 947):
            with self.subTest(folder=folder):
                source = self.source(str(number), folder=folder)
                app = self.load(source)
                root = self.output_base / ('zapusk %d' % number)
                self.assertEqual(app._project_root(), str(root))
                self.assertEqual(app.target_rns_dir.get(), str(root))
                self.assertEqual(app.check_folder.get(), str(root))
                self.assertEqual(Path(app.fixed_excel_path), root / 'Перечень_исправленный.xlsx')
                self.assertTrue(Path(app.fixed_excel_path).is_file())
                self.assertFalse((source.parent / 'Перечень_исправленный.xlsx').exists())
                self.assertEqual(app.base_copy_dir.get(), str(self.output_base))
                app._begin_first_tab_check.assert_called_once()

    def test_new_launch_does_not_reuse_previous_destination(self):
        source = self.source('947')
        app = self.load(source)
        first_root = Path(app._project_root())
        before = (first_root / 'Перечень_исправленный.xlsx').read_bytes()
        second = self.source('948', 'second directory')
        self.assertTrue(app._load_project_file(str(second)))
        self.assertEqual(app._project_root(), str(self.output_base / 'zapusk 948'))
        self.assertEqual(app.target_rns_dir.get(), app._project_root())
        self.assertEqual((first_root / 'Перечень_исправленный.xlsx').read_bytes(), before)
        self.assertFalse((second.parent / 'Перечень_исправленный.xlsx').exists())

    def test_missing_number_does_not_invent_launch_or_create_folders(self):
        source = self.source('')
        app = self.empty_app()
        before = app._project_committed_root
        self.assertFalse(app._load_project_file(str(source)))
        self.assertEqual(app._project_committed_root, before)
        self.assertFalse(self.output_base.exists())
        app._begin_first_tab_check.assert_not_called()
        self.assertIn('номер запуска', self.showerror.call_args[0][1])

    def test_unrelated_workbook_in_destination_is_not_overwritten(self):
        source = self.source()
        app = self.empty_app()
        target = self.output_base / 'zapusk 947' / 'Перечень_исправленный.xlsx'
        target.parent.mkdir(parents=True)
        target.write_bytes(b'ANOTHER PROJECT - KEEP')
        self.assertFalse(app._load_project_file(str(source)))
        self.assertEqual(target.read_bytes(), b'ANOTHER PROJECT - KEEP')
        self.assertFalse(app.grouped_parts)
        self.assertFalse((source.parent / target.name).exists())

    def test_failed_directory_creation_never_falls_back_to_source(self):
        source = self.source()
        app = self.empty_app()
        original = source.read_bytes()
        with mock.patch.object(project_paths.os, 'makedirs', side_effect=PermissionError('synthetic read-only destination')):
            self.assertTrue(app._load_project_file(str(source)))
        self.assertTrue(app._project_dirty)
        self.assertIn('не удалось', app.project_save_info.get().lower())
        self.assertFalse(self.output_base.exists())
        self.assertFalse((source.parent / 'Перечень_исправленный.xlsx').exists())
        self.assertEqual(source.read_bytes(), original)

    def test_explicit_project_open_keeps_root_but_not_default_base(self):
        source = self.source()
        app = self.load(source)
        existing = self.base / 'archive' / 'explicit project'
        existing.mkdir(parents=True)
        fixed = existing / 'Перечень_исправленный.xlsx'
        project_excel.write_project_excel(str(fixed), app.grouped_parts, app.excel_meta,
                                         '947', str(source), app._project_source_fingerprint, backup=False)
        self.assertTrue(app._load_project_file(str(fixed), root_override=str(existing)))
        self.assertEqual(app._project_root(), str(existing))
        self.assertEqual(app.base_copy_dir.get(), str(self.output_base))
        self.assertEqual(app._project_default_base, str(self.output_base))

    def prepared_release(self):
        source = self.source()
        app = self.load(source)
        symbol = self.symbol('LR 10.1', material='AISI321-1.8kW')
        row = app._first_tab_items()[0]
        row.update(confirmed_path=str(symbol), confirmed_name=symbol.stem,
                   server_path=str(symbol), project_path=str(symbol), resolution_state='available',
                   resolution_result={'status': 'available', 'path': str(symbol)})
        # Execute the real check worker and completion, with only UI delivery
        # and thread scheduling injected. Source parsing/writers remain real.
        def checked(on_done=None, **kwargs):
            app._first_tab_check_event = threading.Event()
            app._first_tab_check_running = True
            key = row['group_key']
            rows = [{'row_id': row['row_id'], 'excel_name': row['excel_name'],
                     'preferred_path': str(symbol), 'preferred_name': symbol.stem,
                     'common_needed': False, 'group': key, 'info': app.excel_meta['group_info'][key]}]
            app._project_check_worker(app._first_tab_dataset_generation, app._first_tab_check_generation,
                                      app._first_tab_check_event, rows, {}, {}, {}, app.cfg, on_done)
        app._begin_first_tab_check.side_effect = checked
        return app, source, symbol

    def test_check_then_working_excel_then_rns_share_the_launch_folder(self):
        app, source, symbol = self.prepared_release()
        before_source, before_symbol = source.read_bytes(), symbol.read_bytes()
        events = []
        save = app._project_save_now
        def save_checked(**kwargs):
            events.append('excel')
            return save(**kwargs)
        app._project_save_now = save_checked
        write = project_workflow.rns_generator.write_rns
        def record_rns(*args, **kwargs):
            events.append('rns')
            return write(*args, **kwargs)
        with mock.patch.object(project_workflow, 'ui_call', side_effect=lambda owner, callback, *args: callback(*args)), \
                mock.patch.object(project_workflow.threading, 'Thread', side_effect=lambda target, args, daemon: types.SimpleNamespace(start=lambda: target(*args))), \
                mock.patch.object(project_workflow.rns_generator, 'write_rns', side_effect=record_rns):
            app._project_generate_all()
        self.assertEqual(events, ['excel', 'rns'])
        app._project_batch_done.assert_called_once()
        written, skipped = app._project_batch_done.call_args[0][1:3]
        self.assertEqual(skipped, [])
        self.assertEqual(len(written), 1)
        root = Path(app._project_root())
        rns = Path(written[0]['file'])
        self.assertEqual(rns.parent, root)
        self.assertEqual({p.suffix for p in root.iterdir()}, {'.xlsx', '.rns'})
        tree = ET.fromstring(rns.read_text(encoding='utf-8'))
        self.assertEqual(tree.findtext('r:JobDetails/r:NestFolder', namespaces=fixtures.NS), str(root))
        self.assertEqual(tree.findtext('r:Parts/r:Part/r:Number', namespaces=fixtures.NS), '2')
        self.assertEqual(tree.findtext('r:Parts/r:Part/r:Symbol', namespaces=fixtures.NS), str(symbol))
        saved = project_excel.read_project_excel(app.fixed_excel_path)
        self.assertEqual(saved[2], '947')
        self.assertEqual(sum(int(p['qty']) for rows in saved[0].values() for p in rows), 2)
        self.assertEqual(source.read_bytes(), before_source)
        self.assertEqual(symbol.read_bytes(), before_symbol)

    def test_working_excel_failure_blocks_release(self):
        app, _source, _symbol = self.prepared_release()
        app._project_save_now = mock.Mock(return_value=False)
        with mock.patch.object(project_workflow, 'ui_call', side_effect=lambda owner, callback, *args: callback(*args)), \
                mock.patch.object(project_workflow.threading, 'Thread') as thread:
            app._project_generate_all()
        thread.assert_not_called()
        self.assertFalse(list(Path(app._project_root()).glob('*.rns')))
        app._project_batch_done.assert_not_called()

    def test_server_destination_rejected_before_any_project_creation(self):
        app = self.empty_app()
        source = self.source()
        app.search_drive.set(str(self.output_base))
        self.assertFalse(app._load_project_file(str(source)))
        self.assertFalse(self.output_base.exists())


if __name__ == '__main__':
    unittest.main()
