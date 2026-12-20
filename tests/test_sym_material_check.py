"""Optional technological-material equality check; use only generated fixtures."""
import copy
import json
import os
from pathlib import Path
import sys
import tempfile
import threading
import types
import unittest
from unittest import mock
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import config_store
import project_workflow


TEMPLATE = '''<?xml version="1.0" encoding="UTF-8"?>
<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails><Units>mm</Units>
<JobName>old</JobName><NestFolder>old-folder</NestFolder><Strategy>KEEP-STRATEGY</Strategy>
<UseProjectSheets>n</UseProjectSheets><SheetSource source="single"><Sheet>
<Material>FE37-1.3kW</Material><Thickness>1.5</Thickness><ThickUnits>mm</ThickUnits>
<SheetX>2500</SheetX><SheetY>1250</SheetY><SheetUnits>mm</SheetUnits><StockID/>
</Sheet></SheetSource></JobDetails><Parts count="0"/></RadanSchedule>'''
NS = {'r': 'http://www.radan.com/ns/rns'}


def variable(value):
    result = types.SimpleNamespace(value=value)
    result.get = lambda: result.value
    result.set = lambda value: setattr(result, 'value', value)
    return result


class MaterialCheckConfigTests(unittest.TestCase):
    def test_default_is_disabled_for_new_and_existing_settings(self):
        self.assertIs(config_store.DEFAULT_CONFIG['check_sym_materials'], False)
        with tempfile.TemporaryDirectory(prefix='material-config-') as folder:
            path = Path(folder) / 'config.json'
            with mock.patch.object(config_store, 'CONFIG_FILE', str(path)):
                self.assertIs(config_store.load_config()['check_sym_materials'], False)
                path.write_text(json.dumps({'workflow_version': 2, 'project_name': 'existing'}), encoding='utf-8')
                self.assertIs(config_store.load_config()['check_sym_materials'], False)

    def test_explicit_enabled_setting_survives_save_and_reload(self):
        with tempfile.TemporaryDirectory(prefix='material-config-') as folder:
            path = Path(folder) / 'config.json'
            with mock.patch.object(config_store, 'CONFIG_FILE', str(path)), \
                    mock.patch.object(config_store, 'DATA_DIR', folder), \
                    mock.patch.object(config_store, 'TEMPLATES_DIR', str(Path(folder) / 'Templates')):
                cfg = config_store.load_config()
                cfg['check_sym_materials'] = True
                self.assertTrue(config_store.save_config(cfg))
                self.assertIs(config_store.load_config()['check_sym_materials'], True)
                cfg['check_sym_materials'] = False
                self.assertTrue(config_store.save_config(cfg))
                self.assertIs(config_store.load_config()['check_sym_materials'], False)

    def test_worker_snapshot_uses_ui_selection_without_mutating_saved_config(self):
        for stored, selected in ((False, True), (True, False)):
            with self.subTest(stored=stored, selected=selected):
                app = types.SimpleNamespace(cfg={'check_sym_materials': stored, 'nested': {'value': 1}},
                                            check_sym_materials_var=variable(selected))
                cfg = project_workflow.ProjectWorkflow._project_rules_cfg(app)
                self.assertIs(cfg['check_sym_materials'], selected)
                self.assertIs(app.cfg['check_sym_materials'], stored)
                cfg['nested']['value'] = 2
                self.assertEqual(app.cfg['nested']['value'], 1)

    def test_headless_snapshot_defaults_to_disabled(self):
        app = types.SimpleNamespace(cfg={})
        self.assertIs(project_workflow.ProjectWorkflow._project_rules_cfg(app)['check_sym_materials'], False)

    def test_both_controls_are_disabled_during_check_and_release(self):
        app = types.SimpleNamespace(
            _first_tab_check_running=False, _project_batch_running=False, grouped_parts={},
            project_edit_var=variable(False), _project_rns_cells={},
            check_sym_materials_btn=mock.Mock(), settings_check_sym_materials_btn=mock.Mock())
        for checking, releasing, state in ((False, False, 'normal'), (True, False, 'disabled'),
                                           (False, True, 'disabled'), (False, False, 'normal')):
            app._first_tab_check_running, app._project_batch_running = checking, releasing
            project_workflow.ProjectWorkflow._project_actions(app)
            for control in (app.check_sym_materials_btn, app.settings_check_sym_materials_btn):
                self.assertEqual(control.configure.call_args, mock.call(state=state))


class MaterialCheckReleaseTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory(prefix='material-release-')
        self.addCleanup(work.cleanup)
        self.base = Path(work.name)
        self.project = self.base  # The isolated output already exists.
        self.info = {'family': 'fe37', 'thick': '1.5', 'material_text': 'Лист х/к 1.5х1250х2500',
                     'sheet_size_found': True, 'sheet_x': 2500, 'sheet_y': 1250,
                     'sheet_size_text': '2500x1250', 'film': False, 'tti': False}
        self.items = [self.make_symbol('first', 'FE37-1.8kW'), self.make_symbol('second', 'FE37-1.3kW')]

    def make_symbol(self, name, material, thickness='1.5'):
        path = self.base / (name + '.sym')
        values = [(119, material), (120, thickness), (121, 'mm'), (122, '7'),
                  (162, '1000'), (165, '100'), (166, '20'), (169, 'mm')]
        path.write_text('<RadanAttributes>' + ''.join('<Attr num="%s" value="%s"/>' % pair for pair in values)
                        + '</RadanAttributes>', encoding='utf-8')
        return {'excel_name': 'LR ' + name, 'part_name': 'LR ' + name, 'row_id': name,
                'qty': '2', 'qty_valid': True, 'resolution_state': 'available',
                'resolution_result': {'status': 'available', 'path': str(path)}}

    def release(self, cfg=None, items=None, mode='production', backup=False, template=None):
        app = types.SimpleNamespace(_first_tab_dataset_generation=1, _catalog_closed=False,
                                    first_tab_summary_var=variable(''), _project_batch_done=mock.Mock(),
                                    last_excel_path='')
        # Any attempt to read the live Tk value from this worker is a regression.
        app.check_sym_materials_var = types.SimpleNamespace(get=mock.Mock(side_effect=AssertionError('Tk read in worker')))
        snapshot = ({'group': copy.deepcopy(self.items if items is None else items)},
                    {'group': copy.deepcopy(self.info)}, {'group': 'mixed.rns'})
        signature = (1, str(self.project), (('group', 'mixed.rns'),), mode, 'server')
        with mock.patch.object(project_workflow, 'ui_call', side_effect=lambda owner, callback, *args: callback(*args)):
            project_workflow.ProjectWorkflow._project_batch_worker(
                app, signature, snapshot, {} if cfg is None else copy.deepcopy(cfg),
                TEMPLATE if template is None else template, 'utf-8', backup, threading.Event())
        app._project_batch_done.assert_called_once()
        app.check_sym_materials_var.get.assert_not_called()
        return app._project_batch_done.call_args[0][1:3]

    def check_written(self, written, skipped, materials=None):
        self.assertEqual(len(written), 1, skipped)
        self.assertEqual(skipped, [])
        target = Path(written[0]['file'])
        self.assertTrue(target.is_file())
        root = ET.fromstring(target.read_text(encoding='utf-8'))
        parts = root.findall('r:Parts/r:Part', NS)
        actual = [part.find('r:Material', NS).text for part in parts]
        self.assertEqual(actual, materials or ['FE37-1.8kW', 'FE37-1.3kW'])
        self.assertEqual(root.find('r:JobDetails/r:SheetSource/r:Sheet/r:Material', NS).text, actual[0])
        self.assertEqual(root.find('r:JobDetails/r:Strategy', NS).text, 'KEEP-STRATEGY')
        self.assertEqual(sum(int(part.find('r:Number', NS).text) for part in parts), 2 * len(parts))
        return target

    def test_missing_option_allows_mixed_materials_and_keeps_each_part_material(self):
        self.check_written(*self.release())

    def test_explicit_disabled_option_allows_mixed_materials(self):
        self.check_written(*self.release({'check_sym_materials': False}))

    def test_enabled_option_blocks_mixed_materials_before_writing(self):
        written, skipped = self.release({'check_sym_materials': True})
        self.assertEqual(written, [])
        self.assertEqual(len(skipped), 1)
        self.assertIn('Различаются технологические материалы SYM', skipped[0]['reason'])
        self.assertFalse((self.project / 'mixed.rns').exists())

    def test_enabled_option_does_not_overwrite_existing_rns_or_backup(self):
        target = self.project / 'mixed.rns'
        target.write_text(TEMPLATE, encoding='utf-8')
        original = target.read_bytes()
        backup = self.project / 'mixed.rns.bak'
        backup.write_bytes(b'keep existing backup')
        written, skipped = self.release({'check_sym_materials': True}, backup=True)
        self.assertEqual(written, [])
        self.assertTrue(skipped)
        self.assertEqual(target.read_bytes(), original)
        self.assertEqual(backup.read_bytes(), b'keep existing backup')

    def test_enabled_option_still_allows_uniform_materials(self):
        items = [self.items[0], self.make_symbol('same', 'FE37-1.8kW')]
        self.check_written(*self.release({'check_sym_materials': True}, items=items),
                           materials=['FE37-1.8kW', 'FE37-1.8kW'])

    def test_sheet_material_follows_first_position_not_set_iteration(self):
        self.check_written(*self.release(items=list(reversed(self.items))),
                           materials=['FE37-1.3kW', 'FE37-1.8kW'])

    def test_draft_uses_first_released_position_not_skipped_position(self):
        items = copy.deepcopy(self.items)
        items[0]['resolution_state'] = 'unavailable'
        self.check_written(*self.release(items=items, mode='draft'), materials=['FE37-1.3kW'])
        self.assertFalse((self.project / 'mixed_DRAFT.rns.пропуски.txt').is_file())

    def test_quantity_validation_is_not_disabled(self):
        items = copy.deepcopy(self.items)
        items[0]['qty'] = '0'
        written, skipped = self.release({'check_sym_materials': False}, items=items)
        self.assertEqual(written, [])
        self.assertTrue(skipped)
        self.assertFalse((self.project / 'mixed.rns').exists())

    def test_missing_symbol_validation_is_not_disabled(self):
        items = copy.deepcopy(self.items)
        items[0]['resolution_result']['path'] = str(self.base / 'does-not-exist.sym')
        written, skipped = self.release({'check_sym_materials': False}, items=items)
        self.assertEqual(written, [])
        self.assertIn('недоступен', skipped[0]['reason'])
        self.assertFalse((self.project / 'mixed.rns').exists())

    def test_sym_thickness_mismatch_is_ignored_and_excel_thickness_is_written(self):
        items = [self.make_symbol('wrong-thickness', 'FE37-1.8kW', '0.6'), self.items[1]]
        written, skipped = self.release({'check_sym_materials': False}, items=items)
        target = self.check_written(written, skipped)
        root = ET.fromstring(target.read_text(encoding='utf-8'))
        parts = root.findall('r:Parts/r:Part', NS)
        self.assertEqual([node.findtext('r:Thickness', namespaces=NS) for node in parts], ['1.5', '1.5'])
        self.assertEqual(root.findtext('r:JobDetails/r:SheetSource/r:Sheet/r:Thickness', namespaces=NS), '1.5')
        self.assertEqual(root.findtext('r:JobDetails/r:NestFolder', namespaces=NS), str(self.project))

    def test_sheet_size_validation_is_not_disabled(self):
        self.info['sheet_size_found'] = False
        written, skipped = self.release({'check_sym_materials': False})
        self.assertEqual(written, [])
        self.assertIn('размер листа', skipped[0]['reason'])
        self.assertFalse((self.project / 'mixed.rns').exists())

    def test_schema_validation_is_not_disabled(self):
        written, skipped = self.release({'check_sym_materials': False}, template='<not-a-schedule/>')
        self.assertEqual(written, [])
        self.assertIn('RNS:', skipped[0]['reason'])
        self.assertFalse((self.project / 'mixed.rns').exists())


if __name__ == '__main__':
    unittest.main()
