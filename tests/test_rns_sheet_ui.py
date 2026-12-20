"""Headless UI integration for Excel group sizes, filenames and RNS writes."""
import ast
import copy
import os
from pathlib import Path
import sys
import types
import unittest
from unittest import mock
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import naming
import rns_generator

TEMPLATE = '''<?xml version="1.0" encoding="UTF-8"?>
<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails>
<Units>mm</Units><UseProjectSheets>n</UseProjectSheets>
<SheetSource source="single"><Sheet><Material>FE37-1.3kW</Material>
<Thickness>1.0</Thickness><ThickUnits>mm</ThickUnits><SheetX>2500</SheetX>
<SheetY>1250</SheetY><SheetUnits>mm</SheetUnits><StockID/></Sheet></SheetSource>
</JobDetails><Parts count="0"/></RadanSchedule>'''
NS = {'r': 'http://www.radan.com/ns/rns'}


def ui_method(name, namespace):
    source = ROOT / 'ui.py'
    tree = ast.parse(source.read_text(encoding='utf-8'), filename=str(source))
    owner = next(node for node in tree.body
                 if isinstance(node, ast.ClassDef) and node.name == 'RadanApp')
    node = copy.deepcopy(next(node for node in owner.body
                              if isinstance(node, ast.FunctionDef) and node.name == name))
    scope = dict(namespace)
    exec(compile(ast.Module(body=[node], type_ignores=[]), str(source), 'exec'), scope)
    return scope[name]


def var(value=''):
    result = types.SimpleNamespace(value=value)
    result.get = lambda: result.value
    result.set = lambda value: setattr(result, 'value', value)
    return result


def info(x=3000, y=1500):
    return {'family': 'fe37', 'thick': '1.0', 'folder_code': '1.0',
            'rns_code': '1.0', 'sheet_x': x, 'sheet_y': y,
            'sheet_size_found': True, 'sheet_size_status': 'found',
            'sheet_size_text': '%gx%g' % (x, y)}


class SheetUiMetadataTests(unittest.TestCase):
    def setUp(self):
        self.namespace = {'os': os, 'naming': naming}
        self.app = types.SimpleNamespace(excel_meta={}, subfolder_name=var('1.0'))
        for name in ('_group_info', '_rns_name_for_group', '_sheet_size_caption'):
            setattr(self.app, name, types.MethodType(ui_method(name, self.namespace), self.app))

    def test_structured_excel_metadata_wins_over_clipped_group_caption(self):
        group = 'Caption without any usable sheet size | БЕЗ ТТИ'
        expected = info()
        self.app.excel_meta = {'group_info': {group: expected}}
        actual = self.app._group_info(group)
        self.assertEqual(actual, expected)
        actual['sheet_x'] = 1
        self.assertEqual(expected['sheet_x'], 3000)

    def test_legacy_group_text_still_extracts_explicit_sheet(self):
        actual = self.app._group_info('Лист 1,0х1500х3000мм ст3 | БЕЗ ТТИ')
        self.assertTrue(actual['sheet_size_found'])
        self.assertEqual((actual['sheet_x'], actual['sheet_y']), (3000, 1500))

    def test_filename_has_thickness_and_both_dimensions(self):
        self.assertEqual(self.app._rns_name_for_group('zapusk 613', info()),
                         'zapusk 613 -1.0 -3000x1500.rns')
        self.assertNotEqual(self.app._rns_name_for_group('zapusk 613', info()),
                            self.app._rns_name_for_group('zapusk 613', info(2500, 1250)))

    def test_stainless_and_nofoil_codes_are_preserved_in_filename(self):
        current = info()
        current['rns_code'] = '0.8n-nofoil'
        self.assertEqual(self.app._rns_name_for_group('zapusk 1', current),
                         'zapusk 1 -0.8n-nofoil -3000x1500.rns')

    def test_missing_size_is_not_presented_as_explicit_2500(self):
        current = info(2500, 1250)
        current.update(sheet_size_found=False, sheet_size_status='missing', sheet_size_text='')
        self.assertEqual(self.app._rns_name_for_group('zapusk 1', current), 'zapusk 1 -1.0.rns')
        self.assertNotIn('2500', self.app._sheet_size_caption(current))

    def test_caption_distinguishes_known_missing_and_ambiguous(self):
        self.assertIn('3000 × 1500', self.app._sheet_size_caption(info()))
        current = info()
        current.update(sheet_size_found=False, sheet_size_status='ambiguous')
        self.assertIn('несколько', self.app._sheet_size_caption(current))
        current['sheet_size_status'] = 'missing'
        self.assertIn('не найден', self.app._sheet_size_caption(current))

    def test_group_choice_uses_same_dimensions_for_caption_and_filename(self):
        group = 'material | БЕЗ ТТИ'
        self.app.current_group = var(group)
        self.app.group_full_var = var()
        self.app.sheet_size_info_var = var()
        self.app.grouped_parts = {group: []}
        self.app._group_info = mock.Mock(return_value=info())
        self.app.project_name = var('zapusk 613')
        self.app.base_copy_dir = var('base')
        self.app.target_rns_dir = var()
        self.app.target_rns_name = var()
        self.app._update_rns_preview = mock.Mock()
        self.app.refresh_tree = mock.Mock()
        ui_method('on_group_select', self.namespace)(self.app)
        self.assertEqual(self.app.subfolder_name.get(), '1.0')
        self.assertIn('3000x1500', self.app.target_rns_name.get())
        self.assertIn('3000 × 1500', self.app.sheet_size_info_var.get())
        self.assertEqual(self.app.target_rns_dir.get(), os.path.join('base', 'zapusk 613'))

    def test_no_new_update_selected_rns_button_was_added(self):
        labels = []
        save_controls = 0
        for filename in ('ui.py', 'first_tab_workflow.py'):
            tree = ast.parse((ROOT / filename).read_text(encoding='utf-8-sig'))
            for node in ast.walk(tree):
                if isinstance(node, ast.Call):
                    for keyword in node.keywords:
                        if keyword.arg == 'text' and isinstance(keyword.value, ast.Constant):
                            labels.append(str(keyword.value.value).lower())
                        if keyword.arg == 'command' and isinstance(keyword.value, ast.Attribute):
                            save_controls += keyword.value.attr == 'generate_rns'
        self.assertFalse(any('обновить выбранный rns' in text for text in labels))
        self.assertEqual(save_controls, 1)


class SheetRnsGenerationTests(unittest.TestCase):
    def setUp(self):
        import rns_release
        self.current = info()
        item = {'part_name': '10', 'excel_name': '10', 'qty': '5', 'qty_valid': True,
                'resolution_state': 'available',
                'resolution_result': {'status': 'available', 'path': 'synthetic-source/10.sym'}}
        self.app = types.SimpleNamespace(
            current_group=var('group'), grouped_parts={'group': [item]},
            target_rns_dir=var('output'), target_rns_name=var('job -1.0 -3000x1500.rns'),
            rns_mode_var=var('production'), path_mode_var=var('server'),
            search_drive=var('synthetic-source'),
            get_full_dest_path=mock.Mock(return_value='synthetic-project'),
            _group_info=mock.Mock(side_effect=lambda group: self.current),
            _first_tab_qty_errors=mock.Mock(return_value=[]), open_link_dialog=mock.Mock(),
            global_file_index={}, local_sym_index={}, cfg={}, last_excel_path='synthetic.xlsx',
            file_content=TEMPLATE, template_enc='utf-8', create_backup_var=var(True),
            btn_generate=mock.Mock())
        self.app._sheet_size_caption = types.MethodType(ui_method('_sheet_size_caption', {}), self.app)
        self.messages = mock.Mock()
        self.messages.askyesno.return_value = True
        self.files = types.SimpleNamespace(
            path=types.SimpleNamespace(join=os.path.join, normpath=os.path.normpath,
                                      exists=mock.Mock(return_value=False),
                                      isfile=mock.Mock(return_value=True)),
            makedirs=mock.Mock())
        self.copier = types.SimpleNamespace(copy2=mock.Mock())
        self.generator = types.SimpleNamespace(
            build_parts_xml=mock.Mock(wraps=rns_generator.build_parts_xml),
            replace_parts=mock.Mock(wraps=rns_generator.replace_parts),
            update_sheet_dimensions=mock.Mock(wraps=rns_generator.update_sheet_dimensions),
            update_project_metadata=mock.Mock(wraps=rns_generator.update_project_metadata),
            read_rns=mock.Mock(return_value=(TEMPLATE, 'utf-8')),
            write_rns=mock.Mock())
        attrs = {'material': 'FE37', 'thickness': '1.0', 'long_side': 200, 'short_side': 30,
                 'orient': '7', 'priority': '5', 'strategy': ''}
        self.symbols = types.SimpleNamespace(parse_sym_attributes=mock.Mock(return_value=attrs))
        rules = types.SimpleNamespace(apply=mock.Mock(side_effect=lambda path, cfg, data: data))
        def prepare(*args):
            return rns_release.prepare_release(*args, probe=self.files.path.isfile)
        def validate_sources(plan):
            return rns_release.validate_release_sources(plan, probe=self.files.path.isfile)
        release = types.SimpleNamespace(prepare_release=prepare,
                                        release_filename=rns_release.release_filename,
                                        draft_report=rns_release.draft_report,
                                        require_output_folder=mock.Mock(side_effect=lambda folder: folder),
                                        validate_release_sources=mock.Mock(side_effect=validate_sources))
        namespace = {'os': self.files, 'ntpath': __import__('ntpath'), 'shutil': self.copier,
                     'rns_generator': self.generator, 'rns_release': release,
                     'sym_parser': self.symbols, 'rns_logic': rules,
                     'messagebox': self.messages}
        self.app._save_checked_rns = types.MethodType(ui_method('_save_checked_rns', namespace), self.app)
        self.app._begin_first_tab_check = mock.Mock(
            side_effect=lambda on_done=None, silent=True: on_done())
        self.generate = ui_method('generate_rns', namespace)

    def test_new_rns_receives_excel_dimensions_and_preserves_parts(self):
        self.generate(self.app)
        self.generator.write_rns.assert_called_once()
        destination, content, encoding = self.generator.write_rns.call_args[0]
        self.assertEqual(destination, os.path.join('output', 'job -1.0 -3000x1500.rns'))
        self.assertEqual(encoding, 'utf-8')
        root = ET.fromstring(content)
        sheet = root.find('r:JobDetails/r:SheetSource/r:Sheet', NS)
        self.assertEqual(sheet.findtext('r:SheetX', namespaces=NS), '3000')
        self.assertEqual(sheet.findtext('r:SheetY', namespaces=NS), '1500')
        self.assertEqual(sheet.findtext('r:Material', namespaces=NS), 'FE37')
        self.assertEqual(root.findtext('r:Parts/r:Part/r:Material', namespaces=NS), 'FE37')
        self.assertEqual(float(sheet.findtext('r:Thickness', namespaces=NS)), 1.0)
        self.assertEqual(root.findtext('r:Parts/r:Part/r:Number', namespaces=NS), '5')
        self.copier.copy2.assert_not_called()

    def test_unknown_size_blocks_before_symbol_or_rns_writes(self):
        self.current.update(sheet_size_found=False, sheet_size_status='missing', sheet_size_text='')
        self.generate(self.app)
        self.generator.build_parts_xml.assert_not_called()
        self.generator.read_rns.assert_not_called()
        self.generator.write_rns.assert_not_called()
        self.symbols.parse_sym_attributes.assert_not_called()
        self.files.makedirs.assert_not_called()
        self.messages.showwarning.assert_called_once()

    def test_bad_template_size_schema_does_not_backup_or_write(self):
        self.generator.update_sheet_dimensions.side_effect = ValueError('unsupported source')
        path = os.path.join('output', self.app.target_rns_name.get())
        self.files.path.exists.side_effect = lambda value: value == path
        self.generate(self.app)
        self.generator.read_rns.assert_called_once_with(path)
        self.copier.copy2.assert_not_called()
        self.generator.write_rns.assert_not_called()
        self.files.makedirs.assert_not_called()
        self.messages.showerror.assert_called_once()

    def test_existing_target_is_written_after_size_validation_without_backup(self):
        path = os.path.join('output', self.app.target_rns_name.get())
        self.files.path.exists.side_effect = lambda value: value == path
        events = []
        original = rns_generator.update_sheet_dimensions
        def update(content, x, y):
            events.append('size')
            return original(content, x, y)
        self.generator.update_sheet_dimensions.side_effect = update
        self.copier.copy2.side_effect = lambda *args: events.append('backup')
        self.generator.write_rns.side_effect = lambda *args: events.append('write')
        self.generate(self.app)
        self.assertEqual(events, ['size', 'write'])
        self.copier.copy2.assert_not_called()
        self.files.makedirs.assert_not_called()
        self.generator.update_project_metadata.assert_called_once()


    def tearDown(self):
        self.copier.copy2.assert_not_called()
        self.files.makedirs.assert_not_called()

    def test_unavailable_production_file_is_not_emitted_as_defaults(self):
        item = self.app.grouped_parts['group'][0]
        item['resolution_state'] = 'unavailable'
        self.generate(self.app)
        self.generator.write_rns.assert_not_called()
        self.symbols.parse_sym_attributes.assert_not_called()
        self.messages.showerror.assert_called_once()

    def test_standard_sheet_is_explicitly_written_without_unneeded_button(self):
        self.current = info(2500, 1250)
        self.generate(self.app)
        content = self.generator.write_rns.call_args[0][1]
        root = ET.fromstring(content)
        self.assertEqual(root.findtext('r:JobDetails/r:SheetSource/r:Sheet/r:SheetX', namespaces=NS), '2500')
        self.assertEqual(root.findtext('r:JobDetails/r:SheetSource/r:Sheet/r:SheetY', namespaces=NS), '1250')




if __name__ == '__main__':
    unittest.main()
