"""Regression contracts for shared vocabulary, schema and checked build recipe."""
import copy
from pathlib import Path
import sys
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / 'tools'))
import build_recipe
import check_build
import material_rules
import naming
import project_model
import project_schema
from project_edits import ProjectEditDraft


class SharedMaterialTests(unittest.TestCase):
    def test_vocabulary_and_legacy_adapters_agree(self):
        for text in (
                'Лист AISI 321 1,0х1250х2500',
                'Лист AISI 316L 0,8х1250х2500',
                'Лист AISI 304L 2,0х1250х2500',
                'Лист 08Х18Н10 1,0х1250х2500',
                'Лист 08Х18Н10Т 1,0х1250х2500',
                'Лист оцинкованный ГОСТ 321 1,0х1250х2500',
                'Лист алюминиевый АМг3М 1,0х1250х2500',
                'Stainless steel sheet AISI 321 mirror without film',
                'Лист титан 1,0х1250х2500', '', None):
            with self.subTest(text=text):
                metadata = material_rules.material_metadata(text)
                expected = 'fe37' if metadata['family'] == 'other' else metadata['family']
                self.assertEqual(naming.detect_family(text), expected)
                self.assertEqual(naming.parse_material_line(text),
                                 (metadata['label'], metadata['film_possible']))
                self.assertEqual(project_model.material_metadata(text), metadata)

    def test_thickness_geometry_and_tti_remain_separate(self):
        parsed = naming.parse_material_row('Лист AISI 321 1,0х1500х3000', tti=True)
        self.assertEqual((parsed['family'], parsed['thick']), ('n321', '1.0'))
        self.assertEqual((parsed['sheet_x'], parsed['sheet_y']), (3000, 1500))
        self.assertEqual(parsed['folder_code'], '1.0n321')
        self.assertEqual(parsed['rns_code'], '1.0n321-nofoil')
        self.assertTrue(parsed['sheet_size_found'])

    def test_unknown_material_keeps_explicit_legacy_fallback_without_key_error(self):
        parsed = naming.parse_material_row('Лист титан 1,0х1250х2500')
        self.assertEqual(material_rules.material_metadata('Лист титан')['family'], 'other')
        self.assertEqual(parsed['family'], 'fe37')
        self.assertEqual(parsed['folder_code'], '1.0')

    def test_enrichment_updates_stale_derived_hints_without_mutating_input(self):
        original = {'family': 'fe37', 'thick': '1.0', 'folder_code': '1.0',
                    'rns_code': '1.0', 'sheet_size_found': True, 'sheet_x': 2500, 'sheet_y': 1250}
        before = copy.deepcopy(original)
        info = project_model.enrich_info('Лист AISI 321 1,0х1250х2500', original, tti=True, film=False)
        self.assertEqual((info['family'], info['folder_code'], info['rns_code']),
                         ('n321', '1.0n321', '1.0n321-nofoil'))
        self.assertFalse(info['film'])
        self.assertEqual(original, before)

    def test_composed_labels_and_negative_film_are_retained(self):
        label, film = naming.parse_material_line('Stainless steel sheet AISI 321 mirror without film')
        self.assertEqual(label, '321 нерж., зерк, Китай')
        self.assertFalse(film)
        self.assertEqual(naming.parse_material_line('Лист AISI 304L 1,0х1250х2500')[0], '')


class SharedSchemaTests(unittest.TestCase):
    def test_schema_keeps_existing_version_and_column_order(self):
        self.assertEqual(project_schema.SCHEMA, 'CutPlanHelper.project-list.v1')
        self.assertEqual(len(project_schema.HEADERS), 23)
        self.assertEqual(project_schema.COL['Количество, шт.'] + 1, 13)
        import project_excel
        self.assertIs(project_excel.COL, project_schema.COL)
        self.assertIs(project_excel.HEADERS, project_schema.HEADERS)

    def test_manual_normalized_coordinate_uses_schema_not_original_coordinate(self):
        source = {'row': 7, 'qty_col': 3, 'qty_raw': '2', 'qty_value': '2',
                  'qty_valid': True, 'qty_error': ''}
        groups = {'g': [{'row_id': 'one', 'group_key': 'g', 'qty': '2', 'qty_valid': True,
                         'qty_sources': [source]}]}
        meta = {'group_info': {'g': {}}}
        draft = ProjectEditDraft(groups, meta, 'zapusk 42')
        with mock.patch.dict(project_schema.COL, {'Количество, шт.': 17}):
            draft.set_position('one', '4', '')
        edited = draft.position('one')
        self.assertEqual(edited['qty_sources'][0]['qty_col'], 18)
        self.assertTrue(edited['qty_sources'][0]['normalized'])
        self.assertEqual(edited['original_qty_sources'], [source])
        self.assertEqual(groups['g'][0]['qty'], '2')
        self.assertEqual(groups['g'][0]['qty_sources'][0]['qty_col'], 3)


class SharedBuildRecipeTests(unittest.TestCase):
    def test_only_name_console_and_debug_differ_between_modes(self):
        runtime = {'ucrtbase.dll': ROOT / 'vendor' / 'verified' / 'ucrtbase.dll'}
        def analysis(*args, **kwargs):
            return types.SimpleNamespace(
                pure='pure', zipped_data='zipped', scripts=['main'], zipfiles=[], datas=kwargs['datas'],
                binaries=[('ucrtbase.dll', 'UNVERIFIED OS DLL', 'BINARY'),
                          ('module.pyd', 'native module', 'EXTENSION')])
        constructors = {'Analysis': mock.Mock(side_effect=analysis),
                        'PYZ': mock.Mock(return_value='PYZ'), 'EXE': mock.Mock(return_value='EXE')}
        with mock.patch.object(check_build, 'official_ucrt', return_value=runtime):
            release, _pyz, _exe = build_recipe.create_build(ROOT, constructors, diagnostic=False)
            diagnostic, _pyz, _exe = build_recipe.create_build(ROOT, constructors, diagnostic=True)
        self.assertEqual(constructors['Analysis'].call_args_list[0],
                         constructors['Analysis'].call_args_list[1])
        self.assertEqual(release.binaries, diagnostic.binaries)
        self.assertNotIn(('ucrtbase.dll', 'UNVERIFIED OS DLL', 'BINARY'), release.binaries)
        self.assertIn(('ucrtbase.dll', str(runtime['ucrtbase.dll']), 'BINARY'), release.binaries)
        first, second = constructors['EXE'].call_args_list
        self.assertEqual(first[0], second[0])
        a, b = dict(first[1]), dict(second[1])
        self.assertEqual((a.pop('name'), a.pop('debug'), a.pop('console')),
                         ('CutPlanHelper', False, False))
        self.assertEqual((b.pop('name'), b.pop('debug'), b.pop('console')),
                         ('CutPlanHelperDiagnostic', True, True))
        self.assertEqual(a, b)
        self.assertFalse(a['upx'])
        self.assertFalse(a['strip'])

    def test_wrong_python_is_rejected_before_analysis(self):
        with mock.patch.object(build_recipe.sys, 'version_info', (3, 9, 0)), self.assertRaises(SystemExit):
            build_recipe.create_build(ROOT, {})

    def test_wrong_architecture_is_rejected_before_analysis(self):
        with mock.patch.object(build_recipe.struct, 'calcsize', return_value=4), self.assertRaises(SystemExit):
            build_recipe.create_build(ROOT, {})

    def test_wrong_pyinstaller_is_rejected_before_analysis(self):
        with mock.patch.object(build_recipe.PyInstaller, '__version__', '6.0'), self.assertRaises(SystemExit):
            build_recipe.create_build(ROOT, {})


if __name__ == '__main__':
    unittest.main()
