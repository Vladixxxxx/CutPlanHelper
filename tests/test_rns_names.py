"""Shop RNS naming and persisted manual overrides on private temporary workbooks."""
import copy
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import project_excel
import project_model


def info(x=2500, y=1250, thick='1.0', family='fe37', tti=False, film=False):
    return {'sheet_x': x, 'sheet_y': y, 'sheet_size_found': True,
            'sheet_size_status': 'found', 'sheet_size_text': '%sx%s' % (x, y),
            'thick': thick, 'family': family, 'tti': tti, 'film': film,
            'material_text': 'Лист', 'group_id': 'sheet-1', 'material_order': 1}


class ShopRnsNameTests(unittest.TestCase):
    def test_user_examples(self):
        cases = [('zapusk 911', info(), 'zapusk 911 -1.0.rns'),
                 ('zapusk 911', info(thick='1.5', family='n304', tti=True), 'zapusk 911 -1.5n-nofoil.rns'),
                 ('P8 zapusk 911', info(1800, 1250, '0.8', 'n304', film=True),
                  'P8 zapusk 911-1800x1250-0.8n.rns')]
        for project, current, expected in cases:
            with self.subTest(expected=expected):
                self.assertEqual(project_model.default_rns_name(project, current), expected)

    def test_standard_both_orders_and_numeric_spellings_are_implicit(self):
        for x, y in ((2500, 1250), (1250, 2500), ('1250.0', '2500'), (2500.0, 1250.0)):
            with self.subTest(size=(x, y)):
                self.assertEqual(project_model.default_rns_name('zapusk 911', info(x, y)), 'zapusk 911 -1.0.rns')

    def test_tti_only_controls_nofoil_and_never_appears_in_name(self):
        for tti in (False, True):
            for film in (False, True):
                with self.subTest(tti=tti, film=film):
                    current = info(thick='1.5', family='n304', tti=tti, film=film)
                    expected = 'zapusk 911 -1.5n' + ('-nofoil' if tti else '') + '.rns'
                    name = project_model.default_rns_name('zapusk 911', current)
                    self.assertEqual(name, expected)
                    self.assertNotIn('tti', name.casefold())
                    self.assertNotIn('тти', name.casefold())

    def test_material_suffixes_are_preserved(self):
        suffixes = {'fe37': '', 'n304': 'n', 'n316': 'n316', 'n321': 'n321',
                    'zerk': 'n-ZERK', 'al': 'al', 'zn': 'zn', 'sn': 'sn', 'cu': 'cu'}
        for family, suffix in suffixes.items():
            with self.subTest(family=family):
                self.assertEqual(project_model.default_rns_name('run', info(family=family)),
                                 'run -1.0%s.rns' % suffix)

    def test_nonstandard_size_precedes_code_and_no_units_or_foil(self):
        self.assertEqual(project_model.default_rns_name('run', info(1500, 3000, '3,0', 'n321', tti=True)),
                         'run-3000x1500-3.0n321-nofoil.rns')
        self.assertEqual(project_model.default_rns_name('run', info(1800.5, 1250)),
                         'run-1800.5x1250-1.0.rns')

    def test_missing_or_ambiguous_size_is_not_guessed_from_fallback_axes(self):
        for status in ('missing', 'ambiguous'):
            current = info(3000, 1500)
            current.update(sheet_size_found=False, sheet_size_status=status)
            self.assertIsNone(project_model.rns_sheet_dimensions(current))
            self.assertEqual(project_model.default_rns_name('run', current), 'run -1.0.rns')
        current['sheet_size_found'] = True
        self.assertIsNone(project_model.rns_sheet_dimensions(current))

    def test_verified_axes_win_over_stale_size_caption(self):
        current = info(1800, 1250)
        current['sheet_size_text'] = '2500x1250'
        self.assertEqual(project_model.default_rns_name('run', current), 'run-1800x1250-1.0.rns')

    def test_explicit_size_text_fallback_accepts_cyrillic_separator(self):
        current = info()
        current.update(sheet_x=None, sheet_y=None, sheet_size_text='1800х1250')
        self.assertEqual(project_model.default_rns_name('run', current), 'run-1800x1250-1.0.rns')
        current['sheet_size_text'] = 'not a size'
        self.assertIsNone(project_model.rns_sheet_dimensions(current))

    def test_auto_collisions_and_manual_names_survive_recalculation(self):
        groups = {'one': [], 'two': [], 'manual': []}
        meta = {'group_info': {key: info() for key in groups}, 'rns_names': {'manual': 'custom.rns'}}
        project_model.ensure_rns_names(groups, meta, 'run')
        self.assertEqual(meta['rns_names'], {'one': 'run -1.0.rns', 'two': 'run -1.0-2.rns', 'manual': 'custom.rns'})
        before = copy.deepcopy(meta['rns_names'])
        project_model.ensure_rns_names(groups, meta, 'another run')
        self.assertEqual(meta['rns_names'], before)

    def test_manual_prefix_and_missing_extension_are_preserved(self):
        self.assertEqual(project_model.validate_rns_name('P8 zapusk 911-1800х1250-0.8n'),
                         'P8 zapusk 911-1800х1250-0.8n.rns')

    def test_manual_names_survive_workbook_reload_and_next_refresh(self):
        with tempfile.TemporaryDirectory(prefix='rns-name-roundtrip-') as folder:
            target = str(Path(folder) / 'Перечень_исправленный.xlsx')
            groups = {'sheet': []}
            meta = {'normalized': True, 'group_info': {'sheet': info()},
                    'rns_names': {'sheet': 'P8 zapusk 911-1800х1250-0.8n.rns'}}
            project_excel.write_project_excel(target, groups, meta, launch='911')
            loaded_groups, count, launch, loaded_meta = project_excel.read_project_excel(target)
            self.assertEqual((count, launch), (0, '911'))
            project_model.ensure_project_groups(loaded_groups, loaded_meta)
            project_model.ensure_rns_names(loaded_groups, loaded_meta, 'zapusk 911')
            self.assertEqual(loaded_meta['rns_names']['sheet'], meta['rns_names']['sheet'])


if __name__ == '__main__':
    unittest.main()
