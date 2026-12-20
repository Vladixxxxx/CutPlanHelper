"""Migration of saved v1 RNS defaults, with explicit protection of manual names."""
import copy
import json
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / 'tests'))
import openpyxl
import project_excel
import project_model
from test_rns_names import info


def model(current=None, name=None, state=None, items=None):
    current = current or info(thick='0.8')
    groups = {'sheet': [] if items is None else items}
    meta = {'normalized': True, 'group_info': {'sheet': current}, 'rns_names': {}}
    if name is not None:
        meta['rns_names']['sheet'] = name
    if state is not None:
        meta['rns_name_state'] = {'sheet': state}
    return groups, meta


def item():
    return {'row_id': 'position-1', 'excel_name': 'LR 10.1', 'part_name': 'LR 10.1',
            'qty': '2', 'qty_valid': True, 'qty_sources': [], 'lr_sources': []}


class NameMigrationTests(unittest.TestCase):
    def test_user_914_old_standard_name_is_migrated_not_treated_as_manual(self):
        old = 'zapusk 914 -0.8 -2500x1250 -noTTI -nofoil.rns'
        groups, meta = model(name=old)
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        self.assertEqual(meta['rns_names']['sheet'], 'zapusk 914 -0.8.rns')
        self.assertEqual(meta['rns_name_state']['sheet']['source'], 'auto')
        self.assertEqual(meta['rns_name_migrations'][0]['old'], old)

    def test_all_old_tti_film_combinations_use_current_rules(self):
        for tti in (False, True):
            for film in (False, True):
                with self.subTest(tti=tti, film=film):
                    current = info(thick='1.5', family='n304', tti=tti, film=film)
                    old = project_model.legacy_default_rns_name('zapusk 914', current)
                    groups, meta = model(current, old)
                    project_model.ensure_rns_names(groups, meta, 'zapusk 914')
                    expected = 'zapusk 914 -1.5n' + ('-nofoil' if tti else '') + '.rns'
                    self.assertEqual(meta['rns_names']['sheet'], expected)
                    self.assertEqual(meta['group_info']['sheet'], current)

    def test_nonstandard_old_name_is_migrated_with_size_before_code(self):
        current = info(3000, 1500, '3.0', 'n304')
        old = project_model.legacy_default_rns_name('zapusk 914', current)
        groups, meta = model(current, old)
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        self.assertEqual(meta['rns_names']['sheet'], 'zapusk 914-3000x1500-3.0n.rns')

    def test_old_numeric_collision_suffixes_are_recognized(self):
        base = project_model.legacy_default_rns_name('zapusk 914', info(thick='0.8'))
        for suffix in ('-2', '-10', '-123'):
            with self.subTest(suffix=suffix):
                groups, meta = model(name=base[:-4] + suffix + '.rns')
                project_model.ensure_rns_names(groups, meta, 'zapusk 914')
                self.assertEqual(meta['rns_names']['sheet'], 'zapusk 914 -0.8.rns')

    def test_explicit_manual_old_looking_name_is_never_migrated(self):
        old = project_model.legacy_default_rns_name('zapusk 914', info(thick='0.8'))
        groups, meta = model(name=old, state={'source': 'manual'})
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        self.assertEqual(meta['rns_names']['sheet'], old)
        self.assertNotIn('rns_name_migrations', meta)

    def test_unmarked_manual_prefix_and_partial_old_templates_are_preserved(self):
        old = project_model.legacy_default_rns_name('zapusk 914', info(thick='0.8'))
        for name in ('P8 ' + old, 'P8 zapusk 911-0.8n.rns', old.replace('-noTTI', '-TTI'),
                     old.replace('-nofoil', '-foil'), old.replace('2500x1250', '1800x1250'),
                     old[:-4] + '-02.rns', 'custom-name.rns'):
            with self.subTest(name=name):
                groups, meta = model(name=name)
                project_model.ensure_rns_names(groups, meta, 'zapusk 914')
                self.assertEqual(meta['rns_names']['sheet'], name)
                self.assertEqual(meta['rns_name_state']['sheet']['source'], 'manual')

    def test_changed_auto_snapshot_is_manual_even_when_it_now_matches_old_template(self):
        current = info(thick='0.8')
        old = project_model.legacy_default_rns_name('zapusk 914', current)
        state = project_model.make_rns_name_state('another-assigned-name.rns')
        groups, meta = model(current, old, state)
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        self.assertEqual(meta['rns_names']['sheet'], old)
        self.assertEqual(meta['rns_name_state']['sheet']['source'], 'manual')

    def test_preserved_manual_names_are_reserved_before_migrating_other_groups(self):
        current = info(thick='0.8')
        old = project_model.legacy_default_rns_name('zapusk 914', current)
        groups = {'old-one': [], 'old-two': [], 'manual': []}
        meta = {'group_info': {key: copy.deepcopy(current) for key in groups},
                'rns_names': {'old-one': old, 'old-two': old[:-4] + '-2.rns', 'manual': 'ZAPUSK 914 -0.8.RNS'},
                'rns_name_state': {'manual': {'source': 'manual'}}}
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        self.assertEqual(meta['rns_names']['manual'], 'ZAPUSK 914 -0.8.RNS')
        self.assertEqual(meta['rns_names']['old-one'], 'zapusk 914 -0.8-2.rns')
        self.assertEqual(meta['rns_names']['old-two'], 'zapusk 914 -0.8-3.rns')

    def test_migration_is_idempotent_and_current_assigned_names_survive_refresh(self):
        old = project_model.legacy_default_rns_name('zapusk 914', info(thick='0.8'))
        groups, meta = model(name=old)
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        before = copy.deepcopy(meta)
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        self.assertEqual(meta, before)
        project_model.ensure_rns_names(groups, meta, 'another-project')
        self.assertEqual(meta['rns_names'], before['rns_names'])

    def test_unknown_size_is_not_promoted_to_standard_by_migration(self):
        current = info(thick='0.8')
        current.update(sheet_size_found=False, sheet_size_status='missing', sheet_size_text='')
        groups, meta = model(current, project_model.legacy_default_rns_name('zapusk 914', current))
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        self.assertEqual(meta['rns_names']['sheet'], 'zapusk 914 -0.8.rns')
        self.assertFalse(meta['group_info']['sheet']['sheet_size_found'])

    def test_manual_state_survives_group_rekeying_and_quantity_references(self):
        key = 'Лист 0,8х1250х2500мм ст3 | БЕЗ ТТИ'
        position = item()
        groups = {key: [position]}
        meta = {'group_info': {key: info(thick='0.8')}, 'rns_names': {key: 'custom.rns'},
                'rns_name_state': {key: {'source': 'manual'}}}
        project_model.ensure_project_groups(groups, meta)
        new_key = next(iter(groups))
        self.assertEqual(meta['rns_name_state'][new_key], {'source': 'manual'})
        self.assertIs(groups[new_key][0], position)


class NameStateExcelTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='rns-name-migration-')
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.target = self.root / 'Перечень_исправленный.xlsx'

    def write(self, groups, meta):
        project_excel.write_project_excel(str(self.target), groups, meta, launch='914', backup=False)

    def read(self):
        groups, _count, _launch, meta = project_excel.read_project_excel(str(self.target))
        return groups, meta

    def test_old_workbook_migrate_save_and_reopen_keeps_clean_name(self):
        old = project_model.legacy_default_rns_name('zapusk 914', info(thick='0.8'))
        groups, meta = model(name=old, items=[item()])
        self.write(groups, meta)
        groups, meta = self.read()
        project_model.ensure_rns_names(groups, meta, 'zapusk 914')
        self.write(groups, meta)
        reopened, stored = self.read()
        self.assertEqual(stored['rns_names']['sheet'], 'zapusk 914 -0.8.rns')
        self.assertEqual(stored['rns_name_state']['sheet']['source'], 'auto')
        project_model.ensure_rns_names(reopened, stored, 'zapusk 914')
        self.assertNotIn('rns_name_migrations', stored)
        book = openpyxl.load_workbook(str(self.target), data_only=False)
        try:
            self.assertEqual(book['Перечень']['H2'].value, 'zapusk 914 -0.8.rns')
            record = json.loads(next(row[1].value for row in book[project_excel.META_SHEET].iter_rows() if row[0].value == 'group'))
            self.assertEqual(record['rns_name_state']['source'], 'auto')
        finally:
            book.close()

    def test_explicit_manual_name_state_survives_empty_group_roundtrip(self):
        old = project_model.legacy_default_rns_name('zapusk 914', info(thick='0.8'))
        groups, meta = model(name=old, state={'source': 'manual'})
        self.write(groups, meta)
        reopened, stored = self.read()
        project_model.ensure_rns_names(reopened, stored, 'zapusk 914')
        self.assertEqual(stored['rns_names']['sheet'], old)
        self.assertEqual(stored['rns_name_state']['sheet']['source'], 'manual')

    def test_visible_excel_edit_to_old_template_is_preserved_as_manual(self):
        current = info(thick='0.8')
        name = project_model.default_rns_name('zapusk 914', current)
        old = project_model.legacy_default_rns_name('zapusk 914', current)
        groups, meta = model(current, name, project_model.make_rns_name_state(name), [item()])
        self.write(groups, meta)
        book = openpyxl.load_workbook(str(self.target), data_only=False)
        book['Перечень']['H2'] = old
        book.save(str(self.target)); book.close()
        reopened, stored = self.read()
        self.assertEqual(stored['rns_name_state']['sheet'], {'source': 'manual'})
        project_model.ensure_rns_names(reopened, stored, 'zapusk 914')
        self.assertEqual(stored['rns_names']['sheet'], old)

    def test_auto_origin_is_not_lost_by_unchanged_visible_excel_column(self):
        current = info(thick='0.8')
        name = project_model.default_rns_name('zapusk 914', current)
        groups, meta = model(current, name, project_model.make_rns_name_state(name), [item()])
        self.write(groups, meta)
        reopened, stored = self.read()
        self.assertEqual(stored['rns_name_state']['sheet'], project_model.make_rns_name_state(name))
        project_model.ensure_rns_names(reopened, stored, 'zapusk 914')
        self.assertEqual(stored['rns_names']['sheet'], name)


if __name__ == '__main__':
    unittest.main()
