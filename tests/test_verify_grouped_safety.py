"""Read-only verification safety: generated fixtures, no server or original inputs."""
from pathlib import Path
import shutil
import sys
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT), str(ROOT / 'tests')]
import verify_grouped
import test_verify_grouped as fixtures
item = fixtures.item


class VerificationSafetyTests(unittest.TestCase):
    def project(self, family='fe37', material='Лист х/к 1,0х1250х2500'):
        fixture = fixtures.GroupedVerifyTests()
        fixture.setUp()
        self.addCleanup(fixture.doCleanups)
        symbol = fixture.symbol('LR 10.1 (01-001-24)')
        fixture.add_group('a', material, [item('10.1 (01-001-24)', '1', 10, symbol)])
        fixture.meta['group_info']['a']['family'] = family
        return fixture, symbol

    def compare(self, fixture, **kwargs):
        return verify_grouped.compare_project(str(fixture.root), fixture.excel, **kwargs)

    def prepare(self, fixture):
        fixture.excel = fixture.write()
        return fixture.key('a')

    def test_card_metal_and_thickness_are_not_compared_with_excel(self):
        fixture, symbol = self.project()
        name = self.prepare(fixture)
        fixture.drg('card.drg', [(symbol, 1)], sheets=1)
        for material, thickness in (('AL', '5'), ('AISI321', '0.6'), ('', ''), ('UNKNOWN', 'invalid')):
            with self.subTest(material=material, thickness=thickness):
                fixture.rns(name, [(symbol, 1)], material=material, thickness=thickness)
                result = self.compare(fixture)
                self.assertEqual(result['errors'], [])
                self.assertEqual(result['issues'], [])
                self.assertEqual(result['rows'][0]['level'], 'ok')

    def test_wrong_rns_format_still_prevents_green_OK_without_metal_checks(self):
        fixture, symbol = self.project()
        name = self.prepare(fixture)
        rns = fixture.rns(name, [(symbol, 1)], material='AL', thickness='5')
        text = rns.read_text(encoding='utf-8').replace('<SheetX>2500</SheetX>', '<SheetX>9999</SheetX>')
        rns.write_text(text, encoding='utf-8')
        fixture.drg('card.drg', [(symbol, 1)], sheets=1)
        result = self.compare(fixture)
        self.assertFalse(any('Толщина' in error or 'материал' in error.lower() for error in result['errors']))
        self.assertTrue(any('Формат' in error for error in result['errors']))
        self.assertEqual(result['rows'][0]['level'], 'error')

    def test_drg_metal_cannot_resolve_ambiguous_groups(self):
        fixture, symbol = self.project()
        fixture.add_group('b', 'Лист алюминиевый 1,0х1250х2500', [item('10.1 (01-001-24)', '1', 11, symbol)])
        fixture.meta['group_info']['b']['family'] = 'al'
        self.prepare(fixture)
        for alias in ('a', 'b'):
            fixture.rns(fixture.key(alias), [(symbol, 1)], material='AL' if alias == 'b' else 'FE37')
        card = fixture.drg('ambiguous.drg', [(symbol, 1)], sheets=1)
        card.write_text(card.read_text(encoding='utf-8').replace('<RadanSchedule>',
            '<RadanSchedule><Sheet><Material>AL</Material><Thickness>1</Thickness></Sheet>'), encoding='utf-8')
        result = self.compare(fixture)
        self.assertTrue(any('однозначно' in error for error in result['errors']))
        self.assertTrue(any(row['group'] == '—' for row in result['rows']))

    def test_unavailable_actual_RNS_symbol_is_not_hidden_by_existing_excel_binding(self):
        fixture, symbol = self.project()
        name = self.prepare(fixture)
        missing = fixture.root / 'missing' / Path(symbol).name
        fixture.rns(name, [(str(missing), 1)])
        fixture.drg('card.drg', [(symbol, 1)], sheets=1)
        result = self.compare(fixture)
        self.assertTrue(any('Фактический Symbol' in error for error in result['errors']))
        self.assertEqual(result['rows'][0]['level'], 'error')

    def test_mixed_shop_technology_suffixes_do_not_reenable_user_material_equality_check(self):
        fixture, first = self.project()
        second = fixture.symbol('LR 20.1')
        fixture.groups['a'].append(item('20.1', '1', 11, second))
        name = self.prepare(fixture)
        rns = fixture.rns(name, [(first, 1), (second, 1)], material='FE37-1.3kW')
        text = rns.read_text(encoding='utf-8')
        token = '<Material>FE37-1.3kW</Material>'
        at = text.rfind(token)
        rns.write_text(text[:at] + '<Material>FE37-1.8kW</Material>' + text[at + len(token):], encoding='utf-8')
        fixture.drg('card.drg', [(first, 1), (second, 1)], sheets=1)
        result = self.compare(fixture)
        self.assertEqual(result['errors'], [])
        self.assertTrue(all(row['level'] == 'ok' for row in result['rows']))

    def test_invalid_NumberSheets_never_defaults_or_truncates_to_one(self):
        fixture, symbol = self.project()
        name = self.prepare(fixture)
        fixture.rns(name, [(symbol, 1)])
        drg = fixture.drg('card.drg', [(symbol, 1)], sheets=1)
        original = drg.read_text(encoding='utf-8')
        for value in ('0', '-2', '1.9', 'NaN', '', 'True'):
            with self.subTest(value=value):
                drg.write_text(original.replace('<NumberSheets>1</NumberSheets>', '<NumberSheets>%s</NumberSheets>' % value), encoding='utf-8')
                result = self.compare(fixture)
                self.assertTrue(any('NumberSheets' in error for error in result['errors']), result)
                self.assertFalse(any(row['level'] == 'ok' for row in result['rows']))

    def test_missing_NumberSheets_in_per_sheet_DRG_is_an_error(self):
        fixture, symbol = self.project()
        self.prepare(fixture)
        drg = fixture.drg('card.drg', [(symbol, 1)], sheets=1)
        drg.write_text(drg.read_text(encoding='utf-8').replace('<NumberSheets>1</NumberSheets>', ''), encoding='utf-8')
        result = self.compare(fixture)
        self.assertTrue(any('NumberSheets' in error for error in result['errors']))

    def test_legacy_total_count_DRG_needs_no_invented_sheet_multiplier(self):
        fixture, symbol = self.project()
        self.prepare(fixture)
        path = fixture.root / 'legacy.drg'
        path.write_text('<RadanSchedule><Info name="*.sym"><Symbol name="%s" count="3"/></Info></RadanSchedule>' % symbol, encoding='utf-8')
        parsed = verify_grouped._parse_drg(str(path))
        self.assertIsNone(parsed['sheets'])
        self.assertEqual(parsed['parts'][0]['qty'], 3)

    def test_skip_aluminium_excludes_plan_RNS_DRG_and_errors_symmetrically(self):
        fixture, symbol = self.project(family='al', material='Лист алюминиевый 1,0х1250х2500')
        name = self.prepare(fixture)
        fixture.rns(name, [(symbol, 1)], material='AL')
        fixture.drg('card.drg', [(symbol, 1)], sheets=1)
        result = self.compare(fixture, skip_al=True)
        self.assertEqual(result['errors'], [])
        self.assertEqual(result['rows'], [])
        self.assertEqual(result['summary']['error'], 0)
        self.assertEqual(result['summary']['group_count'], 0)

    def test_skipped_aluminium_only_DRG_does_not_validate_its_bad_counts(self):
        fixture, symbol = self.project(family='al', material='Лист алюминиевый 1,0х1250х2500')
        self.prepare(fixture)
        fixture.drg('card.drg', [(symbol, 0)], sheets=0)
        result = self.compare(fixture, skip_al=True)
        self.assertEqual(result['errors'], [])
        self.assertEqual(result['rows'], [])

    def test_shared_LR_is_partitioned_using_exact_registered_NestFolders(self):
        fixture, symbol = self.project()
        fixture.add_group('b', 'Лист х/к 1,0х1250х1800', [item('10.1 (01-001-24)', '1', 11, symbol)])
        fixture.meta['group_info']['b'].update(sheet_x=1800, sheet_size_text='1800x1250')
        self.prepare(fixture)
        for alias, width in (('a', 2500), ('b', 1800)):
            folder = fixture.root / ('nest-' + alias)
            folder.mkdir()
            rns = fixture.rns(fixture.key(alias), [(symbol, 1)])
            text = rns.read_text(encoding='utf-8').replace('C:\\x', str(folder)).replace('<SheetX>2500</SheetX>', '<SheetX>%s</SheetX>' % width)
            rns.write_text(text, encoding='utf-8')
            (folder / (alias + '.drg')).write_text(
                '<RadanSchedule><NumberSheets>1</NumberSheets><Parts><Part><FilePath>%s</FilePath>'
                '<NumOff>1</NumOff></Part></Parts></RadanSchedule>' % symbol, encoding='utf-8')
        result = self.compare(fixture)
        self.assertEqual(result['errors'], [], result)
        self.assertEqual(len(result['rows']), 2)
        self.assertTrue(all(row['level'] == 'ok' for row in result['rows']))
        self.assertEqual({row['group'] for row in result['rows']}, {fixture.key('a'), fixture.key('b')})

    def test_shared_LR_without_ownership_proof_stays_explicitly_ambiguous(self):
        fixture, symbol = self.project()
        fixture.add_group('b', 'Лист х/к 1,0х1250х1800', [item('10.1 (01-001-24)', '1', 11, symbol)])
        fixture.meta['group_info']['b'].update(sheet_x=1800, sheet_size_text='1800x1250')
        self.prepare(fixture)
        fixture.rns(fixture.key('a'), [(symbol, 1)])
        rns = fixture.rns(fixture.key('b'), [(symbol, 1)])
        rns.write_text(rns.read_text(encoding='utf-8').replace('<SheetX>2500</SheetX>', '<SheetX>1800</SheetX>'), encoding='utf-8')
        fixture.drg('unknown.drg', [(symbol, 1)], sheets=1)
        result = self.compare(fixture)
        self.assertTrue(any('однозначно' in error for error in result['errors']))
        unassigned = [row for row in result['rows'] if row['group'] == '—']
        self.assertEqual(len(unassigned), 1)
        self.assertEqual(result['summary']['error'], 1)
        self.assertEqual(result['summary']['drg'], 1)

    def test_unknown_LR_DRG_is_not_assigned_using_a_single_known_member(self):
        fixture, symbol = self.project()
        name = self.prepare(fixture)
        fixture.rns(name, [(symbol, 1)])
        other = fixture.symbol('LR 999.1')
        fixture.drg('mixed.drg', [(symbol, 1), (other, 1)], sheets=1)
        result = self.compare(fixture)
        self.assertTrue(result['errors'])
        unassigned = [row for row in result['rows'] if row['group'] == '—']
        self.assertEqual(len(unassigned), 2)
        self.assertEqual(result['summary']['error'], 2)
        self.assertEqual(result['summary']['drg'], 2)

    def test_nested_duplicate_registered_basename_cannot_double_count_root_RNS(self):
        fixture, symbol = self.project()
        name = self.prepare(fixture)
        original = fixture.rns(name, [(symbol, 1)])
        stale = fixture.root / 'old-output'; stale.mkdir()
        shutil.copy2(str(original), str(stale / name))
        fixture.drg('card.drg', [(symbol, 1)], sheets=1)
        result = self.compare(fixture)
        active = [row for row in result['rows'] if row['group'] == name]
        self.assertEqual(active[0]['rns'], 1)
        self.assertEqual(len([row for row in result['rows'] if row['status'] == 'Лишний/устаревший RNS']), 1)

    def test_scan_access_errors_are_reported_instead_of_silently_hidden(self):
        fixture, symbol = self.project()
        self.prepare(fixture)
        def walk(path, onerror):
            onerror(PermissionError('synthetic inaccessible directory'))
            yield path, [], []
        with mock.patch.object(verify_grouped.os, 'walk', side_effect=walk):
            result = self.compare(fixture)
        self.assertTrue(any('неполный' in error for error in result['errors']))

    def test_padded_or_UTF16_DTD_is_rejected_before_entity_expansion(self):
        fixture, _symbol = self.project()
        path = fixture.root / 'entity.drg'
        text = (' ' * 5000) + '<!DOCTYPE x [<!ENTITY x "payload">]><x>&x;</x>'
        for encoding in ('utf-8', 'utf-16'):
            path.write_bytes(text.encode(encoding))
            with self.assertRaisesRegex(ValueError, 'DTD'):
                verify_grouped._safe_xml(str(path))


if __name__ == '__main__':
    unittest.main()
