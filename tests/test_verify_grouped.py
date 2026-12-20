"""Grouped verification regressions on generated temporary projects only.

No user project, server SYM or application UI is touched.
"""
import os
from pathlib import Path
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import openpyxl
import project_excel
import project_model
import verify_grouped
import quantity_validation


def source_row(row, qty):
    checked = quantity_validation.validate_quantity(qty)
    return {'row': row, 'qty_col': 13, 'qty_raw': checked['raw'], 'qty_value': checked['value'],
            'qty_valid': checked['valid'], 'qty_error': checked['error'], 'qty_edited': False}


def item(name, qty, row=10, path=''):
    return {'excel_name': name, 'part_name': name, 'original_lr': name, 'qty': qty,
            'qty_sources': [source_row(row, qty)],
            'lr_sources': [{'row': row, 'position': 0, 'name': name}],
            'resolution_state': 'available' if path else 'missing',
            'confirmed_path': path, 'server_path': path,
            'server_name': Path(path).stem if path else '', 'note': ''}


def group(material, tti=False, film=False, x=2500, y=1250):
    return {'family': 'fe37', 'material_text': material, 'thick': '1.0',
            'sheet_x': x, 'sheet_y': y, 'sheet_size_found': True,
            'sheet_size_text': project_model.size_text(x, y), 'sheet_size_status': 'found',
            'tti': tti, 'film': film, 'film_possible': film, 'material_row': 5}


class GroupedVerifyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='cutplan-verify-')
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name).resolve()
        self.symbols = self.root / 'symbols'
        self.symbols.mkdir()
        self.groups = {}
        self.meta = {'group_info': {}, 'rns_names': {}}

    def symbol(self, name):
        path = self.symbols / (name + '.sym')
        path.write_bytes(b'synthetic')
        return str(path)

    def add_group(self, alias, material, items, tti=False, film=False):
        self.groups[alias] = items
        self.meta['group_info'][alias] = group(material, tti, film)
        self.addCleanup(lambda: None)

    def key(self, alias):
        """Final RNS filename for an added group, resolved by inserted order."""
        return self.meta['rns_names'][list(self.groups)[self.aliases.index(alias)]]

    def write(self, name='Перечень_исправленный.xlsx'):
        target = self.root / name
        self.aliases = list(self.groups)
        project_model.ensure_project_groups(self.groups, self.meta)
        project_model.ensure_rns_names(self.groups, self.meta, 'zapusk 42')
        self.assertEqual(len(self.meta['rns_names']), len(self.aliases))
        project_excel.write_project_excel(str(target), self.groups, self.meta, '42',
                                         str(self.root / 'original.xlsx'), 'fingerprint', backup=False)
        return str(target)

    def rns(self, name, parts, material='FE37', thickness='1'):
        body = ''.join('<Part><Symbol>%s</Symbol><Number>%s</Number><Material>%s</Material>'
                       '<Thickness>%s</Thickness><Orient>7</Orient><Priority>5</Priority></Part>' % (
                           symbol, qty, material, thickness) for symbol, qty in parts)
        text = ('<?xml version="1.0" encoding="UTF-8"?>'
                '<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails><JobName>%s</JobName>'
                '<NestFolder>C:\\x</NestFolder><SheetSource source="single"><Sheet>'
                '<Material>%s</Material><Thickness>%s</Thickness><SheetX>2500</SheetX>'
                '<SheetY>1250</SheetY><SheetUnits>mm</SheetUnits></Sheet></SheetSource></JobDetails>'
                '<Parts count="%d">%s</Parts></RadanSchedule>') % (
                    Path(name).stem, material, thickness, len(parts), body)
        path = self.root / name
        path.write_text(text, encoding='utf-8')
        return path

    def drg(self, name, parts, sheets=2):
        body = ''.join('<Part><FilePath>%s</FilePath><NumOff>%s</NumOff></Part>' % pair for pair in parts)
        text = ('<RadanSchedule><NumberSheets>%d</NumberSheets><Parts>%s</Parts></RadanSchedule>'
                % (sheets, body))
        path = self.root / name
        path.write_text(text, encoding='utf-8')
        return path

    def test_two_notices_same_drawing_stay_separate_groups(self):
        a = self.symbol('LR 10.1 (01-123-24)')
        b = self.symbol('LR 10.1 (02-123-24)')
        self.add_group('a', '01.00002 Лист х/к 1,0х1250х2500', [item('10.1 (01-123-24)', '2', 10, a)])
        self.add_group('b', '01.00003 Лист х/к 1,5х1250х2500', [item('10.1 (02-123-24)', '3', 11, b)])
        excel = self.write()
        self.rns(self.key('a'), [(a, 2)])
        self.rns(self.key('b'), [(b, 3)])
        self.drg('A.drg', [(a, 1)], sheets=2)
        self.drg('B.drg', [(b, 1)], sheets=3)
        result = verify_grouped.compare_project(str(self.root), excel)
        self.assertFalse(result['errors'], result['errors'])
        by_group = {}
        for row in result['rows']:
            by_group.setdefault(row['group'], []).append(row)
        self.assertEqual(set(by_group), {self.key('a'), self.key('b')})
        for name, expected in ((self.key('a'), 2), (self.key('b'), 3)):
            row = by_group[name][0]
            self.assertEqual((row['excel'], row['rns'], row['drg']), (expected, expected, expected))
            self.assertEqual(row['level'], 'ok')

    def test_drg_sheet_multiplier_applies_once(self):
        a = self.symbol('LR 20.1')
        self.add_group('a', '01.00002 Лист х/к 1,0х1250х2500', [item('20.1', '6', 10, a)])
        excel = self.write()
        self.rns(self.key('a'), [(a, 6)])
        self.drg('A.drg', [(a, 2)], sheets=3)
        result = verify_grouped.compare_project(str(self.root), excel)
        row = result['rows'][0]
        self.assertEqual((row['excel'], row['rns'], row['drg']), (6, 6, 6))
        self.assertEqual(result['drg_info'][0]['sheets'], 3)

    def test_missing_rns_is_reported_not_silently_ok(self):
        a = self.symbol('LR 30.1')
        self.add_group('a', '01.00002 Лист х/к 1,0х1250х2500', [item('30.1', '1', 10, a)])
        excel = self.write()
        self.drg('A.drg', [(a, 1)], sheets=1)
        result = verify_grouped.compare_project(str(self.root), excel)
        row = result['rows'][0]
        self.assertEqual(row['level'], 'error')
        self.assertIn('Нет в RNS', row['status'])

    def test_unregistered_rns_is_not_counted_into_a_group(self):
        a = self.symbol('LR 40.1')
        self.add_group('a', '01.00002 Лист х/к 1,0х1250х2500', [item('40.1', '1', 10, a)])
        excel = self.write()
        self.rns(self.key('a'), [(a, 1)])
        self.rns('obsolete.rns', [(a, 5)])
        result = verify_grouped.compare_project(str(self.root), excel)
        self.assertTrue(any(row['status'] == 'Лишний/устаревший RNS' for row in result['rows']))
        active = [row for row in result['rows'] if row['group'] == self.key('a')]
        self.assertEqual(active[0]['rns'], 1)

    def test_invalid_quantity_and_unavailable_symbol_are_errors(self):
        a = self.symbol('LR 50.1')
        bad = item('50.1', '0', 10, a)
        self.add_group('a', '01.00002 Лист х/к 1,0х1250х2500', [bad])
        excel = self.write()
        result = verify_grouped.compare_project(str(self.root), excel)
        self.assertTrue(result['errors'])

    def test_ls_is_never_a_replacement_for_actual_lr(self):
        a = self.symbol('LR 60.1')
        self.add_group('a', '01.00002 Лист х/к 1,0х1250х2500', [item('60.1', '1', 10, a)])
        excel = self.write()
        self.rns(self.key('a'), [(a, 1)])
        self.drg('A.drg', [(a, 1)])
        result = verify_grouped.compare_project(str(self.root), excel)
        self.assertFalse(result['errors'])
        self.assertEqual(result['rows'][0]['display'], '60.1')


if __name__ == '__main__':
    unittest.main()
