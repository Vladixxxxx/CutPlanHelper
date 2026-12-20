"""Safe production/draft release tests using injected metadata and attributes."""
import copy
from pathlib import Path
import sys
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import rns_release


def sheet():
    return {'family': 'fe37', 'thick': '1.0', 'sheet_x': 3000, 'sheet_y': 1500,
            'sheet_size_found': True, 'sheet_size_text': '3000x1500'}


def part(name='10', qty='5', path=r'C:\synthetic\LR 10.sym', status='available'):
    return {'part_name': name, 'excel_name': name, 'qty': qty, 'qty_valid': True,
            'row_id': name, 'qty_sources': [{'row': 12, 'qty_raw': qty}],
            'resolution_state': status,
            'resolution_result': {'status': status, 'path': path, 'name': 'LR 10',
                                  'label': status, 'message': status}}


def attributes():
    return {'material': 'FE37', 'thickness': '1.0', 'long_side': 200,
            'short_side': 30, 'orient': '7', 'priority': '5', 'strategy': 'laser'}


class ReleaseTests(unittest.TestCase):
    def setUp(self):
        self.loader = mock.Mock(side_effect=lambda path, defaults: attributes())
        self.rules = mock.Mock(side_effect=lambda path, cfg, attrs: attrs)
        self.probe = mock.Mock(return_value=True)

    def prepare(self, items, mode='production', info=None, path_mode='server', cfg=None, stat_probe=None):
        return rns_release.prepare_release(items, mode, info or sheet(), path_mode,
                                           r'C:\synthetic\project', {} if cfg is None else cfg,
                                           self.loader, self.rules, self.probe, stat_probe)

    def test_production_only_contains_available_valid_parts(self):
        plan = self.prepare([part()])
        self.assertEqual(plan['blocked'], [])
        self.assertEqual(plan['skipped'], [])
        self.assertEqual(plan['input_qty'], 5)
        self.assertEqual(plan['output_qty'], 5)
        self.assertEqual(plan['parts'][0]['qty'], '5')
        self.assertEqual(plan['parts'][0]['sym_path'], r'C:\synthetic\LR 10.sym')

    def test_unresolved_production_row_is_blocked_without_defaults(self):
        for status in ('missing', 'unavailable', 'ambiguous'):
            with self.subTest(status=status):
                self.loader.reset_mock()
                plan = self.prepare([part(path='', status=status)])
                self.assertTrue(plan['blocked'])
                self.assertEqual(plan['parts'], [])
                self.loader.assert_not_called()

    def test_draft_explicitly_skips_unresolved_and_keeps_only_valid_parts(self):
        plan = self.prepare([part(), part('20', '3', '', 'missing')], mode='draft')
        self.assertEqual(plan['blocked'], [])
        self.assertEqual(len(plan['parts']), 1)
        self.assertEqual(len(plan['skipped']), 1)
        self.assertEqual(plan['input_qty'], 8)
        self.assertEqual(plan['output_qty'], 5)
        self.assertEqual(plan['skipped'][0]['name'], '20')

    def test_both_modes_block_invalid_quantities_before_attributes(self):
        for mode in ('production', 'draft'):
            for qty in ('0', '-1', '1.5', 'abc', '', 'NaN'):
                with self.subTest(mode=mode, qty=qty):
                    self.loader.reset_mock()
                    plan = self.prepare([part(qty=qty)], mode=mode)
                    self.assertTrue(plan['blocked'])
                    self.assertEqual(plan['parts'], [])
                    self.loader.assert_not_called()

    def test_quantity_valid_flag_cannot_be_bypassed_with_numeric_display(self):
        item = part()
        item.update(qty_valid=False, qty_error='Original row is invalid')
        plan = self.prepare([item])
        self.assertTrue(plan['blocked'])
        self.loader.assert_not_called()

    def test_unknown_size_is_never_defaulted_in_either_mode(self):
        current = sheet()
        current['sheet_size_found'] = False
        for mode in ('production', 'draft'):
            with self.assertRaises(ValueError):
                self.prepare([part()], mode=mode, info=current)
        self.loader.assert_not_called()

    def test_invalid_size_numbers_and_mode_are_rejected(self):
        for value in (0, -5, float('nan'), float('inf'), True):
            current = sheet()
            current['sheet_x'] = value
            with self.assertRaises(ValueError):
                self.prepare([part()], info=current)
        with self.assertRaises(ValueError):
            self.prepare([part()], mode='unknown')
        with self.assertRaises(ValueError):
            self.prepare([part()], path_mode='unknown')

    def test_file_removed_after_check_blocks_production_and_skips_draft(self):
        self.probe.return_value = False
        prod = self.prepare([part()])
        self.assertTrue(prod['blocked'])
        draft = self.prepare([part(), part('20', '3', '', 'missing')], mode='draft')
        self.assertTrue(draft['skipped'])
        self.assertTrue(draft['blocked'])  # no usable parts cannot be emitted
        self.loader.assert_not_called()

    def test_permission_error_is_a_per_row_issue(self):
        self.probe.side_effect = PermissionError('denied')
        plan = self.prepare([part()])
        self.assertTrue(plan['blocked'])
        self.loader.assert_not_called()

    def test_local_keeps_exact_original_path_and_original_attributes(self):
        source = r'C:\synthetic\actual-source\LR 10.sym'
        plan = self.prepare([part(path=source)], path_mode='local')
        self.assertEqual(plan['blocked'], [])
        self.assertEqual(plan['parts'][0]['sym_path'], source)
        self.assertEqual(self.loader.call_args[0][0], source)
        self.assertEqual(self.rules.call_args[0][0], source)
        self.probe.assert_called_once_with(source)

    def test_local_does_not_require_or_invent_an_output_sym_copy(self):
        source = r'C:\synthetic\LR 10.sym'
        self.probe.side_effect = lambda path: path == source
        plan = self.prepare([part(path=source)], path_mode='local')
        self.assertEqual(plan['blocked'], [])
        self.assertEqual(plan['parts'][0]['sym_path'], source)
        self.loader.assert_called_once()

    def test_bad_attributes_do_not_become_reserved_production_defaults(self):
        for bad in ({'_error': 'unreadable'}, {'_geometry_error': 'bad units'}, {},
                    dict(attributes(), material=''),
                    dict(attributes(), long_side=0),
                    dict(attributes(), short_side=float('nan')),
                    dict(attributes(), orient='10'),
                    dict(attributes(), priority='0')):
            with self.subTest(bad=bad):
                self.loader.side_effect = None
                self.loader.return_value = bad
                plan = self.prepare([part()])
                self.assertTrue(plan['blocked'])
                self.assertEqual(plan['parts'], [])

    def test_group_thickness_is_required_even_for_draft(self):
        for mode in ('production', 'draft'):
            for value in (None, '', '0', '-1', 'abc', 'NaN', float('inf'), True):
                with self.subTest(mode=mode, thickness=value):
                    current = sheet()
                    current['thick'] = value
                    with self.assertRaisesRegex(ValueError, 'толщина.*группы/Excel'):
                        self.prepare([part()], mode=mode, info=current)
        self.loader.assert_not_called()

    def test_sym_thickness_and_units_do_not_block_or_supply_rns_thickness(self):
        current = dict(sheet(), thick='2,75', material_text='Лист х/к 2,75х1500х3000')
        for mode in ('production', 'draft'):
            for thickness, unit in ((42, 'in'), ('0', 'unknown'), ('-1', 'ft'),
                                    ('bad', 'cm'), ('NaN', 'not-mm'), (None, None)):
                with self.subTest(mode=mode, sym_thickness=thickness, sym_unit=unit):
                    parsed = dict(attributes(), thickness=thickness, thickness_units=unit)
                    before = copy.deepcopy(parsed)
                    self.loader.side_effect = None
                    self.loader.return_value = parsed
                    plan = self.prepare([part()], mode=mode, info=current)
                    self.assertEqual(plan['blocked'], [])
                    self.assertEqual(plan['skipped'], [])
                    self.assertEqual(plan['parts'][0]['thickness'], '2.75')
                    self.assertEqual(parsed, before)
                    self.assertEqual(self.rules.call_args[0][2]['thickness'], '2.75')
                    self.assertEqual(self.rules.call_args[0][2]['thickness_units'], 'mm')

    def test_missing_sym_thickness_and_rule_override_still_use_excel(self):
        parsed = attributes()
        parsed.pop('thickness')
        self.loader.side_effect = None
        self.loader.return_value = parsed
        self.rules.side_effect = lambda path, cfg, attrs: dict(attrs, thickness='99', thickness_units='in')
        plan = self.prepare([part()], info=dict(sheet(), thick='1,8'))
        self.assertEqual(plan['blocked'], [])
        self.assertEqual(plan['parts'][0]['thickness'], '1.8')

    def test_prepare_preserves_optional_material_flag_without_mutating_cfg(self):
        cfg = {'check_sym_materials': True, 'prio_enabled': False, 'orient_enabled': False}
        self.loader.side_effect = [dict(attributes(), material='FE37-1.8kW'), dict(attributes(), material='FE37-1.3kW')]
        plan = self.prepare([part(), part('20', '3', r'C:\synthetic\LR 20.sym')], cfg=cfg)
        self.assertEqual(plan['blocked'], [])
        self.assertEqual([item['material'] for item in plan['parts']], ['FE37-1.8kW', 'FE37-1.3kW'])
        self.assertTrue(cfg['check_sym_materials'])
        for call in self.rules.call_args_list:
            self.assertIs(call[0][1]['check_sym_materials'], True)
            self.assertIsNot(call[0][1], cfg)

    def test_version_change_during_attributes_is_still_blocked(self):
        before = mock.Mock(st_dev=1, st_ino=2, st_size=100, st_mtime_ns=10, st_ctime_ns=20)
        after = mock.Mock(st_dev=1, st_ino=2, st_size=100, st_mtime_ns=11, st_ctime_ns=20)
        plan = self.prepare([part()], stat_probe=mock.Mock(side_effect=[before, after]))
        self.assertTrue(plan['blocked'])
        self.assertEqual(plan['parts'], [])
        self.assertIn('SYM изменился во время чтения', plan['blocked'][0]['reason'])

    def test_commit_version_change_and_disappearance_are_still_blocked(self):
        details = mock.Mock(st_dev=1, st_ino=2, st_size=100, st_mtime_ns=10, st_ctime_ns=20)
        stat = mock.Mock(return_value=details)
        plan = self.prepare([part()], stat_probe=stat)
        self.assertEqual(plan['blocked'], [])
        rns_release.validate_release_sources(plan, self.probe, stat)
        details.st_mtime_ns += 1
        with self.assertRaisesRegex(ValueError, 'SYM изменился после чтения'):
            rns_release.validate_release_sources(plan, self.probe, stat)
        self.probe.return_value = False
        with self.assertRaisesRegex(ValueError, 'SYM стал недоступен'):
            rns_release.validate_release_sources(plan, self.probe, stat)

    def test_attribute_exception_becomes_issue_without_aborting_other_parts(self):
        self.loader.side_effect = [OSError('bad file'), attributes()]
        plan = self.prepare([part(), part('20', '3', r'C:\synthetic\LR 20.sym')], mode='draft')
        self.assertEqual(len(plan['skipped']), 1)
        self.assertEqual(len(plan['parts']), 1)
        self.assertEqual(plan['output_qty'], 3)

    def test_same_path_aliases_merge_counts_and_read_attributes_once(self):
        original = [part(), part('20', '3', r'c:/SYNTHETIC/lr 10.SYM')]
        before = copy.deepcopy(original)
        plan = self.prepare(original)
        self.assertEqual(len(plan['parts']), 1)
        self.assertEqual(plan['parts'][0]['qty'], '8')
        self.loader.assert_called_once()
        self.assertEqual(original, before)

    def test_empty_draft_is_blocked(self):
        plan = self.prepare([part(path='', status='missing')], mode='draft')
        self.assertTrue(plan['blocked'])
        self.assertEqual(plan['parts'], [])

    def test_draft_filename_is_marked_and_never_same_as_production(self):
        self.assertEqual(rns_release.release_filename('job.rns', 'production'), 'job.rns')
        self.assertEqual(rns_release.release_filename('job.rns', 'draft'), 'job_DRAFT.rns')
        self.assertEqual(rns_release.release_filename('job_DRAFT.rns', 'draft'), 'job_DRAFT.rns')
        self.assertEqual(rns_release.release_filename('job', 'draft'), 'job_DRAFT.rns')

    def test_report_clearly_states_omissions_and_source_rows(self):
        plan = self.prepare([part(), part('20', '3', '', 'missing')], mode='draft')
        text = rns_release.draft_report(plan, 'source.xlsx', 'group')
        self.assertIn('НЕ УТВЕРЖДЁН ДЛЯ ПРОИЗВОДСТВА', text)
        self.assertIn('20', text)
        self.assertIn('строки Excel: 12', text)
        self.assertIn('3000x1500', text)
        self.assertIn('source.xlsx', text)


if __name__ == '__main__':
    unittest.main()
