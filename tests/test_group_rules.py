"""Approved geometry/group rules: in-memory SYM texts, no files or folder scans."""
import builtins
import copy
import os
from pathlib import Path
import sys
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).absolute().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
import rns_logic
import sym_parser

CFG = {'orientation_mode': 'long_side', 'stretch_ratio': 5,
       'preserve_sym_orient1': True, 'priority_mode': 'group_relative'}


def parse(x=300, y=20, orient='7', area=None, holes=None, units='mm', area_units=None, defaults=None):
    attrs = [('165', x), ('166', y), ('169', units)]
    if orient is not None:
        attrs.append(('122', orient))
    if area is not None:
        attrs.append(('162', area))
    if holes is not None:
        attrs.append(('163', holes))
    text = '<RadanAttributes>'
    for number, value in attrs:
        suffix = ' units="%s"' % area_units if number == '162' and area_units else ''
        text += '<Attr num="%s" value="%s"%s/>' % (number, value, suffix)
    text += '</RadanAttributes>'
    with patch.object(sym_parser, 'read_sym_text', return_value=text):
        return sym_parser.parse_sym_attributes('__selected_in_memory__.sym', defaults)


class ParserAreaTests(unittest.TestCase):
    def test_contour_162_selected_separately_from_bbox_and_holes_163(self):
        attrs = parse(area=1234.567, holes=5999)
        self.assertEqual(attrs['area_mm2'], 6000)
        self.assertEqual(attrs['bbox_area_mm2'], 6000)
        self.assertEqual(attrs['contour_area_mm2'], 1234.567)
        self.assertEqual(attrs['selected_area_mm2'], 1234.567)
        self.assertEqual(attrs['area_source'], 'contour')
        self.assertEqual(rns_logic.geometry_from_attributes(attrs)['area'], 1234.567)

    def test_bad_or_absent_contour_falls_back_to_bbox_not_holes(self):
        for area in (None, 0, -1, 'NaN', 'inf', '-inf', 'bad'):
            with self.subTest(area=area):
                attrs = parse(area=area, holes=111)
                self.assertEqual(attrs['selected_area_mm2'], 6000)
                self.assertEqual(attrs['area_source'], 'bbox')

    def test_geometry_units_normalize_axes_and_contour_squared(self):
        for unit, factor in (('mm', 1), ('in', 25.4), ('m', 1000), ('ft', 304.8), ('cm', 10)):
            with self.subTest(unit=unit):
                attrs = parse(2, 1, area=0.5, units=unit)
                self.assertAlmostEqual(attrs['box_x'], 2 * factor)
                self.assertAlmostEqual(attrs['box_y'], factor)
                self.assertAlmostEqual(attrs['contour_area_mm2'], 0.5 * factor * factor)
                self.assertEqual(attrs['geom_units'], unit)
                self.assertEqual(attrs['geometry_units_normalized'], 'mm')

    def test_explicit_area_units_independent_from_native_axis_units(self):
        attrs = parse(300, 20, area=0.003, area_units='m²')
        self.assertAlmostEqual(attrs['selected_area_mm2'], 3000)
        self.assertEqual(attrs['box_x'], 300)

    def test_bbox_selection_keeps_full_precision_legacy_alias_can_round(self):
        attrs = parse(x=100.00001, y=20)
        self.assertEqual(attrs['area_mm2'], 2000)
        self.assertAlmostEqual(attrs['bbox_area_mm2'], 2000.0002)
        self.assertAlmostEqual(attrs['selected_area_mm2'], 2000.0002)

    def test_unknown_units_and_nonfinite_axes_are_not_guessed(self):
        for unit in ('unknown', '1', '2'):
            attrs = parse(units=unit)
            self.assertIn('_geometry_error', attrs)
            self.assertIsNone(rns_logic.geometry_from_attributes(attrs))
        for x in ('NaN', 'inf', -300, 0):
            self.assertIsNone(rns_logic.geometry_from_attributes(parse(x=x)))

    def test_parser_preserves_orientation_and_priority_without_calculating(self):
        defaults = {'priority': '2', 'orient': '1'}
        before = copy.deepcopy(defaults)
        attrs = parse(20, 300, orient='8', defaults=defaults)
        self.assertEqual(attrs['orient'], '8')
        self.assertEqual(attrs['sym_orient'], '8')
        self.assertEqual(attrs['priority'], '2')
        self.assertEqual(defaults, before)
        attrs = parse(orient=None, defaults=defaults)
        self.assertEqual(attrs['orient'], '1')
        self.assertEqual(attrs['sym_orient'], '')


class LongSideOrientationTests(unittest.TestCase):
    def test_native_axes_no_length_minimum_and_ratio_at_least_five(self):
        for x, y, expected in ((300, 20, 5), (20, 300, 6), (10, 2, 5), (2, 10, 6),
                               (100, 20, 5), (99.999, 20, 7), (20, 99.999, 7), (20, 20, 7), (30, 20, 7)):
            with self.subTest(x=x, y=y):
                geo = rns_logic.geometry_from_attributes(parse(x, y))
                self.assertEqual(rns_logic.orient_code(geo, CFG), expected)

    def test_explicit_sym_one_always_preserved_even_with_custom_rules(self):
        geo = rns_logic.geometry_from_attributes(parse(20, 300, orient='1'))
        for cfg in (CFG, dict(CFG, preserve_sym_orient1=False), {'orient_rules': [{'value': 6}]}):
            self.assertEqual(rns_logic.orient_code(geo, cfg), 1)

    def test_apply_protects_sym_attribute_not_existing_rns_or_default_one(self):
        for sym_value, expected in (('1', '1'), ('7', '5'), (None, '5')):
            attrs = parse(orient=sym_value, defaults={'orient': '1', 'priority': '3'})
            with patch.object(rns_logic.os.path, 'exists', return_value=True), \
                 patch.object(sym_parser, 'parse_sym_attributes', return_value=attrs) as load:
                result = rns_logic.apply('__selected__.sym', CFG, {'orient': '1', 'priority': '3'})
            self.assertEqual(result['orient'], expected)
            self.assertEqual(result['priority'], '3')
            load.assert_called_once_with('__selected__.sym', {})

    def test_old_absolute_rules_do_not_override_new_automatic_mode(self):
        cfg = dict(CFG, orient_rules=[{'enabled': True, 'value': 2}], prio_rules=[{'enabled': True, 'value': 9}])
        geo = rns_logic.geometry_from_attributes(parse())
        self.assertEqual(rns_logic.orient_code(geo, cfg), 5)
        self.assertEqual(rns_logic.priority_code(geo, cfg), 5)
        self.assertEqual(rns_logic.orient_code(geo, {'orient_rules': [{'enabled': True, 'value': 2}]}), 2)

    def test_validation_has_different_orient_and_priority_sets(self):
        for value in (1, 2, 3, 5, 6, 7, 8):
            self.assertTrue(rns_logic.valid_orient(value))
        for value in (0, 4, 9, 10, 'NaN', '6.1', True, False):
            self.assertFalse(rns_logic.valid_orient(value))
        for value in range(1, 10):
            self.assertTrue(rns_logic.valid_priority(value))
        for value in (0, 10, 'NaN', '4.5', True, False):
            self.assertFalse(rns_logic.valid_priority(value))

    def test_disabled_apply_does_no_io(self):
        forbidden = Mock(side_effect=AssertionError('unexpected IO'))
        base = {'orient': '1', 'priority': '9'}
        with patch.object(rns_logic, 'geometry', forbidden), patch.object(builtins, 'open', forbidden):
            result = rns_logic.apply('__unused__.sym', dict(CFG, prio_enabled=False, orient_enabled=False), base)
        self.assertEqual(result, base)
        self.assertIsNot(result, base)
        forbidden.assert_not_called()


class GroupPriorityTests(unittest.TestCase):
    def test_nine_levels_largest_one_smallest_nine(self):
        attrs = [{'area': 100 + step * 100, 'qty': 9 - step} for step in range(9)]
        assigned = rns_logic.assign_group_priorities(attrs, CFG)
        self.assertEqual([a['priority'] for a in assigned], [str(i) for i in range(9, 0, -1)])
        self.assertTrue(all('priority' not in a for a in attrs))

    def test_half_up_not_bankers_rounding(self):
        attrs = [{'area': 1}, {'area': 9}, {'area': 8.5}, {'area': 5.5}]
        self.assertEqual([a['priority'] for a in rns_logic.assign_group_priorities(
            attrs, {'priority_distribution': 'linear'})], ['9', '1', '2', '5'])

    def test_equal_or_single_area_priority_five_and_equal_ties_equal(self):
        for attrs in ([{'area': 17}], [{'area': 17}, {'area': 17}]):
            self.assertTrue(all(a['priority'] == '5' for a in rns_logic.assign_group_priorities(attrs)))
        attrs = [{'area': 1}, {'area': 10}, {'area': 5}, {'area': 5}]
        assigned = rns_logic.assign_group_priorities(attrs)
        self.assertEqual(assigned[2]['priority'], assigned[3]['priority'])

    def test_contour_preferred_and_mock_dimensions_fallback(self):
        assigned = rns_logic.assign_group_priorities([
            {'selected_area_mm2': 100, 'bbox_area_mm2': 1000}, {'long_side': 20, 'short_side': 10}])
        self.assertEqual([a['priority'] for a in assigned], ['9', '1'])

    def test_no_quantity_multiplication_no_io_and_no_shared_nested_state(self):
        attrs = [{'area': 100, 'qty': 1, '_geometry': {'area': 100}}, {'area': 1, 'qty': 999}]
        before, cfg_before = copy.deepcopy(attrs), copy.deepcopy(CFG)
        forbidden = Mock(side_effect=AssertionError('unexpected IO'))
        with patch.object(builtins, 'open', forbidden), patch.object(os, 'stat', forbidden), patch.object(os, 'scandir', forbidden):
            assigned = rns_logic.assign_group_priorities(attrs, CFG)
        self.assertEqual([a['priority'] for a in assigned], ['1', '9'])
        assigned[0]['_geometry']['area'] = -1
        self.assertEqual(attrs, before)
        self.assertEqual(CFG, cfg_before)
        forbidden.assert_not_called()

    def test_invalid_member_blocks_whole_group_not_partial_ranking(self):
        for area in (0, -1, 'NaN', 'inf', None, True, False):
            with self.subTest(area=area), self.assertRaises(ValueError):
                rns_logic.assign_group_priorities([{'area': 100}, {'area': area}])

    def test_disabled_priority_keeps_values_without_validating_or_io(self):
        attrs = [{'priority': '8'}, {'priority': '3'}]
        assigned = rns_logic.assign_group_priorities(attrs, {'prio_enabled': False})
        self.assertEqual(assigned, attrs)
        self.assertIsNot(assigned[0], attrs[0])
        self.assertEqual(rns_logic.assign_group_priorities([]), [])

    def test_preview_preserves_axes_metadata_and_ranks_each_full_group(self):
        items = [{'box_x': 300, 'box_y': 20, 'area': 100, 'orient': 5, 'priority': 1, 'group': 'A'},
                 {'box_x': 20, 'box_y': 300, 'area': 10, 'orient': 6, 'priority': 9, 'group': 'A'},
                 {'box_x': 300, 'box_y': 20, 'area': 1000, 'orient': 5, 'priority': 5, 'group': 'B'}]
        before = copy.deepcopy(items)
        preview = rns_logic.build_preview(CFG, items)
        self.assertEqual([r['orient'] for r in preview], [5, 6, 5])
        self.assertEqual([r['priority'] for r in preview], [1, 9, 5])
        self.assertEqual(preview[1]['box_x'], 20)
        self.assertEqual([r['group'] for r in preview], ['A', 'A', 'B'])
        self.assertEqual(rns_logic.build_preview(CFG, items, max_rows=1)[0]['priority'], 1)
        self.assertEqual(rns_logic.score(CFG, items), (3, 3, 3, 3))
        self.assertEqual(items, before)

    def test_score_compares_priorities_and_legacy_tuples_claim_no_priority_accuracy(self):
        items = [{'box_x': 300, 'box_y': 20, 'area': 100, 'orient': 5, 'priority': 9},
                 {'box_x': 20, 'box_y': 300, 'area': 10, 'orient': 6, 'priority': 9}]
        self.assertEqual(rns_logic.score(CFG, items), (2, 2, 1, 2))
        self.assertEqual(rns_logic.score({}, [(300, 20, 6000, 5)])[2:], (0, 0))
        self.assertEqual(rns_logic.check_coverage(CFG, items), (2, 0))

    def test_preview_does_not_rank_a_filtered_partial_subgroup(self):
        items = [{'box_x': 300, 'box_y': 20, 'area': 100, 'group': 'A'},
                 {'box_x': 0, 'box_y': 0, 'area': None, 'group': 'A'},
                 {'box_x': 20, 'box_y': 300, 'area': 10, 'group': 'A'}]
        preview = rns_logic.build_preview(CFG, items)
        self.assertEqual(len(preview), 3)
        self.assertTrue(all(row['priority'] is None and row.get('error') for row in preview))
        self.assertEqual(rns_logic.check_coverage(CFG, items), (3, 1))

    def test_new_dict_suggestions_accept_native_six_and_retain_group_scope(self):
        items = [{'box_x': 20, 'box_y': 300, 'area': 100, 'orient': 6, 'group': 'A'},
                 {'box_x': 300, 'box_y': 20, 'area': 200, 'orient': 5, 'group': 'B'}]
        self.assertEqual(rns_logic.suggest_orient_rules(items)[0]['value'], 5)
        self.assertEqual({r['group'] for r in rns_logic.suggest_prio_rules(items)}, {'A', 'B'})


if __name__ == '__main__':
    unittest.main()
