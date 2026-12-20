"""Opt-in native-axis orientation and per-RNS-group priority calculations.

Parsing remains conservative. Group ranking is a pure, separate batch operation;
no rule helper scans folders or reads persisted configuration.
"""
import copy
import math
import os
from collections.abc import Mapping
from decimal import Decimal, ROUND_HALF_UP

import sym_parser


SHEET_AREA = 2500.0 * 1250.0
ORIENT_CODES = frozenset((1, 2, 3, 5, 6, 7, 8))
ORIENT_ANGLES = {1: '0°', 2: '90°', 3: '0° / 90°', 5: '0° / 180°',
                 6: '90° / 270°', 7: '0° / 90° / 180° / 270°', 8: 'любой угол'}

# Compatibility defaults for callers which explicitly use the legacy rule API.
DEFAULT_ORIENT_RULES = [
    {"enabled": True, "long_min": 200, "long_max": 0, "short_min": 0, "short_max": 0,
     "ratio_min": 5.3, "ratio_max": 0, "color": "", "value": 5, "note": "длинная вдоль X"},
    {"enabled": True, "long_min": 0, "long_max": 0, "short_min": 0, "short_max": 0,
     "ratio_min": 0, "ratio_max": 0, "color": "", "value": 7, "note": "по умолчанию"},
]
DEFAULT_PRIO_RULES = [
    {"enabled": True, "area_min": 0, "area_max": 5000, "value": 1},
    {"enabled": True, "area_min": 5000, "area_max": 25000, "value": 3},
    {"enabled": True, "area_min": 25000, "area_max": 80000, "value": 5},
    {"enabled": True, "area_min": 80000, "area_max": 200000, "value": 7},
    {"enabled": True, "area_min": 200000, "area_max": 0, "value": 9},
]
DEFAULT_FORMS = [
    {"enabled": True, "align": "long_x", "long_min": 1, "long_max": 0,
     "short_min": 1, "short_max": 0, "ratio_min": 1, "ratio_max": 0, "orient": 5},
]
DEFAULTS = {
    "orient_enabled": True, "prio_enabled": True, "forms_enabled": True,
    "prio_reverse": False, "orient_default": 7, "prio_default": 5,
    "orient_rules": list(DEFAULT_ORIENT_RULES), "prio_rules": list(DEFAULT_PRIO_RULES),
    "forms_rules": list(DEFAULT_FORMS),
}


def _params(cfg):
    cfg = cfg if isinstance(cfg, Mapping) else {}
    return {key: cfg.get(key, val) for key, val in DEFAULTS.items()}


def _num(val, default=0):
    try:
        if val is None or val == "":
            return default
        number = float(str(val).replace(",", ".")) if not isinstance(val, bool) else float(val)
        return number if math.isfinite(number) else default
    except (ValueError, TypeError, OverflowError):
        return default


def _positive(value):
    if isinstance(value, bool):
        return None
    number = _num(value)
    return number if number > 0 else None


def _mode(cfg, key):
    return str((cfg or {}).get(key) or '').strip().lower()


def valid_orient(value):
    if isinstance(value, bool):
        return False
    number = _num(value, -1)
    return number in ORIENT_CODES


def valid_priority(value):
    if isinstance(value, bool):
        return False
    number = _num(value, -1)
    return number.is_integer() and 1 <= number <= 9 if isinstance(number, float) else 1 <= number <= 9


def selected_area(attributes):
    """Select a positive finite area in mm² from parsed attributes or mock records."""
    if not isinstance(attributes, Mapping):
        return None
    for key in ('selected_area_mm2', 'contour_area_mm2'):
        area = _positive(attributes.get(key))
        if area is not None:
            return area
    geo = attributes.get('_geometry')
    if isinstance(geo, Mapping):
        area = _positive(geo.get('area'))
        if area is not None:
            return area
    # Generic preview records already express area in mm². Parser records have
    # explicit normalized fields: never reinterpret their raw Attr162 as mm².
    if 'selected_area_mm2' not in attributes and 'contour_area_mm2' not in attributes:
        area = _positive(attributes.get('area'))
        if area is not None:
            return area
    for key in ('bbox_area_mm2', 'area_mm2'):
        area = _positive(attributes.get(key))
        if area is not None:
            return area
    x, y = _positive(attributes.get('box_x')), _positive(attributes.get('box_y'))
    if x and y and math.isfinite(x * y):
        return x * y
    long_side = _positive(attributes.get('long_side', attributes.get('long')))
    short_side = _positive(attributes.get('short_side', attributes.get('short')))
    return long_side * short_side if long_side and short_side and math.isfinite(long_side * short_side) else None


def geometry_from_attributes(data):
    """Pure normalization; preserve native X/Y and explicit SYM orientation."""
    if not isinstance(data, Mapping) or data.get('_error') or data.get('_geometry_error'):
        return None
    x, y = _num(data.get('box_x')), _num(data.get('box_y'))
    long_side = _positive(data.get('long_side', data.get('long')))
    short_side = _positive(data.get('short_side', data.get('short')))
    if long_side is None or short_side is None:
        if x <= 0 or y <= 0:
            return None
        long_side, short_side = max(x, y), min(x, y)
    long_side, short_side = max(long_side, short_side), min(long_side, short_side)
    area = selected_area(data)
    if area is None:
        return None
    color = str(data.get('color') or data.get('material') or '').strip()
    native_ratio = max(x, y) / min(x, y) if x > 0 and y > 0 else long_side / short_side
    return {'box_x': x, 'box_y': y, 'long': long_side, 'short': short_side,
            'area': area, 'ratio': native_ratio, 'fill': area / SHEET_AREA * 100.0,
            'color': color, 'material': color, 'area_source': data.get('area_source', 'bbox'),
            'sym_orient': str(data.get('sym_orient') or '').strip(), 'group': data.get('group')}


def geometry(sym_path):
    if not sym_path or not os.path.exists(sym_path):
        return None
    try:
        return geometry_from_attributes(sym_parser.parse_sym_attributes(sym_path, {}))
    except Exception:
        return None


def _in_range(value, lo, hi):
    lo, hi = _num(lo), _num(hi)
    return not ((lo > 0 and value < lo) or (hi > 0 and value > hi))


def _rule_matches_form(rule, geo):
    return (bool(_num(rule.get('enabled'), 1))
            and _in_range(geo['long'], rule.get('long_min'), rule.get('long_max'))
            and _in_range(geo['short'], rule.get('short_min'), rule.get('short_max'))
            and _in_range(geo['ratio'], rule.get('ratio_min'), rule.get('ratio_max')))


def _rule_matches_orient(rule, geo):
    if not _rule_matches_form(rule, geo):
        return False
    color = str(rule.get('color') or '').strip().lower()
    return not color or color in geo.get('color', '').lower()


def _rule_matches_prio(rule, geo):
    return bool(_num(rule.get('enabled'), 1)) and _in_range(geo['area'], rule.get('area_min'), rule.get('area_max'))


def _first_match(rules, geo, matcher):
    for rule in rules or []:
        try:
            if matcher(rule, geo):
                return rule
        except (AttributeError, TypeError, KeyError):
            continue
    return None


def _native_orient(code, rule, geo):
    if code not in (5, 6):
        return code
    x, y = _num(geo.get('box_x')), _num(geo.get('box_y'))
    if x <= 0 or y <= 0 or x == y:
        return code
    align = str(rule.get('align') or 'long_x').lower()
    if align in ('long_x', 'long'):
        swap_axes = x < y
    elif align == 'short_x':
        swap_axes = x > y
    else:
        return code
    return 11 - code if swap_axes else code


def orient_code(geo, cfg):
    # Only an explicit attribute read from SYM is protected, never caller/RNS defaults.
    if geo and str(geo.get('sym_orient') or '').strip() == '1':
        return 1
    if _mode(cfg, 'orientation_mode') == 'long_side':
        if not geo:
            return 7
        x, y = _num(geo.get('box_x')), _num(geo.get('box_y'))
        ratio = max(x, y) / min(x, y) if x > 0 and y > 0 else 0.0
        threshold = _positive((cfg or {}).get('stretch_ratio')) or 5.0
        if x <= 0 or y <= 0 or x == y or ratio < threshold:
            return 7
        return 5 if x > y else 6
    p = _params(cfg)
    if not geo:
        return int(_num(p['orient_default'], 7))
    rule = _first_match(p['orient_rules'], geo, _rule_matches_orient)
    if rule is None and p.get('forms_enabled', True):
        rule = _first_match(p['forms_rules'], geo, _rule_matches_form)
    if rule is None:
        return int(_num(p['orient_default'], 7))
    return _native_orient(int(_num(rule.get('value'), _num(rule.get('orient'), 7))), rule, geo)


def priority_code(geo, cfg, area=None):
    p = _params(cfg)
    if _mode(cfg, 'priority_mode') == 'group_relative':
        # A single-part API cannot infer the other members of its RNS group.
        return int(_num(p['prio_default'], 5))
    if not geo:
        return int(_num(p['prio_default'], 5))
    if area is not None:
        geo = dict(geo, area=area)
    rule = _first_match(p['prio_rules'], geo, _rule_matches_prio)
    if rule is None:
        return int(_num(p['prio_default'], 5))
    code = int(_num(rule.get('value'), _num(p['prio_default'], 5)))
    return 10 - code if p.get('prio_reverse', False) and 1 <= code <= 9 else code


def _relative_priority(area, low, high):
    if high == low:
        return '5'
    # Half-up is the stated nearestRound, not Python's banker's round at .5.
    area, low, high = Decimal(str(area)), Decimal(str(low)), Decimal(str(high))
    value = (Decimal(8) * (high - area) / (high - low)).quantize(Decimal(1), rounding=ROUND_HALF_UP)
    return str(max(1, min(9, 1 + int(value))))


def assign_group_priorities(attributes, cfg=None):
    """Return NEW dicts for ONE complete subgroup: largest=1, smallest=9.

    Rank distribution is the default: an outlier must not push every smaller
    part to 9. Equal areas (to the displayed 0.01 mm² precision) share a rank.
    The old area-linear distribution remains an explicit advanced option.
    Quantity and view filters never change the complete subgroup calculation.
    """
    output = [copy.deepcopy(dict(item)) for item in attributes]
    if not (cfg or {}).get('prio_enabled', True) or not output:
        return output
    areas = [selected_area(item) for item in output]
    if any(area is None for area in areas):
        bad = [str(i + 1) for i, area in enumerate(areas) if area is None]
        raise ValueError('Не определена положительная конечная площадь позиций: ' + ', '.join(bad))
    distribution = str((cfg or {}).get('priority_distribution') or 'rank').strip().lower()
    if distribution not in ('rank', 'linear'):
        raise ValueError('Неизвестное распределение приоритетов: ' + distribution)
    if distribution == 'linear':
        low, high = min(areas), max(areas)
        priorities = [_relative_priority(area, low, high) for area in areas]
    else:
        keys = [round(area, 2) for area in areas]
        levels = sorted(set(keys), reverse=True)
        ranks = {area: index for index, area in enumerate(levels)}
        priorities = ['5' if len(levels) == 1 else str(1 + int(
            (Decimal(8) * Decimal(ranks[area]) / Decimal(len(levels) - 1)).quantize(
                Decimal(1), rounding=ROUND_HALF_UP))) for area in keys]
    for item, priority in zip(output, priorities):
        item['priority'] = priority
    return output


def calc_orient(geo, cfg):
    return str(orient_code(geo, cfg))


def calc_priority(geo, cfg):
    return str(priority_code(geo, cfg))


def apply(sym_path, cfg, base=None):
    result = dict(base or {})
    p = _params(cfg)
    if not p.get('prio_enabled', True) and not p.get('orient_enabled', True):
        return result
    geo = geometry(sym_path)
    if not geo:
        return result
    if p.get('prio_enabled', True) and _mode(cfg, 'priority_mode') != 'group_relative':
        result['priority'] = calc_priority(geo, cfg)
    if p.get('orient_enabled', True):
        result['orient'] = calc_orient(geo, cfg)
    result['_geometry'] = geo
    return result


def describe(sym_path, cfg):
    geo = geometry(sym_path)
    if not geo:
        return 'геометрия не прочитана'
    priority = 'после расчёта всей подгруппы' if _mode(cfg, 'priority_mode') == 'group_relative' else calc_priority(geo, cfg)
    return '%.0f × %.0f мм (X/Y), площадь %.2f мм² (%s), отношение %.2f → приоритет %s, ориентация %s' % (
        geo['box_x'], geo['box_y'], geo['area'], geo['area_source'], geo['ratio'], priority, calc_orient(geo, cfg))


def _preview_records(items):
    records = []
    for item in items:
        if isinstance(item, Mapping):
            record = copy.deepcopy(dict(item))
            record['_real_orient'] = item.get('orient', item.get('real'))
            record['_real_priority'] = item.get('priority', item.get('real_priority'))
        else:
            try:
                long_side, short_side, area, orient = item
            except (TypeError, ValueError):
                continue
            record = {'long_side': long_side, 'short_side': short_side, 'area': area,
                      '_real_orient': orient, '_real_priority': None}
        geo = geometry_from_attributes(record)
        if geo is not None or isinstance(item, Mapping):
            record['_preview_geometry'] = geo
            if geo is None:
                record['_preview_error'] = 'Не прочитаны положительные конечные габариты/площадь.'
            records.append(record)
    return records


def _group_key(group):
    if isinstance(group, Mapping):
        return tuple(sorted((str(key), _group_key(value)) for key, value in group.items()))
    if isinstance(group, (tuple, list)):
        return tuple(_group_key(value) for value in group)
    return (type(group).__name__, str(group))


def _preview_priorities(cfg, records):
    if _mode(cfg, 'priority_mode') != 'group_relative':
        return [priority_code(record['_preview_geometry'], cfg) if record['_preview_geometry'] else None for record in records]
    groups, values = {}, [None] * len(records)
    for i, record in enumerate(records):
        groups.setdefault(_group_key(record.get('group')), []).append(i)
    for indices in groups.values():
        batch = [dict(records[i], _geometry=records[i]['_preview_geometry']) for i in indices]
        try:
            assigned = assign_group_priorities(batch, cfg)
        except ValueError as error:
            for i in indices:
                records[i]['_preview_error'] = str(error)
            continue
        for i, result in zip(indices, assigned):
            value = result.get('priority')
            values[i] = int(_num(value, 5)) if value is not None else None
    return values


def build_preview(cfg, items, max_rows=200):
    records = _preview_records(items)
    priorities = _preview_priorities(cfg, records)
    output = []
    for record, priority in zip(records, priorities):
        geo = record['_preview_geometry']
        row = {key: value for key, value in record.items() if not key.startswith('_')}
        if geo is not None:
            row.update(long=geo['long'], short=geo['short'], area=geo['area'], ratio=geo['ratio'],
                       box_x=geo['box_x'], box_y=geo['box_y'], orient=orient_code(geo, cfg))
        else:
            row.update(area=selected_area(record), orient=None)
        row.update(priority=priority, real=record['_real_orient'], real_priority=record['_real_priority'])
        if record.get('_preview_error'):
            row['error'] = record['_preview_error']
        output.append(row)
    # Rank against the complete subgroup before limiting the display.
    return output[:max(0, int(max_rows))]


def check_coverage(cfg, items):
    records = _preview_records(items)
    if _mode(cfg, 'priority_mode') == 'group_relative':
        return len(records), sum(record['_preview_geometry'] is None for record in records)
    p = _params(cfg)
    return len(records), sum(record['_preview_geometry'] is None or _first_match(
        p['prio_rules'], record['_preview_geometry'], _rule_matches_prio) is None for record in records)


def score(cfg, items):
    rows = build_preview(cfg, items, max_rows=2147483647)
    ok_o = tot_o = ok_p = tot_p = 0
    for row in rows:
        real_o, real_p = row.get('real'), row.get('real_priority')
        if real_o is not None and str(real_o).strip() and _num(real_o) != 0:
            tot_o += 1
            ok_o += _num(real_o, -1) == row['orient']
        if (cfg or {}).get('prio_enabled', True) and real_p is not None and str(real_p).strip() and valid_priority(real_p) and row['priority'] is not None:
            tot_p += 1
            ok_p += _num(real_p, -1) == row['priority']
    return ok_o, tot_o, ok_p, tot_p


def suggest_orient_rules(items, cfg=None):
    records = _preview_records(items)
    elongated = []
    for record in records:
        geo, real = record['_preview_geometry'], _num(record['_real_orient'])
        if geo is not None and (real == 5 or (real == 6 and geo['box_y'] > geo['box_x'] > 0)):
            elongated.append(geo)
    rules = []
    if elongated:
        rules.append({'enabled': True, 'align': 'long_x',
                      'long_min': int(round(min(g['long'] for g in elongated))), 'long_max': 0,
                      'short_min': 0, 'short_max': 0,
                      'ratio_min': round(min(g['ratio'] for g in elongated), 2), 'ratio_max': 0,
                      'color': '', 'value': 5, 'note': 'по %d деталям Orient=5/6 с нативными осями' % len(elongated)})
    rules.append({'enabled': True, 'align': 'long_x', 'long_min': 0, 'long_max': 0,
                  'short_min': 0, 'short_max': 0, 'ratio_min': 0, 'ratio_max': 0,
                  'color': '', 'value': 7, 'note': 'по умолчанию'})
    return rules


def suggest_prio_rules(items, reverse=False, steps=5, cfg=None):
    records = _preview_records(items)
    if not records:
        return copy.deepcopy(DEFAULT_PRIO_RULES)
    groups = {}
    for record in records:
        groups.setdefault(_group_key(record.get('group')), []).append(record)
    rules = []
    steps = max(1, int(steps))
    codes = [1, 3, 5, 7, 9] if not reverse else [9, 7, 5, 3, 1]
    for records_in_group in groups.values():
        areas = [selected_area(record) for record in records_in_group]
        if any(area is None for area in areas):
            raise ValueError('Нельзя подбирать правила по неполному составу подгруппы: есть позиция без площади.')
        areas.sort()
        lo, hi = areas[0], areas[-1]
        if hi <= lo:
            generated = [{'enabled': True, 'area_min': 0, 'area_max': 0, 'value': 5}]
        else:
            span = (hi - lo) / float(steps)
            generated = [{'enabled': True, 'area_min': int(round(lo + span * i)),
                          'area_max': 0 if i == steps - 1 else int(round(lo + span * (i + 1))),
                          'value': codes[i % len(codes)]} for i in range(steps)]
        if len(groups) > 1:
            for rule in generated:
                rule['group'] = copy.deepcopy(records_in_group[0].get('group'))
        rules.extend(generated)
    return rules


UNSAFE_DIR_NAMES = ('backup', '_backup', '.git', '__pycache__', 'node_modules')


def safe_walk(root, max_depth=6, max_entries=60000, skip_dirs=UNSAFE_DIR_NAMES):
    if not root or not os.path.isdir(root):
        return
    seen = [0]
    base_depth = root.rstrip('\\/').count(os.sep)
    root_is_unc = root.startswith('\\\\')
    try:
        for cur, dirs, files in os.walk(root):
            depth = cur.rstrip('\\/').count(os.sep) - base_depth
            if max_depth and depth >= max_depth:
                dirs[:] = []
            dirs[:] = [d for d in dirs if not any(s in d.lower() for s in skip_dirs)
                       and not (root_is_unc and d.startswith('$'))]
            seen[0] += len(files)
            if seen[0] > max_entries:
                return
            yield cur, dirs, files
    except (OSError, IOError):
        return
