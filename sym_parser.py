import logging
import math
import os
import re
from html import unescape

ATTR_RE = re.compile(r'<Attr\b(.*?)(?:/>|>)', re.S)
NUM_RE = re.compile(r'\bnum="(\d+)"')
NAME_RE = re.compile(r'\bname="([^"]*)"')
VALUE_RE = re.compile(r'\bvalue="([^"]*)"')

ATTR_BY_NUM = {
    '13': 'language', '14': 'licence', '15': 'build',
    '16': 'geom_time', '18': 'tool_time',
    '101': 'created', '102': 'modified', '103': 'file_size',
    '107': 'extension', '110': 'inner_name',
    '108': 'title', '109': 'comments', '114': 'revision',
    '119': 'material', '120': 'thickness', '121': 'thickness_units',
    '122': 'orientation', '123': 'cycle_time', '127': 'machine',
    '132': 'mirror', '139': 'stl_id', '145': 'common_slitting',
    '146': 'strategy',
    '160': 'picking_cluster', '162': 'area', '163': 'area_holes',
    '164': 'weight', '165': 'box_x', '166': 'box_y',
    '167': 'outer_perimeter', '168': 'perimeter', '169': 'geom_units',
    '172': 'cost_last', '173': 'cost_setup', '174': 'cost_runtime',
    '175': 'cost_material', '177': 'estimate_qty',
    '178': 'estimate_x', '179': 'estimate_y', '180': 'estimate_units',
    '181': 'max_cc_group', '186': 'workflow_status',
    '200': 'cutting_length', '201': 'part_run_time', '202': 'part_weight',
    '203': 'bbox_area', '204': 'outer_part_area',
}

ATTR_BY_NAME = {
    'material': 'material', 'материал': 'material',
    'thickness': 'thickness', 'толщина': 'thickness',
    'orientation': 'orientation', 'ориентация': 'orientation',
    'strategy': 'strategy', 'стратегия': 'strategy',
    'cycle time': 'cycle_time', 'время цикла': 'cycle_time',
    'area': 'area', 'область': 'area',
    'область, включающая отверстия': 'area_holes',
    'area including holes': 'area_holes',
    'bounding box x': 'box_x', 'ограничивающий прямоугольник х': 'box_x',
    'bounding box y': 'box_y', 'ограничивающий прямоугольник y': 'box_y',
    'outer perimeter': 'outer_perimeter', 'внешний периметр': 'outer_perimeter',
    'perimeter': 'perimeter', 'периметр': 'perimeter',
    'geometry units': 'geom_units', 'геометрические единицы': 'geom_units',
    'weight': 'weight', 'вес': 'weight',
    'file name': 'inner_name', 'название': 'inner_name',
    'created': 'created', 'создан': 'created',
    'modified': 'modified', 'изменен': 'modified',
    'title': 'title', 'comments': 'comments',
    'build': 'build', 'версия': 'build',
    'machine': 'machine', 'mirror': 'mirror',
    'workflow status': 'workflow_status', 'время плана': 'workflow_status',
    'thickness units': 'thickness_units',
    'единицы измерения толщины': 'thickness_units',
}

NUMERIC = ('thickness', 'cycle_time', 'area', 'area_holes', 'weight',
           'box_x', 'box_y', 'outer_perimeter', 'perimeter',
           'estimate_x', 'estimate_y', 'file_size')

DEFAULTS = {
    'material': 'FE37', 'thickness': 1.0, 'orient': '7',
    'strategy': '', 'priority': '5',
}

PRIORITY_BY_AREA = (
    (1000000, '1'), (500000, '2'), (250000, '3'), (100000, '4'),
    (50000, '5'), (20000, '6'), (10000, '7'), (5000, '8'),
)


def read_sym_text(filepath):
    try:
        with open(filepath, 'rb') as f:
            raw = f.read()
    except Exception as e:
        logging.error("Не удалось открыть SYM %s: %s", filepath, e)
        return ''

    if raw[:4] == b'PK\x03\x04':
        try:
            import zipfile
            with zipfile.ZipFile(filepath) as z:
                for name in z.namelist():
                    if name.lower().endswith(('.sym', '.xml')):
                        return z.read(name).decode('utf-8', errors='ignore')
        except Exception as e:
            logging.warning("ZIP внутри %s не читается: %s", filepath, e)
            return ''

    for enc in ('utf-8-sig', 'utf-8', 'cp1251'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode('utf-8', errors='ignore')


def looks_like_sym(filepath):
    try:
        with open(filepath, 'rb') as f:
            head = f.read(300)
    except Exception:
        return False
    if head[:4] == b'PK\x03\x04':
        return True
    return b'RadanCompoundDocument' in head or b'RadanAttributes' in head

def _to_float(value, default=0.0):
    try:
        number = float(str(value).replace(',', '.').strip())
        return number if math.isfinite(number) else default
    except (ValueError, TypeError, OverflowError):
        return default


def geometry_unit_scale(units):
    """Return millimetres per geometry unit; never guess unknown unit codes."""
    text = str(units or '').strip().lower().replace('ё', 'е')
    text = re.sub(r'\s+', '', text)
    text = text.replace('²', '').replace('^2', '').replace('**2', '')
    if text.endswith('2') and not text.isdigit():
        text = text[:-1]
    scales = {
        '': 1.0, 'mm': 1.0, 'мм': 1.0,
        'millimeter': 1.0, 'millimeters': 1.0,
        'millimetre': 1.0, 'millimetres': 1.0,
        'миллиметр': 1.0, 'миллиметры': 1.0,
        'cm': 10.0, 'см': 10.0, 'centimeter': 10.0, 'centimetre': 10.0,
        'm': 1000.0, 'м': 1000.0, 'meter': 1000.0, 'metre': 1000.0,
        'in': 25.4, 'inch': 25.4, 'inches': 25.4, '"': 25.4,
        'дюйм': 25.4, 'дюймы': 25.4,
        'ft': 304.8, 'foot': 304.8, 'feet': 304.8,
    }
    return scales.get(text)


def _positive_finite(value):
    value = _to_float(value)
    return value if value > 0 else None


def parse_sym_attributes(filepath, defaults=None):
    data = dict(DEFAULTS)
    if defaults:
        data.update(defaults)

    raw = read_sym_text(filepath)
    if not raw:
        data['_error'] = 'файл не читается'
        return data

    head = raw.split('</RadanAttributes>')[0]
    if '<RadanAttributes' not in head:
        head = raw[:300000]

    found = {}
    localized = 'EN'
    for m in ATTR_RE.finditer(head):
        chunk = m.group(1)
        num = NUM_RE.search(chunk)
        name = NAME_RE.search(chunk)
        value = VALUE_RE.search(chunk)
        val = unescape(value.group(1)) if value else ''

        key = None
        if num and num.group(1) in ATTR_BY_NUM:
            key = ATTR_BY_NUM[num.group(1)]
        elif name:
            key = ATTR_BY_NAME.get(name.group(1).strip().lower())
        if key is None:
            continue
        if key not in found or (val and not found[key]):
            found[key] = val
        if key == 'area':
            unit = re.search(r'\bunits?="([^"]*)"', chunk)
            if unit:
                found['area_units'] = unescape(unit.group(1)).strip()
        if num and num.group(1) == '119' and name:
            low = name.group(1).strip().lower()
            if low == 'материал':
                localized = 'RU'

    data['localized'] = localized

    if 'inner_name' in found:
        data['inner_name'] = found['inner_name'].strip()
    if found.get('material'):
        data['material'] = found['material'].strip()
    if found.get('thickness'):
        data['thickness'] = _to_float(found['thickness'], 1.0)
    data['sym_orient'] = str(found.get('orientation') or '').strip()
    if found.get('orientation'):
        data['orient'] = data['sym_orient']
    if found.get('strategy'):
        data['strategy'] = found['strategy'].strip()
    if found.get('machine'):
        data['machine'] = found['machine'].strip()

    for key in NUMERIC:
        if key in found and found[key] != '':
            data[key] = _to_float(found[key])
        elif key in data and not isinstance(data[key], float):
            data[key] = _to_float(data[key])

    for key in ('created', 'modified', 'geom_time', 'tool_time',
                'title', 'comments', 'revision', 'thickness_units',
                'geom_units', 'workflow_status', 'estimate_units',
                'picking_cluster', 'mirror', 'common_slitting',
                'max_cc_group', 'build', 'extension', 'file_size',
                'cutting_length', 'part_run_time', 'part_weight',
                'bbox_area', 'outer_part_area', 'stl_id'):
        if key in found:
            data[key] = found[key].strip()

    # Attribute 162 is contour area; 163 includes holes and is not interchangeable.
    # Keep the historical area_mm2 bbox alias for old exports, while calculations
    # use selected_area_mm2. Native X/Y are converted, never sorted in-place.
    raw_x = _positive_finite(data.get('box_x'))
    raw_y = _positive_finite(data.get('box_y'))
    scale = geometry_unit_scale(data.get('geom_units'))
    data['raw_box_x'], data['raw_box_y'] = raw_x or 0.0, raw_y or 0.0
    if scale is None:
        data['_geometry_error'] = 'Неизвестные единицы геометрии: %s' % data.get('geom_units')
    fx = raw_x * scale if raw_x and scale is not None else 0.0
    fy = raw_y * scale if raw_y and scale is not None else 0.0
    if not (math.isfinite(fx) and math.isfinite(fy)):
        fx = fy = 0.0
    data['box_x'], data['box_y'] = fx, fy
    data['long_side'] = round(max(fx, fy), 2)
    data['short_side'] = round(min(fx, fy), 2)
    bbox = fx * fy
    bbox = bbox if math.isfinite(bbox) and bbox > 0 else 0.0
    data['bbox_area_mm2'] = bbox
    data['area_mm2'] = round(bbox, 2)
    contour = _positive_finite(found.get('area'))
    area_units = found.get('area_units', data.get('geom_units', ''))
    area_scale = geometry_unit_scale(area_units)
    if contour is not None and area_scale is not None:
        contour *= area_scale ** 2
        if not math.isfinite(contour) or contour <= 0:
            contour = None
    else:
        contour = None
    if 'area_units' in found:
        data['area_units'] = found['area_units']
    data['contour_area_mm2'] = contour
    data['selected_area_mm2'] = contour if contour is not None else bbox
    data['area_source'] = 'contour' if contour is not None else 'bbox'
    data['geometry_units_normalized'] = 'mm'

    # SYM orientation is a file attribute, not a geometric recommendation.
    # Priority belongs to the RNS/caller defaults; calculations are opt-in
    # through rns_logic.apply() and must not alter values during parsing.
    return data


def collect_sym_files(folder):
    out = []
    for root, dirs, files in os.walk(folder):
        dirs.sort()
        for f in sorted(files):
            path = os.path.join(root, f)
            if not os.path.isfile(path):
                continue
            if f.lower().endswith('.sym'):
                out.append(path)
            elif f.lower().endswith(('.txt', '.zip')) and looks_like_sym(path):
                out.append(path)
    return out


def scan_sym_folder(folder):
    rows = []
    for path in collect_sym_files(folder):
        attrs = parse_sym_attributes(path)
        stem = os.path.splitext(os.path.basename(path))[0]
        attrs['path'] = path
        attrs['file_name'] = os.path.basename(path)
        attrs['stem'] = stem
        rows.append(attrs)
    return rows