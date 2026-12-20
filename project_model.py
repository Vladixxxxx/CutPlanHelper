"""Pure project/group model shared by the corrected list, RNS and verification.

No SYM contents, global memory or user files are read by these helpers.
"""
import copy
import hashlib
import json
import math
import ntpath
import re
import uuid

import naming
import quantity_validation


def part_identity(value):
    """Canonical drawing plus notice, including Radan's _notice_ spelling."""
    text = naming.normalize_designation_letters(ntpath.basename(str(value or '').strip()).strip())
    text = re.sub(r'\.(?:sym|txt)$', '', text, flags=re.I)
    text = re.sub(r'^(?:LR|LS|ЛС)[-_\s]*', '', text, flags=re.I).strip()
    extra = ''
    match = re.match(r'^(.*?)\s*[\(\[]\s*([^\)\]]+)\s*[\)\]]\s*$', text)
    if not match:
        match = re.match(r'^(.*?)\s*_([^_]+)_\s*$', text)
    if match:
        text, extra = match.groups()
    code = re.sub(r'\s+', '', text).replace(',', '.').upper()
    extra = re.sub(r'\s+', '', extra).upper()
    return code + '|' + extra


def drawing_code(value):
    text = part_identity(value).split('|', 1)[0]
    match = re.search(r'\d[\d.\-]*\d|\d', text)
    return match.group(0).strip('.-') if match else text


def positive_number(value, label='Размер'):
    if isinstance(value, bool):
        raise ValueError('%s должен быть положительным числом.' % label)
    try:
        result = float(str(value).strip().replace(',', '.'))
    except (ValueError, TypeError):
        raise ValueError('%s должен быть положительным числом.' % label)
    if not math.isfinite(result) or result <= 0:
        raise ValueError('%s должен быть положительным конечным числом.' % label)
    return int(result) if result.is_integer() else result


def size_text(x, y):
    return '%sx%s' % (format(float(x), '.12g'), format(float(y), '.12g'))


def material_metadata(text):
    """Compatibility entry point using the single material vocabulary."""
    from material_rules import material_metadata as read_material
    return read_material(text)


def enrich_info(material, original=None, tti=False, film=None, order=1):
    info = dict(original or naming.parse_material_row(material, tti))
    extra = material_metadata(material)
    possible = bool(extra.get('film_possible'))
    info.update(material_text=str(material or ''), material_order=int(order),
                tti=bool(tti), film_possible=possible,
                film=(possible and not tti) if film is None else bool(film),
                mirror=bool(extra.get('mirror')), china=bool(extra.get('china')))
    # The processing family must not turn 321/316/aluminium into a generic 304.
    family = extra.get('family')
    if family and family != 'other':
        info['family'] = family
    info.setdefault('thick', '0')
    code_thick = naming.normalize_thick(info['thick'])
    code_family = info.get('family') or naming.detect_family(material)
    info.setdefault('family', code_family)
    info['folder_code'] = code_thick + naming.FAMILY_FOLDER_SUFFIX.get(code_family, '')
    info['rns_code'] = (code_thick + naming.FAMILY_RNS_SUFFIX.get(code_family, '')
                        + ('-nofoil' if info['tti'] else ''))
    info.setdefault('sheet_size_found', False)
    info.setdefault('sheet_size_text', '')
    return info


def group_caption(info):
    return '%s | %s | %s | %s' % (
        info.get('material_text') or 'Неизвестный материал',
        info.get('sheet_size_text') or 'формат не определён',
        'С ПЛЁНКОЙ' if info.get('film') else 'БЕЗ ПЛЁНКИ',
        'С ТТИ' if info.get('tti') else 'БЕЗ ТТИ')


def group_id(caption):
    return 'g-' + hashlib.sha256(str(caption).encode('utf-8')).hexdigest()[:20]


def ensure_project_groups(groups, meta):
    """Enrich/rekey in place; preserve item and quantity-source references."""
    meta.setdefault('group_info', {})
    meta.setdefault('rns_names', {})
    meta.setdefault('rns_name_state', {})
    orders = {}
    new_groups, new_info, new_names, new_name_state = {}, {}, {}, {}
    for old_key, items in list(groups.items()):
        stored = meta['group_info'].get(old_key) or {}
        if meta.get('normalized') and stored.get('material_text'):
            info = dict(stored)
            key = old_key
        else:
            material = stored.get('material_text') or old_key.partition('|')[0].strip()
            marker = old_key.partition('|')[2].strip().casefold()
            tti = bool(stored.get('tti', 'тти' in marker and 'без' not in marker))
            order_key = (stored.get('material_row'), material)
            if order_key not in orders:
                orders[order_key] = len(orders) + 1
            info = enrich_info(material, stored, tti, order=orders[order_key])
            key = group_caption(info)
        info.setdefault('group_id', group_id(key))
        new_groups.setdefault(key, []).extend(items)
        new_info[key] = info
        if old_key in meta['rns_names']:
            new_names[key] = meta['rns_names'][old_key]
        if old_key in meta['rns_name_state']:
            new_name_state[key] = copy.deepcopy(meta['rns_name_state'][old_key])
        for item in items:
            item['group_key'] = key
            item.setdefault('excel_name', item.get('part_name') or '')
            item.setdefault('row_id', 'p-' + uuid.uuid4().hex)
            item.setdefault('original_lr', item['excel_name'])
    groups.clear()
    groups.update(new_groups)
    meta['group_info'] = new_info
    meta['rns_names'] = new_names
    meta['rns_name_state'] = new_name_state
    meta['normalized'] = True
    return groups


RNS_MATERIAL_SUFFIXES = {
    'fe37': '', 'n304': 'n', 'n316': 'n316', 'n321': 'n321',
    'zerk': 'n-ZERK', 'al': 'al', 'zn': 'zn', 'sn': 'sn', 'cu': 'cu',
}


def rns_sheet_dimensions(info):
    """Return only an explicitly known size; parser fallback values are not facts."""
    if not info.get('sheet_size_found') or info.get('sheet_size_status') in ('missing', 'ambiguous'):
        return None
    try:
        x = positive_number(info.get('sheet_x'), 'Сторона X листа')
        y = positive_number(info.get('sheet_y'), 'Сторона Y листа')
    except ValueError:
        match = re.fullmatch(r'\s*(\d+(?:[.,]\d+)?)\s*[xх×*]\s*(\d+(?:[.,]\d+)?)\s*',
                             str(info.get('sheet_size_text') or ''), re.I)
        if not match:
            return None
        x, y = (positive_number(value) for value in match.groups())
    return max(x, y), min(x, y)


def rns_material_code(info):
    return naming.normalize_thick(info.get('thick')) + RNS_MATERIAL_SUFFIXES.get(info.get('family'), '')


def default_rns_name(project_name, info):
    """Shop naming: standard size is implicit, only TTI adds the nofoil suffix."""
    project = str(project_name or '').strip()
    code = rns_material_code(info) + ('-nofoil' if info.get('tti') else '')
    dimensions = rns_sheet_dimensions(info)
    if dimensions is not None and dimensions != (2500, 1250):
        return '%s-%s-%s.rns' % (project, size_text(*dimensions), code)
    return '%s -%s.rns' % (project, code)


def validate_rns_name(value):
    text = str(value or '').strip()
    if not text or ntpath.basename(text) != text or re.search(r'[<>:"/\\|?*\x00-\x1f]', text):
        raise ValueError('Укажите допустимое имя RNS без пути и запрещённых символов.')
    if not text.lower().endswith('.rns'):
        text += '.rns'
    stem = ntpath.splitext(text)[0]
    if stem.endswith(('.', ' ')) or re.match(r'^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)', stem, re.I):
        raise ValueError('Это имя нельзя использовать для файла Windows.')
    if len(text) > 220:
        raise ValueError('Имя RNS слишком длинное.')
    return text


RNS_NAMING_VERSION = 2


def make_rns_name_state(name, source='auto'):
    if source == 'manual':
        return {'source': 'manual'}
    if source != 'auto':
        raise ValueError('Неизвестный источник имени RNS.')
    return {'source': 'auto', 'generated_name': name, 'version': RNS_NAMING_VERSION}


def legacy_default_rns_name(project_name, info):
    """Old generator, ONLY for recognizing stored defaults during migration."""
    code = str(info.get('thick') or '0') + RNS_MATERIAL_SUFFIXES.get(info.get('family'), '')
    return '%s -%s -%s -%s -%s.rns' % (
        project_name, code, info.get('sheet_size_text') or 'SIZE-UNKNOWN',
        'TTI' if info.get('tti') else 'noTTI', 'foil' if info.get('film') else 'nofoil')


def _is_generated_rns_name(name, default):
    """Exact template or the numeric collision suffix produced by our generator."""
    actual, expected = ntpath.normcase(str(name or '')), ntpath.normcase(default)
    if actual == expected:
        return True
    stem, extension = ntpath.splitext(expected)
    return bool(re.fullmatch(re.escape(stem) + r'-(?:[2-9]|[1-9]\d+)' + re.escape(extension), actual))


def ensure_rns_names(groups, meta, project_name):
    names = meta.setdefault('rns_names', {})
    states = meta.setdefault('rns_name_state', {})
    pending, occupied = [], set()
    for key in groups:
        name = names.get(key)
        state = states.get(key)
        state = state if isinstance(state, dict) else {}
        if not name:
            pending.append((key, ''))
            continue
        # Explicit manual selection always wins, even if it looks like an old default.
        # A changed name with an unchanged auto snapshot is also a manual override.
        manual = bool(state and state.get('source') != 'auto')
        manual = manual or bool(state.get('generated_name') and name != state['generated_name'])
        old_default = legacy_default_rns_name(project_name, meta['group_info'][key])
        if not manual and _is_generated_rns_name(name, old_default):
            pending.append((key, name))
            continue
        if manual:
            states[key] = make_rns_name_state(name, 'manual')
        elif state.get('source') == 'auto' or _is_generated_rns_name(
                name, default_rns_name(project_name, meta['group_info'][key])):
            states[key] = make_rns_name_state(name, 'auto')
        else:
            states[key] = make_rns_name_state(name, 'manual')
        occupied.add(ntpath.normcase(name))
    # Reserve every preserved name first; migration must never take a manual name.
    for key, previous in pending:
        wanted = default_rns_name(project_name, meta['group_info'][key])
        name, index = wanted, 2
        while ntpath.normcase(name) in occupied:
            name = ntpath.splitext(wanted)[0] + '-%d.rns' % index
            index += 1
        names[key] = name
        states[key] = make_rns_name_state(name, 'auto')
        occupied.add(ntpath.normcase(name))
        if previous and previous != name:
            meta.setdefault('rns_name_migrations', []).append({'group': key, 'old': previous, 'new': name})
    return names


def move_positions(groups, meta, row_ids, target_group):
    if target_group not in groups:
        raise ValueError('Целевая группа не найдена.')
    selected = set(row_ids)
    items = [(key, item) for key, rows in groups.items() for item in rows
             if item.get('row_id') in selected]
    if not items or len(items) != len(selected):
        raise ValueError('Выбранные позиции устарели. Повторите выбор.')
    target = meta['group_info'][target_group]
    for source_key, item in items:
        source = meta['group_info'][source_key]
        if source.get('family') != target.get('family') or str(source.get('thick')) != str(target.get('thick')):
            raise ValueError('Перенос разрешён между форматами/ТТИ/плёнкой одного материала и толщины.')
        if source.get('material_text') != target.get('material_text'):
            # Different nomenclature formats are valid, but not different grades.
            a = material_metadata(source.get('material_text', '')).get('grade')
            b = material_metadata(target.get('material_text', '')).get('grade')
            if a and b and a != b:
                raise ValueError('Нельзя незаметно заменить марку материала переносом.')
    for source_key, item in items:
        if source_key == target_group:
            continue
        groups[source_key].remove(item)
        groups[target_group].append(item)
        item['group_key'] = target_group
        item['attributes_stale'] = True
    return [item for _key, item in items]


def create_subgroup(groups, meta, source_key, x, y, tti, film):
    if source_key not in groups:
        raise ValueError('Сначала выберите исходную группу.')
    x = positive_number(x, 'Сторона X листа')
    y = positive_number(y, 'Сторона Y листа')
    x, y = max(x, y), min(x, y)
    info = dict(meta['group_info'][source_key])
    info.update(sheet_x=x, sheet_y=y, sheet_size_found=True,
                sheet_size_status='found', sheet_size_text=size_text(x, y),
                tti=bool(tti), film=bool(film))
    caption = group_caption(info)
    key, index = caption, 2
    while key in groups:
        key = caption + ' [подгруппа %d]' % index
        index += 1
    info['group_id'] = 'g-' + uuid.uuid4().hex
    groups[key] = []
    meta['group_info'][key] = info
    return key


def duplicate_batches(groups):
    batches = []
    for group, items in groups.items():
        by_code = {}
        for item in items:
            by_code.setdefault(drawing_code(item.get('excel_name') or item.get('part_name')), []).append(item)
        for code, members in by_code.items():
            if len(members) > 1:
                for item in members:
                    item['scoped_assignment'] = True
                    if item.get('duplicate_decision') not in ('keep', 'merge'):
                        item['duplicate_decision'] = 'pending'
                batches.append((group, code, members))
    return batches


def group_issues(items, info):
    quantity_validation.refresh_item_quantities(items)
    errors = []
    if not items:
        return ['Группа пуста.']
    if not info.get('sheet_size_found'):
        errors.append('Не определён формат листа.')
    for item in items:
        if not item.get('qty_valid'):
            errors.append('%s: %s' % (item.get('excel_name'), item.get('qty_error')))
        if item.get('resolution_state') != 'available':
            errors.append('%s: SYM не подтверждён/недоступен.' % item.get('excel_name'))
        if item.get('duplicate_decision') == 'pending':
            errors.append('%s: выберите действие для повторов.' % item.get('excel_name'))
        if item.get('requires_common_symbol') and not item.get('confirmed_path'):
            errors.append('%s: выберите общий SYM после объединения.' % item.get('excel_name'))
        if item.get('attributes_error'):
            errors.append('%s: %s' % (item.get('excel_name'), item['attributes_error']))
    return errors


def project_snapshot(root, fixed_excel, source_excel, launch, groups, meta):
    return copy.deepcopy({'root': root, 'fixed_excel': fixed_excel,
                          'source_excel': source_excel, 'launch': launch,
                          'grouped_parts': groups, 'group_info': meta.get('group_info', {}),
                          'rns_names': meta.get('rns_names', {})})
