"""Verified RNS release plans; grouping and priority are calculated per RNS."""
from decimal import Decimal, InvalidOperation
import ntpath
import os
import re

from quantity_validation import validate_quantity

PRODUCTION = 'production'
DRAFT = 'draft'


def release_filename(filename, mode):
    if mode not in (PRODUCTION, DRAFT):
        raise ValueError('Неизвестный режим выпуска RNS.')
    stem, extension = os.path.splitext(filename)
    extension = '.rns' if extension.lower() != '.rns' else extension
    if mode == DRAFT and not stem.upper().endswith('_DRAFT'):
        stem += '_DRAFT'
    return stem + extension


def require_output_folder(folder):
    """Resolve an explicitly supplied output folder; never create it."""
    if folder is None or not str(folder).strip():
        raise ValueError('Выберите существующую папку для записи RNS.')
    folder = os.path.abspath(os.fspath(folder))
    if not os.path.isdir(folder):
        raise ValueError('Папка выхода не существует. Выберите уже существующую папку: ' + folder)
    return folder


def _positive(value):
    if isinstance(value, bool):
        return False
    try:
        number = Decimal(str(value).strip().replace(',', '.'))
        return number.is_finite() and number > 0
    except (InvalidOperation, ValueError, TypeError):
        return False


def _defaults(info):
    material = {'zerk': 'AISI-FOIL', 'n304': 'AISI304', 'n316': 'AISI316',
                'n321': 'AISI', 'al': 'AL', 'zn': 'ZN', 'sn': 'SN', 'cu': 'CU'}.get(info.get('family'), 'FE37')
    if info.get('film') and info.get('family') in ('zerk', 'n304', 'n316', 'n321'):
        material = 'AISI-FOIL'
    return {'material': material, 'thickness': info.get('thick', '0'),
            'orient': '7', 'priority': '5',
            'strategy': '5.0/N2/Pierce-Foil' if info.get('family') == 'zerk' else ''}


def _issue(item, message):
    rows = sorted({source.get('row') for source in item.get('qty_sources', [])
                   if source.get('row') is not None})
    return {'name': item.get('excel_name') or item.get('part_name') or '',
            'qty': item.get('qty', ''), 'rows': rows, 'reason': message,
            'row_id': item.get('row_id', '')}


def effective_material(material, info):
    """Switch only known AISI/FOIL identifiers; retain existing machine suffixes."""
    text = str(material or '').strip()
    if info.get('family') in ('n304', 'n316', 'n321', 'zerk') and 'film' in info:
        match = re.fullmatch(r'(AISI)(?:-FOIL)?(-\s*[0-9.]+kW)?', text, re.I)
        if match:
            return match.group(1) + ('-FOIL' if info.get('film') else '') + (match.group(2) or '')
    return text


def file_stamp(path, stat_probe=None):
    """Identify the actual SYM version without parsing or changing it."""
    details = (stat_probe or os.stat)(path)
    return tuple(getattr(details, field, 0) for field in
                 ('st_dev', 'st_ino', 'st_size', 'st_mtime_ns', 'st_ctime_ns'))


def validate_release_sources(plan, probe=None, stat_probe=None):
    """Reject disappearance/version changes just before committing an RNS."""
    available = probe or os.path.isfile
    stamps = plan.get('attribute_stamps') or {}
    checked = set()
    for part in plan['parts']:
        path = part['sym_path']
        key = ntpath.normcase(ntpath.normpath(path))
        if key in checked:
            continue
        checked.add(key)
        if not available(path):
            raise ValueError('SYM стал недоступен перед записью: ' + path)
        if plan.get('version_check_required') and file_stamp(path, stat_probe) != stamps.get(key):
            raise ValueError('SYM изменился после чтения атрибутов; повторите выпуск: ' + path)


def prepare_release(items, mode, info, path_mode, destination, cfg,
                    load_attributes, apply_rules, probe=None, stat_probe=None):
    """Prepare one complete group. Draft omissions are explicit, not fake defaults."""
    import rns_logic
    if mode not in (PRODUCTION, DRAFT):
        raise ValueError('Неизвестный режим выпуска RNS.')
    if not info.get('sheet_size_found') or not _positive(info.get('sheet_x')) or not _positive(info.get('sheet_y')):
        raise ValueError('В Excel не определён однозначный размер листа.')
    if not _positive(info.get('thick')):
        raise ValueError('Не определена положительная толщина выбранной группы/Excel.')
    group_thickness = format(Decimal(str(info['thick']).strip().replace(',', '.')), 'f')
    cfg = dict(cfg)
    if path_mode not in ('server', 'local'):
        raise ValueError('Неизвестный режим пути Symbol.')
    # Explicit injectable availability probes keep the pure synthetic API; callers
    # can supply stat_probe as well to exercise version checks without real I/O.
    version_check_required = probe is None or stat_probe is not None
    probe = probe if probe is not None else os.path.isfile
    plan = {'parts': [], 'blocked': [], 'skipped': [], 'input_positions': len(items),
            'input_qty': 0, 'output_qty': 0, 'mode': mode,
            'sheet_size': info.get('sheet_size_text', ''), 'attribute_stamps': {},
            'version_check_required': version_check_required}
    quantities = []
    for item in items:
        quantity = validate_quantity(item.get('qty'))
        if item.get('qty_valid') is False or not quantity['valid']:
            plan['blocked'].append(_issue(item, item.get('qty_error') or quantity['error'] or 'Ошибка количества.'))
            quantities.append(None)
        else:
            quantities.append(quantity['value'])
            plan['input_qty'] += int(quantity['value'])
        if item.get('duplicate_decision') == 'pending':
            plan['blocked'].append(_issue(item, 'Выберите: оставить обе позиции или объединить.'))
        if item.get('requires_common_symbol') and not item.get('confirmed_path'):
            plan['blocked'].append(_issue(item, 'После объединения выберите общий SYM вручную.'))
    if plan['blocked']:
        return plan
    cache, prepared = {}, []
    for item, quantity in zip(items, quantities):
        resolution = item.get('resolution_result') or {}
        status = item.get('resolution_state') or resolution.get('status')
        source_path = resolution.get('path') or item.get('confirmed_path') or item.get('project_path') or item.get('server_path') or ''
        reason = ''
        if status != 'available' or not source_path:
            reason = resolution.get('message') or resolution.get('label') or 'Не выбран доступный SYM-файл.'
        # Both legacy path modes release the exact, available original. No SYM
        # copy is made, so a path in the output folder must never be invented.
        symbol = source_path
        if not reason:
            try:
                if not probe(symbol):
                    reason = 'Файл Symbol недоступен: %s' % symbol
            except OSError as error:
                reason = 'Файл Symbol недоступен: %s' % error
        key = ntpath.normcase(ntpath.normpath(symbol)) if symbol else ''
        attrs = None
        if not reason:
            if key not in cache:
                try:
                    before_stamp = file_stamp(symbol, stat_probe) if version_check_required else None
                    parsed = load_attributes(symbol, _defaults(info))
                    if not isinstance(parsed, dict) or parsed.get('_error') or parsed.get('_geometry_error'):
                        raise ValueError((parsed or {}).get('_error') or (parsed or {}).get('_geometry_error') or 'Атрибуты SYM не прочитаны.')
                    parsed = dict(parsed, thickness=group_thickness, thickness_units='mm')
                    parsed = apply_rules(symbol, cfg, parsed)
                    after_stamp = file_stamp(symbol, stat_probe) if version_check_required else None
                    if before_stamp != after_stamp:
                        raise ValueError('SYM изменился во время чтения атрибутов; повторите выпуск.')
                    if not parsed.get('material'):
                        raise ValueError('Не определён материал детали.')
                    if not _positive(parsed.get('long_side')) or not _positive(parsed.get('short_side')):
                        raise ValueError('Не прочитаны положительные габариты детали из SYM.')
                    if not rns_logic.valid_orient(parsed.get('orient')):
                        raise ValueError('Недопустимый код orient.')
                    if not rns_logic.valid_priority(parsed.get('priority')):
                        raise ValueError('Недопустимый код priority.')
                    cache[key] = (dict(parsed), '', after_stamp)
                except Exception as error:
                    cache[key] = (None, 'SYM не прошёл проверку: %s' % error, None)
            attrs, reason, stamp = cache[key]
        if reason:
            issue = _issue(item, reason)
            plan['blocked' if mode == PRODUCTION else 'skipped'].append(issue)
            continue
        if version_check_required:
            plan['attribute_stamps'][key] = stamp
        prepared.append((item, quantity, key, symbol, dict(attrs)))
    if cfg.get('priority_mode') == 'group_relative' and prepared:
        try:
            calculated = rns_logic.assign_group_priorities([record[4] for record in prepared], cfg)
            prepared = [record[:4] + (attrs,) for record, attrs in zip(prepared, calculated)]
        except ValueError as error:
            plan['blocked'].append({'name': '', 'qty': '', 'rows': [], 'row_id': '', 'reason': str(error)})
    grouped = {}
    for item, quantity, key, symbol, attrs in prepared:
        if not rns_logic.valid_priority(attrs.get('priority')):
            plan['blocked'].append(_issue(item, 'Не удалось вычислить групповой приоритет.'))
            continue
        part = {'sym_path': symbol, 'qty': quantity,
                'material': effective_material(attrs['material'], info), 'thickness': group_thickness,
                'orient': str(int(float(attrs['orient']))), 'priority': str(int(float(attrs['priority']))),
                'strategy': str(attrs.get('strategy') or '')}
        signature = (key, part['material'], part['thickness'], part['orient'], part['priority'], part['strategy'])
        if item.get('duplicate_decision') == 'keep':
            signature += (item.get('row_id') or id(item),)
        if signature in grouped:
            previous = grouped[signature]
            previous['qty'] = str(int(previous['qty']) + int(quantity))
        else:
            grouped[signature] = part
            plan['parts'].append(part)
        plan['output_qty'] += int(quantity)
    if not plan['parts']:
        plan['blocked'].append({'name': '', 'qty': '', 'rows': [], 'row_id': '',
                                'reason': 'Нет доступных проверенных деталей для сохранения RNS.'})
    return plan


def draft_report(plan, source_file='', group=''):
    lines = ['ЧЕРНОВИК RNS — НЕ УТВЕРЖДЁН ДЛЯ ПРОИЗВОДСТВА',
             'Перечень: %s' % source_file, 'Группа: %s' % group,
             'Размер листа: %s мм' % plan.get('sheet_size', ''),
             'Позиций в исходном перечне: %d' % plan['input_positions'],
             'Позиций в RNS: %d' % len(plan['parts']),
             'Штук в RNS: %d' % plan['output_qty'],
             'Пропущено позиций: %d' % len(plan['skipped']), '']
    for item in plan['skipped']:
        rows = ', '.join(str(row) for row in item['rows']) or 'не указаны'
        lines.append('%s | количество %s | строки Excel: %s | %s' % (item['name'], item['qty'], rows, item['reason']))
    return '\n'.join(lines) + '\n'
