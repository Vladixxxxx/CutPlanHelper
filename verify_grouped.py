"""Read-only, group-aware verification of one exact corrected Excel against RNS/DRG."""
import hashlib
import ntpath
import os
import re
import xml.etree.ElementTree as ET

import excel_parser
import naming
import project_model
import quantity_validation
from verify import _legacy_drg_records


def _local(tag):
    return tag.rsplit('}', 1)[-1] if isinstance(tag, str) else ''


def _norm_name(value):
    return project_model.part_identity(value)


def _display(value):
    base = ntpath.basename(str(value or ''))
    return naming.display_part_name(re.sub(r'\.(?:sym|txt)$', '', base, flags=re.I))


def _path_key(path):
    return ntpath.normcase(ntpath.normpath(os.path.abspath(os.fspath(path))))


def _file_fingerprint(path):
    digest = hashlib.sha256()
    with open(path, 'rb') as handle:
        for block in iter(lambda: handle.read(65536), b''):
            digest.update(block)
    return digest.hexdigest()


def _safe_xml(path):
    """Reject DTD/entities before parsing; malformed input becomes an explicit error."""
    try:
        with open(path, 'rb') as handle:
            raw = handle.read()
    except OSError as error:
        raise ValueError('Не прочитан файл: %s' % error)
    # Includes padded and UTF-16 XML; do not expand untrusted internal entities.
    upper = raw.replace(b'\x00', b'').upper()
    if b'<!DOCTYPE' in upper or b'<!ENTITY' in upper:
        raise ValueError('DTD/сущности в файле не поддерживаются.')
    try:
        return ET.fromstring(raw)
    except ET.ParseError as error:
        raise ValueError('Некорректный XML: %s' % error)


def _int_qty(text, label):
    result = quantity_validation.validate_quantity(text)
    if not result['valid']:
        raise ValueError('%s: %s' % (label, result['error']))
    return int(result['value'])


def _scan(folder, stop=None):
    rns_files, drg_files, errors = [], [], []
    blocked = {_path_key(os.path.join(folder, 'Программы'))}
    def onerror(error):
        errors.append('Обход папки неполный: %s' % error)
    for root, dirs, files in os.walk(folder, onerror=onerror):
        if stop is not None and stop.is_set():
            errors.append('Сверка отменена; результат неполный.')
            break
        dirs[:] = sorted(name for name in dirs
                         if _path_key(os.path.join(root, name)) not in blocked
                         and name.casefold().replace('ё', 'е') not in
                         ('отчеты', 'output', 'outputs', '.git', '__pycache__'))
        for name in sorted(files):
            if name.startswith('~$') or name.startswith('.'):
                continue
            path = os.path.join(root, name)
            if name.lower().endswith('.rns'):
                rns_files.append(path)
            elif name.lower().endswith('.drg'):
                drg_files.append(path)
    return rns_files, drg_files, errors


def _sheet_metadata(root):
    result = {}
    for element in root.iter():
        if _local(element.tag) == 'Sheet':
            for child in element:
                key = _local(child.tag)
                if key in ('Material', 'Thickness', 'ThickUnits', 'SheetX', 'SheetY', 'SheetUnits'):
                    result[key] = (child.text or '').strip()
    return result


def _parse_rns(path):
    root = _safe_xml(path)
    info = {'file': os.path.basename(path), 'path': path, 'parts': [], 'job_name': '',
            'nest_folder': '', 'sheet': _sheet_metadata(root)}
    for element in root.iter():
        name = _local(element.tag)
        if name == 'JobName':
            info['job_name'] = (element.text or '').strip()
        elif name == 'NestFolder':
            info['nest_folder'] = (element.text or '').strip()
        elif name == 'Part':
            fields = {_local(child.tag): (child.text or '').strip() for child in element}
            symbol = fields.get('Symbol', '')
            if symbol:
                info['parts'].append({'symbol': symbol, 'basename': ntpath.basename(symbol),
                    'identity': _norm_name(symbol), 'display': _display(symbol),
                    'number': fields.get('Number', ''), 'material': fields.get('Material', ''),
                    'thickness': fields.get('Thickness', ''), 'thickness_units': fields.get('ThickUnits', 'mm')})
    return info


def _parse_drg(path, ignored_identities=None):
    root = _safe_xml(path)
    ignored = set(ignored_identities or ())
    info = {'file': os.path.basename(path), 'path': path, 'sheets': None, 'parts': [],
            'job_name': '', 'sheet': _sheet_metadata(root), 'excluded': False}
    sheet_count = None
    raw_parts = []
    for element in root.iter():
        name = _local(element.tag)
        if name == 'NumberSheets' and sheet_count is None:
            sheet_count = (element.text or '').strip()
        elif name in ('JobName', 'DrawingName'):
            info['job_name'] = (element.text or '').strip()
        elif name == 'Part':
            fields = {_local(child.tag): (child.text or '').strip() for child in element}
            if fields.get('FilePath'):
                raw_parts.append((fields['FilePath'], fields.get('NumOff', '')))
    if raw_parts:
        active = [(path, qty) for path, qty in raw_parts if _norm_name(path) not in ignored]
        if not active:
            info['excluded'] = True
            return info
        info['sheets'] = _int_qty(sheet_count, 'DRG NumberSheets %s' % info['file'])
        for file_path, num_off in active:
            per_sheet = _int_qty(num_off, 'DRG NumOff %s' % info['file'])
            info['parts'].append({'identity': _norm_name(file_path), 'display': _display(file_path),
                                 'qty': per_sheet * info['sheets'], 'per_sheet': per_sheet})
        return info
    # Legacy inventories contain TOTAL quantities and duplicate the same card.
    # Choose one source before ignored-identity filtering; never merge snapshots
    # or multiply their totals by NumberSheets.
    for value, count, label in _legacy_drg_records(root):
        if _norm_name(value) not in ignored:
            info['parts'].append({'identity': _norm_name(value), 'display': _display(value),
                                 'qty': _int_qty(count, label), 'per_sheet': None})
    if not info['parts'] and ignored:
        info['excluded'] = True
    return info


def _safe_int(value):
    result = quantity_validation.validate_quantity(value)
    return int(result['value']) if result['valid'] else 0


def _millimetres(value, units, label):
    factors = {'mm': 1.0, 'мм': 1.0, 'cm': 10.0, 'm': 1000.0, 'in': 25.4, 'ft': 304.8}
    unit = str(units or 'mm').strip().casefold()
    if unit not in factors:
        raise ValueError('%s: неизвестные единицы %s.' % (label, units))
    return project_model.positive_number(value, label) * factors[unit]


def _sheet_problems(sheet, expected, require_all=True):
    # Metal/grade/thickness on nesting cards are not compared with Excel.
    # The Excel group still owns annotation and grouping; geometry remains a
    # separate integrity check (including the allowed smaller DRG remnant).
    errors, warnings = [], []
    if require_all or sheet.get('SheetX') or sheet.get('SheetY'):
        try:
            if not expected.get('sheet_size_found'):
                raise ValueError('В исправленном Excel не определён однозначный формат группы.')
            wanted = sorted(project_model.positive_number(expected.get(field), 'Формат группы') for field in ('sheet_x', 'sheet_y'))
            actual = sorted(_millimetres(sheet.get(field), sheet.get('SheetUnits', 'mm'), 'Формат листа') for field in ('SheetX', 'SheetY'))
            if require_all:
                if any(abs(left - right) > 0.001 for left, right in zip(actual, wanted)):
                    errors.append('Формат листа не совпадает с группой Excel.')
            elif any(left - right > 0.001 for left, right in zip(actual, wanted)):
                # A DRG can use a smaller remnant of this group's full sheet.
                errors.append('Размер листа/обрези DRG превышает формат группы Excel.')
        except ValueError as error:
            errors.append(str(error))
    return errors, warnings


def _rns_problems(info, expected, probe):
    errors, warnings = _sheet_problems(info['sheet'], expected)
    for part in info['parts']:
        try:
            available = bool(probe(part['symbol']))
        except OSError:
            available = False
        if not available:
            errors.append('Фактический Symbol из RNS недоступен: %s.' % part['symbol'])
    return list(dict.fromkeys(errors)), list(dict.fromkeys(warnings))


def _inside(path, parent):
    try:
        return ntpath.commonpath([_path_key(path), _path_key(parent)]) == _path_key(parent)
    except ValueError:
        return False


def _route_groups(path, routes):
    matches = [(len(folder), key) for folder, key in routes if _inside(path, folder)]
    if not matches:
        return set()
    depth = max(item[0] for item in matches)
    return {key for length, key in matches if length == depth}


def _identity_groups(parts, plans):
    candidates = None
    for part in parts:
        matching = {key for key, rows in plans.items() if part['identity'] in rows}
        candidates = matching if candidates is None else candidates.intersection(matching)
    return candidates or set()


def compare_project(folder, corrected_excel, context=None, index=None, skip_al=False, probe=None, stop=None):
    """Compare exact disk data, registered RNS groups and uniquely owned DRG facts."""
    folder = os.path.abspath(folder)
    if not os.path.isdir(folder):
        raise ValueError('Папка проекта не найдена: %s' % folder)
    corrected_excel = os.path.abspath(corrected_excel or '')
    if not os.path.isfile(corrected_excel):
        raise ValueError('Точный исправленный Excel не найден: %s' % corrected_excel)
    before_fingerprint = _file_fingerprint(corrected_excel)
    groups, _count, launch, meta = excel_parser.parse_excel(corrected_excel, preserve_positions=True)
    reader_fingerprint = (meta.get('working_fingerprint') or
                          (meta.get('working_signature') or {}).get('sha256'))
    if meta.get('normalized') and not reader_fingerprint:
        raise ValueError('Читатель рабочего Excel не подтвердил отпечаток прочитанных байтов.')
    fixed_fingerprint = reader_fingerprint or before_fingerprint
    if before_fingerprint != fixed_fingerprint or _file_fingerprint(corrected_excel) != fixed_fingerprint:
        raise ValueError('Исправленный Excel изменился во время чтения; повторите сверку.')
    project_model.ensure_project_groups(groups, meta)
    project_model.ensure_rns_names(groups, meta, os.path.basename(folder))
    probe = probe or os.path.isfile
    infos, names = meta['group_info'], meta['rns_names']
    issues, errors, all_plan = [], [], {}
    for key, items in groups.items():
        all_plan[key] = {}
        for item in items:
            quantity = quantity_validation.validate_quantity(item.get('qty'))
            if not quantity['valid'] or item.get('qty_valid') is False:
                if not (skip_al and infos[key].get('family') == 'al'):
                    errors.append('%s: неверное количество (%s).' % (item.get('excel_name'), item.get('qty_error') or quantity['error']))
                continue
            actual = item.get('server_name') or item.get('confirmed_name') or item.get('part_name') or item.get('excel_name')
            symbol_path = item.get('confirmed_path') or item.get('project_path') or item.get('server_path') or ''
            available = bool(symbol_path)
            if available:
                try:
                    available = bool(probe(symbol_path))
                except OSError:
                    available = False
            if not available and not (skip_al and infos[key].get('family') == 'al'):
                errors.append('%s: выбранный SYM не подтверждён или недоступен.' % item.get('excel_name'))
            row = all_plan[key].setdefault(_norm_name(actual), {'identity': _norm_name(actual), 'display': _display(actual),
                'original': item.get('excel_name'), 'qty': 0, 'symbol_path': symbol_path, 'available': True})
            row['qty'] += int(quantity['value'])
            row['available'] = row['available'] and available
    excluded = {key for key in all_plan if skip_al and infos[key].get('family') == 'al'}
    plan = {key: rows for key, rows in all_plan.items() if key not in excluded}
    active_ids = {identity for rows in plan.values() for identity in rows}
    ignored_ids = {identity for key in excluded for identity in all_plan[key]} - active_ids
    rns_files, drg_files, scan_errors = _scan(folder, stop)
    errors.extend(scan_errors)
    facts, unassigned, rns_info, drg_info = {}, [], [], []
    registered = {}
    for key, name in names.items():
        if name and key in groups:
            registered.setdefault(ntpath.normcase(str(name).strip()), set()).add(key)
    by_basename = {}
    for path in rns_files:
        by_basename.setdefault(ntpath.normcase(os.path.basename(path)), []).append(path)
    routes, group_errors, group_warnings = [], {}, {}
    for path in rns_files:
        file_name = os.path.basename(path)
        assigned = registered.get(ntpath.normcase(file_name), set())
        key = next(iter(assigned)) if len(assigned) == 1 else None
        duplicates = by_basename[ntpath.normcase(file_name)]
        root_path = os.path.join(folder, file_name)
        if key is not None and len(duplicates) > 1 and _path_key(path) != _path_key(root_path):
            key = None
        if len(assigned) > 1:
            errors.append('%s: одинаковое имя зарегистрировано у нескольких RNS-групп.' % file_name)
        try:
            info = _parse_rns(path)
        except ValueError as error:
            if key not in excluded:
                errors.append('%s: %s' % (file_name, error))
            continue
        if key is None:
            unassigned.append({'group': '—', 'display': file_name, 'excel': 0,
                'rns': sum(_safe_int(part['number']) for part in info['parts']), 'drg': 0, 'diff': 0,
                'status': 'Лишний/устаревший RNS', 'level': 'error',
                'note': 'Не входит в актуальные RNS-группы рабочего Excel.', 'sources': file_name})
            errors.append('%s: RNS не сопоставлен актуальной группе.' % file_name)
            rns_info.append({'file': file_name, 'parts': len(info['parts']), 'job': info['job_name']})
            continue
        nest = info['nest_folder']
        if nest:
            nest = nest if ntpath.isabs(nest) else os.path.join(os.path.dirname(path), nest)
            if _inside(nest, folder):
                routes.append((_path_key(nest), key))
        if key in excluded:
            continue
        rns_info.append({'file': file_name, 'parts': len(info['parts']), 'job': info['job_name']})
        problems, warnings = _rns_problems(info, infos[key], probe)
        if problems:
            group_errors.setdefault(key, []).extend(problems)
            errors.extend('%s: %s' % (file_name, problem) for problem in problems)
        if warnings:
            group_warnings.setdefault(key, []).extend(warnings)
            for warning in warnings:
                issues.append({'row': '', 'ls': '', 'lr': '', 'fix': '', 'type': 'Материал RNS требует проверки', 'note': file_name + ': ' + warning})
        target = facts.setdefault(key, {})
        for part in info['parts']:
            try:
                qty = _int_qty(part['number'], 'RNS Number %s' % file_name)
            except ValueError as error:
                errors.append(str(error))
                group_errors.setdefault(key, []).append(str(error))
                continue
            row = target.setdefault(part['identity'], {'identity': part['identity'], 'display': part['display'], 'rns': 0, 'drg': 0, 'sources': []})
            row['rns'] += qty
            row['sources'].append(file_name)
    for path in drg_files:
        routed = _route_groups(path, routes)
        if routed and routed.issubset(excluded):
            continue
        try:
            drg = _parse_drg(path, ignored_ids)
        except ValueError as error:
            errors.append('%s: %s' % (os.path.basename(path), error))
            continue
        if drg['excluded']:
            continue
        drg_info.append({'file': drg['file'], 'sheets': drg['sheets'], 'parts': len(drg['parts'])})
        candidates = _identity_groups(drg['parts'], plan)
        if routed:
            candidates.intersection_update(routed)
        if len(candidates) > 1 and drg.get('job_name'):
            token = ntpath.normcase(ntpath.splitext(ntpath.basename(drg['job_name']))[0])
            named = {key for key, name in names.items() if ntpath.normcase(ntpath.splitext(name)[0]) == token}
            if candidates.intersection(named):
                candidates.intersection_update(named)
        if len(candidates) > 1 and drg['sheet']:
            matching = {key for key in candidates if not _sheet_problems(drg['sheet'], infos[key], require_all=False)[0]}
            if matching:
                candidates.intersection_update(matching)
        if len(candidates) != 1:
            errors.append('%s: не удалось однозначно определить группу по всем LR, RNS/NestFolder и формату DRG.' % drg['file'])
            for part in drg['parts']:
                unassigned.append({'group': '—', 'display': part['display'], 'excel': 0, 'rns': 0,
                    'drg': part['qty'], 'diff': 0, 'status': 'DRG не сопоставлен группе', 'level': 'error',
                    'note': drg['file'], 'sources': drg['file']})
            continue
        key = next(iter(candidates))
        drg_problems, _warnings = _sheet_problems(drg['sheet'], infos[key], require_all=False)
        if drg_problems:
            group_errors.setdefault(key, []).extend(drg_problems)
            errors.extend('%s: %s' % (drg['file'], problem) for problem in drg_problems)
        target = facts.setdefault(key, {})
        for part in drg['parts']:
            row = target.setdefault(part['identity'], {'identity': part['identity'], 'display': part['display'], 'rns': 0, 'drg': 0, 'sources': []})
            row['drg'] += part['qty']
            row['sources'].append(drg['file'])
    rows = []
    for key in plan:
        group_plan, group_facts = plan[key], facts.get(key, {})
        for identity in list(group_plan) + [value for value in group_facts if value not in group_plan]:
            expected, actual = group_plan.get(identity, {}), group_facts.get(identity, {})
            excel, rns, drg = expected.get('qty', 0), actual.get('rns', 0), actual.get('drg', 0)
            status, level = 'OK', 'ok'
            if not expected:
                status, level = 'Лишняя в RNS/DRG', 'warn' if rns else 'error'
            elif excel != drg or (rns and rns != drg):
                status, level = 'Расхождение', 'error'
            elif not rns:
                status, level = 'Нет в RNS', 'error'
            if expected and not expected.get('available', True):
                status, level = 'SYM не подтверждён', 'error'
            elif not drg and rns and excel == rns:
                status, level = 'OK по RNS (DRG отсутствует)', 'warn'
            notes = list(group_errors.get(key, []))
            if notes:
                status, level = 'RNS/DRG не соответствует группе листа', 'error'
            elif group_warnings.get(key) and level == 'ok':
                status, level = 'Материал RNS требует проверки', 'warn'
                notes.extend(group_warnings[key])
            sources = '; '.join(sorted(set(actual.get('sources') or [])))
            rows.append({'group': names.get(key, key), 'group_key': key, 'identity': identity, 'key': identity,
                'display': expected.get('display') or actual.get('display') or identity,
                'excel': excel, 'rns': rns, 'drg': drg, 'diff': drg - excel,
                'status': status, 'level': level, 'note': '; '.join([sources] + notes).strip('; '), 'sources': sources})
    rows.extend(unassigned)
    totals = {'excel': 0, 'rns': 0, 'drg': 0, 'ok': 0, 'warn': 0, 'error': 0}
    for row in rows:
        for field in ('excel', 'rns', 'drg'):
            totals[field] += row[field]
        totals[row['level']] += 1
    summary = dict(totals, rows=len(rows), excel_files=1, rns_files=len(rns_info), drg_files=len(drg_info), group_count=len(plan))
    return {'folder': folder, 'excel_file': os.path.basename(corrected_excel), 'launch': launch or '',
        'fixed_excel_fingerprint': fixed_fingerprint,
        'corrected_file': None, 'log_file': '', 'fix_warning': '', 'rns_files': [item['file'] for item in rns_info],
        'drg_files': [item['file'] for item in drg_info], 'drg_info': drg_info, 'rns_info': rns_info,
        'rows': rows, 'summary': summary, 'issues': issues, 'errors': list(dict.fromkeys(errors))}


def export_csv(result, filepath):
    import csv
    with open(filepath, 'w', encoding='utf-8-sig', newline='') as handle:
        writer = csv.writer(handle, delimiter=';', lineterminator='\n')
        writer.writerow(['Отчёт групповой сверки'])
        writer.writerow(['Папка', result['folder']])
        writer.writerow(['Исправленный Excel', result['excel_file']])
        writer.writerow(['Запуск', result['launch']])
        for error in result['errors']:
            writer.writerow(['ОШИБКА', error])
        writer.writerow([])
        writer.writerow(['Группа RNS', 'Деталь', 'Excel', 'RNS', 'DRG', 'Отклонение', 'Статус', 'Источники'])
        for row in result['rows']:
            writer.writerow([row['group'], row['display'], row['excel'], row['rns'], row['drg'], row['diff'], row['status'], row['sources']])
