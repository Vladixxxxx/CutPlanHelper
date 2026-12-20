"""Typed, flat working Excel list; original manufacturing lists are never edited."""
import copy
import hashlib
import io
import json
import math
import ntpath
import os
import shutil
import tempfile
import zipfile

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

import project_model
import quantity_validation

from project_schema import SCHEMA, META_SHEET, HEADERS, COL


def fixed_path(root):
    return os.path.join(os.path.abspath(root), 'Перечень_исправленный.xlsx')


def _json(value):
    return json.dumps(value, ensure_ascii=False, separators=(',', ':'), default=str)


def _number(value):
    if isinstance(value, bool) or value in (None, ''):
        return None
    try:
        number = float(str(value).replace(',', '.').strip())
    except (ValueError, TypeError):
        return None
    if not math.isfinite(number):
        return None
    return int(number) if number.is_integer() else number


def _lr(value):
    from naming import normalize_designation_letters, is_lettered_code
    text = ' '.join(normalize_designation_letters(value).split())
    if text.upper().startswith('ЛС '):
        text = 'LS ' + text[3:]
    if not text or text.upper().startswith(('LR ', 'LS ')):
        return text
    return ('LS ' if is_lettered_code(text) else 'LR ') + text


def _bool(value):
    if isinstance(value, bool):
        return value
    if value in (0, 1):
        return bool(value)
    text = str(value or '').strip().casefold()
    if text in ('истина', 'да', 'true', '1', 'с тти', 'с плёнкой', 'с пленкой'):
        return True
    if text in ('ложь', 'нет', 'false', '0', '', 'без тти', 'без плёнки', 'без пленки'):
        return False
    raise ValueError('Неизвестный логический признак: %s.' % value)


def _same_file(first, second):
    if not first or not second:
        return False
    if ntpath.normcase(os.path.abspath(first)) == ntpath.normcase(os.path.abspath(second)):
        return True
    try:
        return os.path.samefile(first, second)
    except OSError:
        return False


def _workbook_snapshot(path):
    """One consistent byte snapshot; its identity is never a later disk version."""
    before = os.stat(path)
    with open(path, 'rb') as handle:
        raw = handle.read()
    after = os.stat(path)
    fields = ('st_dev', 'st_ino', 'st_size', 'st_mtime_ns', 'st_ctime_ns')
    if (tuple(getattr(before, key, 0) for key in fields) !=
            tuple(getattr(after, key, 0) for key in fields) or len(raw) != after.st_size):
        raise ValueError('Рабочий Excel изменился во время чтения; откройте его повторно.')
    return raw, {'mtime_ns': after.st_mtime_ns, 'size': len(raw),
                 'sha256': hashlib.sha256(raw).hexdigest()}


def file_signature(path):
    return _workbook_snapshot(path)[1]


def write_project_excel(target, groups, meta, launch='', source_file='', source_fingerprint='', backup=True,
                        expected_signature=None):
    target = os.path.abspath(target)
    if _same_file(source_file, target):
        raise ValueError('Рабочий Excel не должен заменять исходный перечень.')
    folder = os.path.dirname(target)
    if not os.path.isdir(folder):
        raise ValueError('Папка для записи рабочего Excel не существует. Выберите уже существующую папку.')
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = 'Перечень'
    sheet.append(HEADERS)
    sheet.freeze_panes = 'C2'
    sheet.sheet_view.showGridLines = False
    for cell in sheet[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='225E8A')
        cell.alignment = Alignment(wrap_text=True, vertical='center')
    sheet.row_dimensions[1].height = 34
    group_records = []
    position_records = []
    position_count = 0
    subnumbers = {}
    for key, items in groups.items():
        info = copy.deepcopy(meta['group_info'][key])
        order = int(info.get('material_order') or 1)
        subnumbers[order] = subnumbers.get(order, 0) + 1
        label = '%d.%d' % (order, subnumbers[order])
        rns_name = str((meta.get('rns_names') or {}).get(key) or '')
        group_records.append({'key': key, 'label': label, 'info': info, 'rns_name': rns_name,
                              'rns_name_state': copy.deepcopy((meta.get('rns_name_state') or {}).get(key) or {})})
        quantity_validation.refresh_item_quantities(items)
        for item in items:
            position_count += 1
            original = item.get('original_lr') or item.get('excel_name') or item.get('part_name') or ''
            corrected = item.get('server_name') or item.get('confirmed_name') or item.get('lookup_name') or item.get('part_name') or original
            path = item.get('server_path') or item.get('confirmed_path') or item.get('project_path') or ''
            attrs = item.get('attributes') or {}
            source = {'qty_sources': copy.deepcopy(item.get('qty_sources') or []),
                      'lr_sources': copy.deepcopy(item.get('lr_sources') or []),
                      'duplicate_decision': item.get('duplicate_decision', ''),
                      'scoped_assignment': bool(item.get('scoped_assignment')),
                      'requires_common_symbol': bool(item.get('requires_common_symbol')),
                      'confirmed_path': item.get('confirmed_path') or '',
                      'confirmed_name': item.get('confirmed_name') or '',
                      'server_path': path, 'project_path': item.get('project_path') or path,
                      'lookup_name': item.get('lookup_name') or '',
                      'link_source': item.get('link_source') or '',
                      'original_lr': original, 'corrected_name': corrected, 'attributes': attrs}
            encoded_source = _json(source)
            if len(encoded_source) > 30000:
                reference = 'position-%d' % position_count
                position_records.append((reference, encoded_source))
                encoded_source = '@' + reference
            qty = int(item['qty']) if item.get('qty_valid') else str(item.get('qty') or '—')
            area = attrs.get('selected_area_mm2', attrs.get('area_mm2'))
            row = [position_count, label, info.get('material_text') or '',
                   _number(info.get('thick')), info.get('sheet_size_text') or '',
                   bool(info.get('film')), bool(info.get('tti')), rns_name,
                   _lr(original), _lr(corrected), project_model.part_identity(corrected).partition('|')[2],
                   ntpath.basename(path) if path else _lr(corrected), qty,
                   _number(attrs.get('box_x')), _number(attrs.get('box_y')), _number(area),
                   _number(attrs.get('priority')), _number(attrs.get('orient')),
                   item.get('status') or 'Ожидает проверки', item.get('note') or item.get('attributes_error') or '',
                   item.get('row_id') or '', path, encoded_source]
            sheet.append(row)
            # Names and identifiers are literal text, never spreadsheet formulas.
            for index in (2, 3, 5, 8, 9, 10, 11, 12, 19, 20, 21, 22, 23):
                cell = sheet.cell(sheet.max_row, index)
                if isinstance(cell.value, str):
                    cell.data_type = 's'
            for index in (4, 14, 15, 16):
                sheet.cell(sheet.max_row, index).number_format = '0.00'
            for cell in sheet[sheet.max_row]:
                cell.alignment = Alignment(vertical='top', wrap_text=cell.column in (3, 20))
    widths = [7, 12, 65, 12, 20, 10, 10, 45, 34, 34, 18, 40, 15, 12, 12, 18, 12, 12, 25, 45, 35, 70, 70]
    for index, width in enumerate(widths, 1):
        sheet.column_dimensions[openpyxl.utils.get_column_letter(index)].width = width
    for name in ('U', 'V', 'W'):
        sheet.column_dimensions[name].hidden = True
    sheet.auto_filter.ref = 'A1:T%d' % max(1, sheet.max_row)
    priority = DataValidation(type='whole', operator='between', formula1='1', formula2='9', allow_blank=True)
    orientation = DataValidation(type='list', formula1='"1,2,3,5,6,7,8"', allow_blank=True)
    sheet.add_data_validation(priority)
    sheet.add_data_validation(orientation)
    if position_count:
        priority.add('Q2:Q%d' % sheet.max_row)
        orientation.add('R2:R%d' % sheet.max_row)
    service = book.create_sheet(META_SHEET)
    service.append(['schema', SCHEMA])
    service.append(['launch', str(launch or '')])
    service.append(['source_file', str(source_file or '')])
    service.append(['source_fingerprint', str(source_fingerprint or '')])
    for record in group_records:
        service.append(['group', _json(record)])
    for reference, payload in position_records:
        for index, start in enumerate(range(0, len(payload), 30000)):
            service.append(['position', reference, index, payload[start:start + 30000]])
    service.sheet_state = 'hidden'
    temporary = None
    saved_backup = None
    try:
        with tempfile.NamedTemporaryFile(prefix='.cutplan-project-', suffix='.xlsx', dir=folder, delete=False) as handle:
            temporary = os.path.abspath(handle.name)
        book.save(temporary)
        checked_copy = read_project_excel(temporary)
        if checked_copy is None or checked_copy[1] != position_count or len(checked_copy[0]) != len(groups):
            raise ValueError('Проверка записанного рабочего Excel не пройдена.')
        with open(temporary, 'r+b') as handle:
            handle.flush()
            os.fsync(handle.fileno())
        def check_target_version():
            if expected_signature is None:
                return
            current = file_signature(target) if os.path.isfile(target) else {}
            if current != expected_signature:
                raise ValueError('Рабочий Excel изменён вне программы; сохранение отменено. Откройте его повторно.')
        check_target_version()
        if backup and os.path.isfile(target):
            saved_backup = target + '.bak'
            shutil.copy2(target, saved_backup)
        if os.path.dirname(temporary) != folder or not os.path.basename(temporary).startswith('.cutplan-project-'):
            raise ValueError('Некорректный временный путь Excel.')
        check_target_version()
        os.replace(temporary, target)
        temporary = None
    finally:
        book.close()
        if temporary and os.path.dirname(temporary) == folder and os.path.basename(temporary).startswith('.cutplan-project-') and os.path.isfile(temporary):
            os.remove(temporary)
    signature = copy.deepcopy(checked_copy[3]['working_signature'])
    return {'target': target, 'rows': position_count, 'groups': len(groups), 'backup': saved_backup,
            'signature': signature, 'fingerprint': signature['sha256']}


def read_project_excel(path):
    """Return the parser's four-value API, or None for a legacy workbook."""
    try:
        raw, working_signature = _workbook_snapshot(path)
        with zipfile.ZipFile(io.BytesIO(raw), 'r') as archive:
            if META_SHEET.encode('utf-8') not in archive.read('xl/workbook.xml'):
                return None
    except (OSError, KeyError, zipfile.BadZipFile):
        return None
    try:
        book = openpyxl.load_workbook(io.BytesIO(raw), read_only=False, data_only=True)
    except (OSError, KeyError, ValueError):
        return None
    try:
        if META_SHEET not in book.sheetnames:
            return None
        service = book[META_SHEET]
        values = list(service.iter_rows(values_only=True))
        if not values or len(values[0]) < 2 or values[0][1] != SCHEMA:
            return None
        properties, records, position_fragments = {}, [], {}
        for row in values:
            if len(row) < 2:
                continue
            if row[0] == 'group':
                records.append(json.loads(row[1]))
            elif row[0] == 'position' and len(row) >= 4:
                position_fragments.setdefault(str(row[1]), {})[int(row[2])] = str(row[3] or '')
            else:
                properties[row[0]] = row[1]
        groups, infos, names, labels, name_states = {}, {}, {}, {}, {}
        for record in records:
            key, info = record['key'], dict(record['info'])
            groups[key] = []
            infos[key] = info
            names[key] = record.get('rns_name') or ''
            if isinstance(record.get('rns_name_state'), dict) and record['rns_name_state']:
                name_states[key] = copy.deepcopy(record['rns_name_state'])
            labels[str(record['label'])] = key
        sheet = book['Перечень'] if 'Перечень' in book.sheetnames else book.active
        iterator = sheet.iter_rows(values_only=True)
        headers = list(next(iterator, []))
        indices = {str(value): index for index, value in enumerate(headers) if value is not None}
        for required in ('Группа RNS', 'LR исходный', 'LR исправленный', 'Количество, шт.'):
            if required not in indices:
                raise ValueError('В рабочем Excel отсутствует колонка «%s».' % required)
        source_rows, count, used_ids, edited_names = [], 0, set(), {}
        for excel_row, values in enumerate(iterator, 2):
            def get(name, default=''):
                index = indices.get(name)
                return values[index] if index is not None and index < len(values) and values[index] is not None else default
            if not any(value is not None for value in values):
                continue
            label = str(get('Группа RNS')).strip()
            key = labels.get(label)
            if key is None:
                raise ValueError('Строка %d: неизвестная группа RNS «%s».' % (excel_row, label))
            info = infos[key]
            if str(get('Номенклатура (Материал)')).strip() != str(info.get('material_text') or '').strip():
                raise ValueError('Строка %d: номенклатура не соответствует выбранной группе.' % excel_row)
            if _bool(get('Плёнка')) != bool(info.get('film')) or _bool(get('ТТИ')) != bool(info.get('tti')):
                raise ValueError('Строка %d: признаки плёнки/ТТИ не соответствуют группе. Перенесите позицию в программе.' % excel_row)
            original = str(get('LR исходный')).strip()
            corrected = str(get('LR исправленный', original)).strip()
            if not original:
                raise ValueError('Строка %d: исходный LR не указан.' % excel_row)
            source_json = get('Исходные позиции', '{}')
            if isinstance(source_json, str) and source_json.startswith('@'):
                fragments = position_fragments.get(source_json[1:]) or {}
                if not fragments or set(fragments) != set(range(len(fragments))):
                    raise ValueError('Строка %d: повреждена история исходных позиций.' % excel_row)
                source_json = ''.join(fragments[index] for index in range(len(fragments)))
            provenance = json.loads(source_json) if source_json else {}
            if not isinstance(provenance, dict):
                raise ValueError('Строка %d: история позиции должна быть объектом.' % excel_row)
            checked = quantity_validation.validate_quantity(get('Количество, шт.', None))
            sources = copy.deepcopy(provenance.get('qty_sources') or [])
            old = {'qty_sources': sources, 'qty': checked['value'] or checked['raw']}
            quantity_validation.refresh_item_quantities([old])
            if not sources or not checked['valid'] or not old.get('qty_valid') or old.get('qty') != checked['value']:
                sources = [{'row': excel_row, 'qty_col': indices['Количество, шт.'] + 1,
                            'qty_raw': checked['raw'], 'qty_value': checked['value'],
                            'qty_valid': checked['valid'], 'qty_error': checked['error'],
                            'qty_edited': False, 'normalized': True}]
            row_id = str(get('Идентификатор позиции')).strip() or 'flat-%d' % excel_row
            if row_id in used_ids:
                raise ValueError('В рабочем Excel повторяется идентификатор позиции: %s.' % row_id)
            used_ids.add(row_id)
            path_value = str(get('Путь SYM')).strip()
            old_path = str(provenance.get('server_path') or provenance.get('project_path') or '')
            confirmed_path = str(provenance.get('confirmed_path') or '')
            project_path = path_value
            lookup_name = str(provenance.get('lookup_name') or '')
            old_name = (provenance.get('corrected_name') or provenance.get('confirmed_name') or
                        ntpath.splitext(ntpath.basename(old_path))[0] or original)
            # Old writers prepended LR to an already selected LS filename.
            # Repair only that provable artifact; genuine visible edits still
            # invalidate their old path below.
            if path_value == old_path and _lr(old_name).upper().startswith('LS ') and (
                    _lr(corrected).casefold() == ('LR ' + _lr(old_name)).casefold()):
                corrected = _lr(old_name)
                if _lr(lookup_name).casefold() == ('LR ' + corrected).casefold():
                    lookup_name = corrected
            if path_value == old_path and project_model.part_identity(corrected) != project_model.part_identity(old_name):
                # A visible name edit invalidates the previous choice even when
                # the original position never had a bound SYM path.
                path_value, confirmed_path, project_path = '', '', ''
                lookup_name = corrected
            elif path_value != old_path:
                confirmed_path = path_value  # also honour an explicit cleared path
                if not path_value:
                    lookup_name = corrected
            elif not path_value and project_model.part_identity(corrected) != project_model.part_identity(original):
                lookup_name = corrected
            item = {'row_id': row_id, 'group_key': key, 'excel_name': original,
                    'original_lr': provenance.get('original_lr') or original,
                    'part_name': corrected, 'server_name': corrected, 'server_path': path_value,
                    'confirmed_path': confirmed_path, 'project_path': project_path, 'lookup_name': lookup_name,
                    'confirmed_name': str(provenance.get('confirmed_name') or corrected) if confirmed_path else '',
                    'qty': checked['value'] or checked['raw'] or '—', 'qty_sources': sources,
                    'lr_sources': copy.deepcopy(provenance.get('lr_sources') or [{'row': excel_row, 'position': 0, 'name': original}]),
                    'qty_valid': checked['valid'], 'qty_error': checked['error'], 'qty_raw': checked['raw'],
                    'status': 'Ожидает проверки', 'resolution_state': 'pending', 'found_path': None,
                    'note': str(get('Замечание')), 'attributes': copy.deepcopy(provenance.get('attributes') or {}),
                    'duplicate_decision': provenance.get('duplicate_decision') or '',
                    'scoped_assignment': bool(provenance.get('scoped_assignment')),
                    'requires_common_symbol': bool(provenance.get('requires_common_symbol')),
                    'link_source': provenance.get('link_source') or '', 'flat_row': excel_row}
            quantity_validation.refresh_item_quantities([item])
            groups[key].append(item)
            source_rows.extend(sources)
            count += 1
            visible_name = str(get('Файл RNS')).strip()
            if visible_name:
                edited_names.setdefault(key, set()).add(project_model.validate_rns_name(visible_name))
        for key, wanted in edited_names.items():
            if len(wanted) != 1:
                raise ValueError('В строках одной группы указаны разные имена RNS.')
            chosen = next(iter(wanted))
            if chosen != names[key]:
                name_states[key] = project_model.make_rns_name_state(chosen, 'manual')
            names[key] = chosen
        meta = {'normalized': True, 'schema': SCHEMA, 'group_info': infos, 'rns_names': names,
                'rns_name_state': name_states,
                'rows': source_rows, 'col_serv': -1, 'source_file': properties.get('source_file') or '',
                'source_fingerprint': properties.get('source_fingerprint') or '', 'working_file': os.path.abspath(path),
                'working_signature': working_signature, 'working_fingerprint': working_signature['sha256']}
        return groups, count, str(properties.get('launch') or ''), meta
    finally:
        book.close()
