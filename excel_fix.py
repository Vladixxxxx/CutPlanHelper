import logging
import os
import re
import shutil
import tempfile

from naming import clean_part_name
from quantity_validation import validate_quantity

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

from excel_parser import fix_excel_archive

SUFFIX = '_исправленный_программа'


def make_target_path(source_path, suffix=SUFFIX):
    folder = os.path.dirname(os.path.abspath(source_path))
    stem, ext = os.path.splitext(os.path.basename(source_path))
    if stem.endswith(suffix):
        return os.path.join(folder, stem + ext)
    return os.path.join(folder, stem + suffix + ext)

def _split_segments(value):
    segments = []
    start = depth = 0
    for pos, char in enumerate(value):
        if char in '([':
            depth += 1
        elif char in ')]':
            depth = max(0, depth - 1)
        elif char == ';' and depth == 0:
            segments.append(value[start:pos])
            start = pos + 1
    segments.append(value[start:])
    return segments


def _lr_cell_value(server_name, original, with_prefix=True):
    """Replace one LR segment, retaining its spacing and annotation suffix."""
    server_name = clean_part_name(server_name or '')
    if not server_name:
        return None
    original = str(original or '')
    match = re.match(r'^(\s*)(LR\b\s*)(.*?)(\s*)$', original, re.I | re.S)
    if match:
        leading, prefix, body, trailing = match.groups()
    else:
        leading, body, trailing = re.match(r'^(\s*)(.*?)(\s*)$', original, re.S).groups()
        prefix = 'LR ' if with_prefix else ''
    if not with_prefix:
        prefix = ''
    note = re.search(r'\s*[\(\[].*$', body, re.S)
    tail = body[note.start():] if note else ''
    old_name = body[:note.start()].strip() if note else body.strip()
    if server_name == old_name:
        return original
    if tail and not server_name.endswith(tail.strip()):
        server_name += tail
    return leading + prefix + server_name + trailing


def _rewrite_lr_cell(original, resolver):
    segments = _split_segments(original)
    rewritten = []
    unresolved = []
    found = 0
    for segment in segments:
        if not re.match(r'^\s*LR\b', segment, re.I):
            rewritten.append(segment)
            continue
        found += 1
        name = clean_part_name(segment)
        resolved = resolver(name)
        replacement = _lr_cell_value(resolved, segment) if resolved else None
        if replacement is None:
            unresolved.append(name)
            rewritten.append(segment)
        else:
            rewritten.append(replacement)
    return ';'.join(rewritten), found, unresolved


def _same_file(source, target):
    if os.path.normcase(os.path.abspath(source)) == os.path.normcase(os.path.abspath(target)):
        return True
    try:
        return os.path.samefile(source, target)
    except OSError:
        return False


def _save_with_backup(wb, target):
    folder = os.path.dirname(os.path.abspath(target))
    tmp = None
    backup = None
    try:
        with tempfile.NamedTemporaryFile(prefix='.excel-fix-', suffix='.xlsx',
                                         dir=folder, delete=False) as f:
            tmp = f.name
        wb.save(tmp)
        with open(tmp, 'r+b') as f:
            f.flush()
            os.fsync(f.fileno())
        if os.path.exists(target):
            with tempfile.NamedTemporaryFile(
                    mode='wb', prefix=os.path.basename(target) + '.', suffix='.bak',
                    dir=folder, delete=False) as out:
                backup = out.name
                try:
                    with open(target, 'rb') as old:
                        shutil.copyfileobj(old, out)
                    out.flush()
                    os.fsync(out.fileno())
                except Exception:
                    # Close before deleting a failed backup on Windows.
                    out.close()
                    try:
                        os.remove(backup)
                    except OSError:
                        pass
                    raise
        os.replace(tmp, target)
        return backup
    finally:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def _find_lr_column(sheet):
    for row in range(1, 60):
        for col in range(1, sheet.max_column + 1):
            val = str(sheet.cell(row=row, column=col).value or '').strip().lower()
            if 'кол-во по запуску' in val or 'запуску, шт' in val:
                return col
    return -1


def _prepare_quantity_changes(quantity_changes):
    if quantity_changes is None:
        return []
    if isinstance(quantity_changes, (str, bytes, dict)):
        raise ValueError('Правки количества должны быть списком записей row/col/value.')
    try:
        quantity_changes = list(quantity_changes)
    except TypeError:
        raise ValueError('Правки количества должны быть списком записей row/col/value.')
    prepared = {}
    for change in quantity_changes:
        if not isinstance(change, dict):
            raise ValueError('Каждая правка количества должна содержать row, col и value.')
        coords = {}
        for field, label, limit in (('row', 'строки', 1048576), ('col', 'столбца', 16384)):
            result = validate_quantity(change.get(field))
            if not result['valid']:
                raise ValueError('Неверный номер %s для правки количества: %s' % (label, result['error']))
            number = int(result['value'])
            if number > limit:
                raise ValueError('Номер %s находится вне диапазона Excel.' % label)
            coords[field] = number
        quantity = validate_quantity(change.get('value'))
        if not quantity['valid']:
            raise ValueError('Строка %d: %s' % (coords['row'], quantity['error']))
        key = (coords['row'], coords['col'])
        value = int(quantity['value'])
        if key in prepared and prepared[key]['value'] != value:
            raise ValueError('Противоречивые правки количества в ячейке (%d, %d).' % key)
        prepared.setdefault(key, dict(coords, value=value))
    return list(prepared.values())


def _reject_merged_quantity_cells(sheet, changes):
    for change in changes:
        for merged in sheet.merged_cells.ranges:
            if (merged.min_row <= change['row'] <= merged.max_row
                    and merged.min_col <= change['col'] <= merged.max_col):
                raise ValueError('Количество в объединённой ячейке %s нельзя исправить автоматически.' % merged)


def write_fixed_excel(source_path, rows_info, resolver, target_path=None, quantity_changes=None):
    if not HAS_OPENPYXL:
        raise RuntimeError("Библиотека openpyxl не установлена!")
    prepared_quantities = _prepare_quantity_changes(quantity_changes)

    if target_path is None:
        target_path = make_target_path(source_path)

    if _same_file(source_path, target_path):
        raise ValueError("Исправленный файл не должен совпадать с исходным.")

    fixed, temp = fix_excel_archive(source_path)
    result = {
        'target': target_path,
        'changed': [],
        'unchanged': 0,
        'skipped': [],
        'backup': None,
        'quantity_changed': [],
    }
    wb = None

    try:
        wb = openpyxl.load_workbook(fixed)
        sheet = wb.active
        _reject_merged_quantity_cells(sheet, prepared_quantities)
        marker = PatternFill('solid', fgColor='FFF59D')
        bold = Font(bold=True)

        for info in rows_info or []:
            row = info.get('row')
            col = info.get('lr_col')
            if not row or not col:
                result['skipped'].append({'row': row, 'reason': 'нет LR'})
                continue
            cell = sheet.cell(row=row, column=col)
            original = str(cell.value if cell.value is not None
                           else info.get('lr_cell') or info.get('lr') or '')
            value, found, unresolved = _rewrite_lr_cell(original, resolver)
            if not found:
                result['skipped'].append({'row': row, 'reason': 'нет LR'})
                continue
            for name in unresolved:
                result['skipped'].append({'row': row, 'original': name,
                                          'reason': 'нет связи с сервером'})
            if value == original:
                if not unresolved:
                    result['unchanged'] += 1
                continue
            # Assigning only the value retains font/fill/border/alignment/style.
            cell.value = value
            result['changed'].append({
                'row': row, 'col': col,
                'old': original, 'new': value,
            })

        for change in prepared_quantities:
            cell = sheet.cell(row=change['row'], column=change['col'])
            original = cell.value
            value = change['value']
            # bool True compares equal to1 but must still become a numeric cell.
            if type(original) is int and original == value:
                continue
            cell.value = value
            result['quantity_changed'].append({
                'row': change['row'], 'col': change['col'],
                'old': original, 'new': value,
            })

        header_row = None
        for row in range(1, 60):
            for col in range(1, sheet.max_column + 1):
                val = str(sheet.cell(row=row, column=col).value or '').strip().lower()
                if 'кол-во по запуску' in val or 'запуску, шт' in val:
                    header_row = row
                    break
            if header_row:
                break

        note_row = (header_row or 1) + 1
        note_cell = sheet.cell(row=max(note_row, 1), column=sheet.max_column + 1)
        note_cell.value = 'ИМЕНА ПРИВЕДЕНЫ К ФАЙЛАМ НА СЕРВЕРЕ'
        note_cell.font = bold
        note_cell.fill = marker

        result['backup'] = _save_with_backup(wb, target_path)
    finally:
        if wb is not None:
            wb.close()
        if temp and os.path.exists(temp):
            try:
                os.remove(temp)
            except OSError:
                pass

    result['total'] = len(rows_info or [])
    return result