import logging
import os
import re
import tempfile
import zipfile

from naming import (
    clean_part_name,
    is_tti,
    ls_token,
    lr_token,
    append_note,
    DUP_NOTE,
    parse_material_row,
    is_material_header,
)
from quantity_validation import validate_quantity, refresh_item_quantities

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

def fix_excel_archive(filepath):
    temp_path = None
    try:
        with zipfile.ZipFile(filepath, 'r') as zin:
            if 'xl/SharedStrings.xml' not in zin.namelist():
                return filepath, None
            temp_fd, temp_path = tempfile.mkstemp(suffix='.xlsx')
            os.close(temp_fd)

            with zipfile.ZipFile(temp_path, 'w') as zout:
                for item in zin.infolist():
                    buffer = zin.read(item.filename)
                    if item.filename == 'xl/SharedStrings.xml':
                        item.filename = 'xl/sharedStrings.xml'
                    zout.writestr(item, buffer)

        # Both archives must close successfully before transferring ownership.
        return temp_path, temp_path
    except Exception as error:
        logging.warning('Не удалось исправить архив Excel %s: %s; используется исходный файл.',
                        filepath, error)
        if temp_path is not None:
            try:
                os.remove(temp_path)
            except FileNotFoundError:
                pass
            except OSError as cleanup_error:
                logging.warning('Не удалось удалить временный архив Excel %s после ошибки %s: %s',
                                temp_path, filepath, cleanup_error)
        return filepath, None

def parse_launch_number(sheet):
    for row in range(1, 10):
        for col in range(1, sheet.max_column + 1):
            value = sheet.cell(row=row, column=col).value
            val = str(value if value is not None else '')
            if 'запуск в производство' in val.lower():
                m = re.search(r'№\s*(\d+)', val)
                if m:
                    return m.group(1)
    return None

def parse_excel(filepath, preserve_positions=False):
    '''Возвращает (groups, added, launch_num, meta).'''
    if not HAS_OPENPYXL:
        raise RuntimeError("Библиотека openpyxl не установлена!")

    from project_excel import read_project_excel
    normalized = read_project_excel(filepath)
    if normalized is not None:
        return normalized

    fixed, temp = fix_excel_archive(filepath)

    try:
        wb = openpyxl.load_workbook(fixed, data_only=True)
        sheet = wb.active
        launch_num = parse_launch_number(sheet)

        col_qty = col_tech = col_serv = -1

        for row in range(1, 60):
            for col in range(1, sheet.max_column + 1):
                value = sheet.cell(row=row, column=col).value
                val = str(value if value is not None else "").strip().lower()

                if 'кол-во по запуску' in val or 'запуску, шт' in val:
                    col_qty = col
                elif 'технологической' in val or 'инструкции' in val:
                    col_tech = col
                elif 'сервисные' in val and col_serv == -1:
                    col_serv = col

            if col_qty != -1 and col_tech != -1 and col_serv != -1:
                break

        if col_qty == -1:
            raise ValueError("Не найден столбец 'Кол-во по Запуску, шт.'")

        current_material = "Неизвестный материал"
        current_material_row = None
        group_info = {}
        records = []
        rows_info = []
        ls_counts = {}

        max_col = sheet.max_column
        grid = sheet.iter_rows(min_row=1, max_row=sheet.max_row,
                               min_col=1, max_col=max_col, values_only=True)
        for row_idx, raw_row in enumerate(grid, 1):
            row_values = [str(v if v is not None else "").strip() for v in raw_row]
            row_lower = " ".join(row_values).lower()
            raw_qty = raw_row[col_qty - 1] if col_qty - 1 < len(raw_row) else None

            ls_cell = None
            lr_cell = None
            lr_col = None

            for cidx, v in enumerate(row_values, 1):
                if ls_cell is None and ls_token(v):
                    ls_cell = v
                if lr_cell is None and lr_token(v):
                    lr_cell = v
                    lr_col = cidx
                if ls_cell is not None and lr_cell is not None:
                    break

            if lr_cell is None and ls_cell is None:
                if ((raw_qty is None or (isinstance(raw_qty, str) and not raw_qty.strip()))
                        and is_material_header(row_lower)):
                    material_values = [v for v in row_values if is_material_header(v)]
                    if material_values:
                        material_values.sort(key=len, reverse=True)
                        current_material = material_values[0]
                        current_material_row = row_idx
                continue

            quantity = validate_quantity(raw_qty)
            qty = quantity['value'] if quantity['valid'] else quantity['raw'] or '—'
            tech_val = row_values[col_tech - 1] if (col_tech != -1 and col_tech - 1 < len(row_values)) else ""
            tech_status = "С ТТИ" if is_tti(tech_val) else "БЕЗ ТТИ"

            gk = f"{current_material}  |  {tech_status}"
            if gk not in group_info:
                info = parse_material_row(current_material, tech_status == "С ТТИ")
                info['material_row'] = current_material_row
                group_info[gk] = info
            ls_tok = ls_token(ls_cell) if ls_cell else ""
            lr_tok = lr_token(lr_cell) if lr_cell else ""

            if ls_tok:
                ls_counts.setdefault(current_material, {})
                ls_counts[current_material][ls_tok] = ls_counts[current_material].get(ls_tok, 0) + 1

            lr_raw = raw_row[lr_col - 1] if lr_col else None
            row_info = {
                'row': row_idx,
                'ls': ls_tok,
                'lr': lr_tok,
                'lr_cell': str(lr_raw if lr_raw is not None else ''),
                'lr_col': lr_col,
                'material': current_material,
                'qty_col': col_qty,
                'qty_raw': quantity['raw'],
                'qty_value': quantity['value'],
                'qty_valid': quantity['valid'],
                'qty_error': quantity['error'],
                'qty_edited': False,
            }
            rows_info.append(row_info)

            note = ""
            missing_lr = lr_cell is None
            if missing_lr:
                if not ls_tok:
                    continue
                # A is part of the drawing identity: never look up a bare LR.
                from naming import is_lettered_code
                lr_cell = ('LS ' if is_lettered_code(ls_tok) else 'LR ') + ls_tok
                note = "НЕТ LR (взят из Дец.№)"
            else:
                if ls_tok and lr_tok and ls_tok != lr_tok:
                    note = "LS ≠ LR!"

            for lr_position, part in enumerate(lr_cell.split(';')):
                part = part.strip()
                if lr_token(part) or (missing_lr and ls_token(part)):
                    name = part if missing_lr and ls_token(part) else clean_part_name(part)
                    if name:
                        records.append({
                            'gk': gk,
                            'lr_position': lr_position,
                            'name': name,
                            'qty': qty,
                            'qty_valid': quantity['valid'],
                            'qty_error': quantity['error'],
                            'qty_raw': quantity['raw'],
                            'qty_source': row_info,
                            'note': note,
                            'ls_tok': ls_tok,
                            'mat_key': current_material,
                        })

        groups = {}
        added = 0

        def add_part(rec, note):
            nonlocal added
            items = groups.setdefault(rec['gk'], [])
            if rec['qty_valid'] and not preserve_positions:
                for it in items:
                    if it['part_name'] == rec['name'] and it['qty_valid']:
                        it['qty_sources'].append(rec['qty_source'])
                        it['note'] = append_note(it.get('note', ''), DUP_NOTE)
                        if note:
                            it['note'] = append_note(it['note'], note)
                        return
            # An invalid row never disappears inside a valid/invalid aggregate.
            items.append({
                'part_name': rec['name'],
                'qty': rec['qty'],
                'note': note,
                'status': 'Ожидает проверки',
                'found_path': None,
                'qty_valid': rec['qty_valid'],
                'qty_error': rec['qty_error'],
                'qty_raw': rec['qty_raw'],
                'qty_sources': [rec['qty_source']],
                'lr_sources': [{'row': rec['qty_source']['row'], 'position': rec['lr_position'],
                                'name': rec['name']}],
            })
            added += 1

        for rec in records:
            note = rec['note']
            if rec['ls_tok'] and ls_counts.get(rec['mat_key'], {}).get(rec['ls_tok'], 0) > 1:
                note = append_note(note, DUP_NOTE)
            add_part(rec, note)
        for items in groups.values():
            refresh_item_quantities(items)

        meta = {'rows': rows_info, 'col_serv': col_serv,
                'group_info': {key: group_info[key] for key in groups}}
        return groups, added, launch_num, meta

    finally:
        if temp and os.path.exists(temp):
            try:
                os.remove(temp)
            except OSError:
                pass