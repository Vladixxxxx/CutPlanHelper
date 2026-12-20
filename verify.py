import csv
import datetime
import logging
import os
import re
import shutil
import xml.etree.ElementTree as ET

from naming import clean_part_name, strip_bracket_note, lr_token
import config_store

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

def normalize_part_name(name):
    name = clean_part_name(name)
    name = strip_bracket_note(name)
    name = name.lower()
    name = name.replace('.sym', '')
    name = re.sub(r'\s+', ' ', name)
    while name.endswith(')') and name.count('(') < name.count(')'):
        name = name[:-1].strip()
    return name.strip()

def base_name(path):
    path = str(path or '').strip()
    return path.replace('\\', '/').split('/')[-1]

def localname(tag):
    if not isinstance(tag, str):
        return ''
    return tag.split('}')[-1]

def scan_folder(folder):
    '''Рекурсивно собирает xlsx/rns/drg папки проекта и всех подпапок.'''
    excel_files = []
    rns_files = []
    drg_files = []

    def onerror(err):
        logging.warning("Ошибка доступа при обходе %s: %s",
                        getattr(err, 'filename', ''), err)

    for root, dirs, files in os.walk(folder, onerror=onerror):
        dirs.sort()
        for f in sorted(files):
            if f.startswith('~$'):
                continue
            path = os.path.join(root, f)
            if not os.path.isfile(path):
                continue
            low = f.lower()
            if low.endswith('.xlsx'):
                excel_files.append(path)
            elif low.endswith('.rns'):
                rns_files.append(path)
            elif low.endswith('.drg'):
                drg_files.append(path)

    preferred = [p for p in excel_files if 'исправленн' in os.path.basename(p).lower()]
    if not preferred:
        preferred = [p for p in excel_files if 'перечень' in os.path.basename(p).lower()]
    if preferred:
        excel_files = preferred

    return {'excel': excel_files, 'rns': rns_files, 'drg': drg_files}

AL_RE = None

def is_aluminium(name, material=''):
    global AL_RE
    if AL_RE is None:
        import re as _re
        AL_RE = _re.compile(r'(алюмин|алюм\.|\bал\b|AISI\s*AL|\bAL\b|AMГ|АМГ|АД0|АД31)', _re.I)
    text = '%s %s' % (material or '', name or '')
    return bool(AL_RE.search(text))


def parse_excel_plan(filepath, skip_al=False):
    import excel_parser
    groups, added, launch_num, _meta = excel_parser.parse_excel(filepath)
    plan = {}
    notes = {}
    display_names = {}

    for group_key, items in groups.items():
        group_is_al = is_aluminium(group_key)
        for item in items:
            if skip_al and group_is_al:
                continue
            raw_name = item.get('part_name', '')
            key = normalize_part_name(raw_name)
            if not key:
                continue
            try:
                qty = int(item.get('qty', '0'))
            except (ValueError, TypeError):
                qty = 0

            plan[key] = plan.get(key, 0) + qty
            if key not in display_names:
                from naming import display_part_name
                display_names[key] = display_part_name(raw_name)

            note = item.get('note', '')
            if note:
                old = notes.get(key, '')
                notes[key] = (old + '; ' + note).strip('; ') if old else note

    return plan, notes, display_names, launch_num

def build_token_set(index):
    if not index:
        return None
    tokens = set()
    for key, value in index.items():
        names = [str(key)]
        paths = [value] if isinstance(value, str) else (value if isinstance(value, list) else [])
        names.extend(os.path.splitext(base_name(path))[0] for path in paths if isinstance(path, str))
        for name in names:
            token = lr_token(name)
            if token:
                tokens.add(token.lower())
    return tokens

def collect_issues(rows, token_set):
    issues = []
    ls_counts = {}
    for r in rows:
        if r['ls']:
            d = ls_counts.setdefault(r['material'], {})
            d[r['ls']] = d.get(r['ls'], 0) + 1

    seen_dup = set()
    for r in rows:
        ls = r['ls']
        lr = r['lr']

        if ls and (r['material'], ls) not in seen_dup:
            cnt = ls_counts.get(r['material'], {}).get(ls, 0)
            if cnt > 1:
                seen_dup.add((r['material'], ls))
                issues.append({
                    'row': r['row'], 'ls': ls, 'lr': lr,
                    'type': 'Дубль LS (разные извещения)', 'fix': '',
                    'note': 'встречается %d раз(а) в перечне' % cnt,
                })

        if not lr:
            if ls:
                issues.append({
                    'row': r['row'], 'ls': ls, 'lr': '',
                    'type': 'Нет LR', 'fix': 'LR ' + ls,
                    'note': 'в копию Excel записан LR из LS',
                })
            continue

        if ls and lr != ls:
            note = ''
            fix = ''
            if token_set is None:
                note = 'индекс сервера не загружен - проверьте вручную'
            elif lr in token_set and ls not in token_set:
                note = 'LR найден на сервере - оставлен как есть'
            elif ls in token_set and lr not in token_set:
                fix = 'LR ' + ls
                note = 'в копию Excel записан LR по номеру LS (файл найден на сервере)'
            else:
                note = 'оба варианта не найдены на сервере (или найдены оба) - проверьте вручную'

            issues.append({
                'row': r['row'], 'ls': ls, 'lr': lr,
                'type': 'LS ≠ LR', 'fix': fix, 'note': note,
            })
    return issues

def merged_top_left(ws):
    mapping = {}
    for rng in ws.merged_cells.ranges:
        mapping[(rng.min_row, rng.min_col, rng.max_row, rng.max_col)] = (rng.min_row, rng.min_col)
    return mapping


def safe_write(ws, row, col, value, merged=None):
    if merged is not None:
        target = None
        for (r1, c1, r2, c2), (tr, tc) in merged.items():
            if r1 <= row <= r2 and c1 <= col <= c2:
                target = (tr, tc)
                break
        if target is not None:
            ws.cell(row=target[0], column=target[1]).value = value
            return
    else:
        for rng in ws.merged_cells.ranges:
            if (rng.min_row <= row <= rng.max_row) and (rng.min_col <= col <= rng.max_col):
                ws.cell(row=rng.min_row, column=rng.min_col).value = value
                return
    ws.cell(row=row, column=col).value = value


def apply_fixes(src_path, dst_path, rows, col_serv, issues, name_replacements=None):
    if not HAS_OPENPYXL:
        raise RuntimeError("Библиотека openpyxl не установлена!")

    shutil.copy2(src_path, dst_path)
    wb = openpyxl.load_workbook(dst_path)
    ws = wb.active
    merged = merged_top_left(ws)
    rows_by_num = {r['row']: r for r in rows}

    for iss in issues:
        val = iss.get('fix', '')
        if not val: continue
        r = rows_by_num.get(iss['row'])
        if not r: continue
        col = r.get('lr_col') or col_serv
        if not col or col < 1: continue
        safe_write(ws, iss['row'], col, val, merged)

    if name_replacements:
        for r in rows:
            col = r.get('lr_col') or col_serv
            if not col or col < 1: continue
            cell_val = str(ws.cell(row=r['row'], column=col).value or '')
            if not cell_val: continue
            
            parts = cell_val.split(';')
            new_parts = []
            changed = False
            for p in parts:
                p_clean = clean_part_name(p)
                if p_clean in name_replacements:
                    new_p = p.replace(p_clean, name_replacements[p_clean])
                    new_parts.append(new_p)
                    changed = True
                else:
                    new_parts.append(p)
            if changed:
                safe_write(ws, r['row'], col, ';'.join(new_parts), merged)

    wb.save(dst_path)
    logging.info("Создана исправленная копия Excel: %s", dst_path)

def append_issues_log(launch, issues):
    if not issues: return None
    path = config_store.ISSUES_LOG_FILE
    exists = os.path.exists(path) and os.path.getsize(path) > 0
    date_str = datetime.datetime.now().strftime('%d.%m.%Y %H:%M')

    if not exists:
        f = open(path, 'w', encoding='utf-8-sig', newline='')
    else:
        f = open(path, 'a', encoding='utf-8', newline='')
    try:
        w = csv.writer(f, delimiter=';', lineterminator='\n')
        if not exists:
            w.writerow(['Дата', 'Запуск', 'LS', 'LR в Excel', 'LR исправленный', 'Проблема', 'Примечание'])
        for iss in issues:
            w.writerow([date_str, launch or '', iss['ls'], iss['lr'], iss['fix'], iss['type'], iss['note']])
    finally:
        f.close()
    logging.info("Журнал несоответствий дополнен: %s (записей: %d)", path, len(issues))
    return path

def parse_rns_file(path):
    items = []
    try:
        tree = ET.parse(path)
    except ET.ParseError:
        return items
    root = tree.getroot()

    for elem in root.iter():
        if localname(elem.tag) != 'Part': continue
        symbol = ''
        number = ''
        for child in elem:
            ln = localname(child.tag)
            if ln == 'Symbol': symbol = (child.text or '').strip()
            elif ln == 'Number': number = (child.text or '').strip()

        if not symbol: continue
        try:
            qty = int(float(number.replace(',', '.') or '0'))
        except ValueError:
            qty = 0
        bn = base_name(symbol)
        items.append({
            'key': normalize_part_name(bn),
            'display': clean_part_name(bn),
            'qty': qty,
            'source': os.path.basename(path),
        })
    return items

def _legacy_drg_records(root):
    """Choose one legacy inventory, never add its two representations together.

    QuotationInfo/Symbol and OrderText describe the SAME card. Structured Symbol
    counts own the legacy inventory; OrderText is only a fallback when no named
    Symbols exist. Select before filtering ignored identities or validating
    quantities, so an excluded/invalid primary inventory cannot activate its
    secondary copy. Both legacy inventories contain total quantities.
    """
    records = []
    for elem in root.iter():
        if localname(elem.tag) != 'Info' or '*.sym' not in (elem.get('name') or ''):
            continue
        for symbol in elem:
            if localname(symbol.tag) != 'Symbol':
                continue
            name = (symbol.get('name') or '').strip()
            if name:
                records.append((name, (symbol.get('count') or '').strip(), 'DRG count'))
    if records:
        return records
    for elem in root.iter():
        if localname(elem.tag) != 'OrderText':
            continue
        for match in re.finditer(r'Количество деталей:\s*([^=\n]+?\.sym)\s*=\s*(\d+)', elem.text or '', re.I):
            records.append((base_name(match.group(1)), match.group(2), 'DRG OrderText'))
    return records


def parse_drg_file(path):
    result = {'source': os.path.basename(path), 'number_sheets': 1, 'parts': []}
    try:
        tree = ET.parse(path)
    except ET.ParseError:
        return result
    root = tree.getroot()

    number_sheets = None
    for elem in root.iter():
        if localname(elem.tag) == 'NumberSheets':
            try: number_sheets = int(float((elem.text or '1').replace(',', '.').strip() or '1'))
            except ValueError: number_sheets = 1
            break
    if number_sheets is None:
        for elem in root.iter():
            if localname(elem.tag) == 'Attr' and (elem.get('name') or '').strip() == 'Number of sheets':
                try: number_sheets = int(float((elem.get('value') or '1').replace(',', '.').strip() or '1'))
                except ValueError: number_sheets = 1
                break
    if not number_sheets or number_sheets < 1: number_sheets = 1
    result['number_sheets'] = number_sheets

    for elem in root.iter():
        if localname(elem.tag) != 'Part': continue
        file_path = ''
        num_off = ''
        for child in elem:
            ln = localname(child.tag)
            if ln == 'FilePath': file_path = (child.text or '').strip()
            elif ln == 'NumOff': num_off = (child.text or '').strip()
        if not file_path: continue
        try: per_sheet = int(float(num_off.replace(',', '.') or '0'))
        except ValueError: per_sheet = 0
        qty = per_sheet * number_sheets
        bn = base_name(file_path)
        result['parts'].append({
            'key': normalize_part_name(bn),
            'display': clean_part_name(bn),
            'qty': qty, 'per_sheet': per_sheet, 'sheets': number_sheets,
        })

    if not result['parts']:
        for name, count, label in _legacy_drg_records(root):
            try:
                qty = int(count) if label == 'DRG OrderText' else int(float(count.replace(',', '.') or '0'))
            except ValueError:
                qty = 0
            result['parts'].append({
                'key': normalize_part_name(name), 'display': clean_part_name(name),
                'qty': qty, 'per_sheet': qty, 'sheets': number_sheets,
            })
    return result

def compare_folder(folder, index=None, target_rns_dir=None, name_replacements=None, skip_al=False):
    if not os.path.isdir(folder):
        raise ValueError("Папка не найдена:\n%s" % folder)
    files = scan_folder(folder)
    if not files['excel']:
        raise ValueError("В папке (и подпапках) нет Excel файла (.xlsx).")

    excel_path = files['excel'][0]
    base = os.path.basename(excel_path)
    corrected_file = None
    log_file = None
    issues = []

    fix_warning = ''
    if 'исправленн' not in base.lower() or name_replacements:
        try:
            import excel_parser
            _g, _a, launch0, meta = excel_parser.parse_excel(excel_path)
            token_set = build_token_set(index)
            issues = collect_issues(meta['rows'], token_set)

            dst_dir = target_rns_dir if target_rns_dir else folder
            os.makedirs(dst_dir, exist_ok=True)
            dst = os.path.join(dst_dir, os.path.splitext(base)[0] + '_исправленный.xlsx')

            apply_fixes(excel_path, dst, meta['rows'], meta['col_serv'], issues, name_replacements)
            corrected_file = dst

            if issues:
                log_file = append_issues_log(launch0, issues)
        except Exception as e:
            logging.error("Ошибка автоисправления Excel: %s", e)
            fix_warning = "Автоисправление Excel не выполнено: %s" % e
            issues = []

    plan_path = excel_path
    if corrected_file:
        plan_path = corrected_file

    plan, plan_notes, plan_display, launch_num = parse_excel_plan(plan_path, skip_al)

    rns_qty = {}
    rns_sources = {}
    display_names = dict(plan_display)

    for path in files['rns']:
        for item in parse_rns_file(path):
            key = item['key']
            rns_qty[key] = rns_qty.get(key, 0) + item['qty']
            rns_sources.setdefault(key, []).append(item['source'])
            if key not in display_names:
                display_names[key] = item['display']

    drg_qty = {}
    drg_sources = {}
    drg_info = []

    for path in files['drg']:
        info = parse_drg_file(path)
        drg_info.append({
            'file': info['source'], 'sheets': info['number_sheets'], 'parts': len(info['parts']),
        })
        for p in info['parts']:
            key = p['key']
            drg_qty[key] = drg_qty.get(key, 0) + p['qty']
            drg_sources.setdefault(key, []).append("%s (листов: %d)" % (info['source'], info['number_sheets']))
            if key not in display_names:
                display_names[key] = p['display']

    keys = sorted(set(plan.keys()) | set(rns_qty.keys()) | set(drg_qty.keys()))
    rows = []
    total_excel = total_rns = total_drg = 0
    ok = warn = error = 0
    has_rns = bool(files['rns'])

    for key in keys:
        p = plan.get(key, 0)
        r = rns_qty.get(key, 0)
        d = drg_qty.get(key, 0)
        diff = d - p

        total_excel += p
        total_rns += r
        total_drg += d

        if p == 0 and d == 0 and r > 0:
            status, level = 'Лишняя в RNS', 'warn'
        elif p == 0 and d > 0:
            status, level = 'Лишняя в DRG', 'error'
        elif d < p:
            status, level = ('Нет в DRG' if d == 0 else 'Недорасклад'), 'error'
        elif d > p:
            status, level = 'Излишек', 'error'
        else:
            if has_rns and r != p:
                status, level = 'OK, но RNS ≠ Excel', 'warn'
            else:
                status, level = 'OK', 'ok'

        if level == 'ok': ok += 1
        elif level == 'warn': warn += 1
        else: error += 1

        sources = []
        if rns_sources.get(key): sources.append('RNS: ' + ', '.join(sorted(set(rns_sources[key]))))
        if drg_sources.get(key): sources.append('DRG: ' + ', '.join(sorted(set(drg_sources[key]))))

        rows.append({
            'key': key, 'display': display_names.get(key, key),
            'excel': p, 'rns': r, 'drg': d, 'diff': diff,
            'status': status, 'level': level,
            'note': plan_notes.get(key, ''), 'sources': '; '.join(sources),
        })

    summary = {
        'excel': total_excel, 'rns': total_rns, 'drg': total_drg,
        'ok': ok, 'warn': warn, 'error': error, 'rows': len(rows),
        'excel_files': len(files['excel']), 'rns_files': len(files['rns']), 'drg_files': len(files['drg']),
    }

    return {
        'folder': folder, 'excel_file': os.path.basename(plan_path), 'launch': launch_num or '',
        'rns_files': [os.path.basename(x) for x in files['rns']], 'drg_files': [os.path.basename(x) for x in files['drg']],
        'drg_info': drg_info, 'rows': rows, 'summary': summary, 'issues': issues,
        'corrected_file': corrected_file, 'log_file': log_file or '',
        'fix_warning': fix_warning,
    }

def export_csv(result, filepath):
    s = result['summary']
    with open(filepath, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f, delimiter=';', lineterminator='\n')
        w.writerow(['Отчет проверки количества'])
        w.writerow(['Дата', datetime.datetime.now().strftime('%d.%m.%Y %H:%M:%S')])
        w.writerow(['Папка', result['folder']])
        w.writerow(['Excel', result['excel_file']])
        w.writerow(['Номер запуска', result['launch']])
        w.writerow(['RNS файлы', ', '.join(result['rns_files'])])
        w.writerow(['DRG файлы', ', '.join(result['drg_files'])])

        if result.get('corrected_file'):
            w.writerow(['Создана исправленная копия Excel', result['corrected_file']])
        if result.get('log_file'):
            w.writerow(['Журнал несоответствий', result['log_file']])
        if result.get('fix_warning'):
            w.writerow(['ВНИМАНИЕ', result['fix_warning']])

        if result.get('issues'):
            w.writerow([])
            w.writerow(['Несоответствия в перечне'])
            w.writerow(['Строка', 'LS', 'LR в Excel', 'LR исправленный', 'Проблема', 'Примечание'])
            for iss in result['issues']:
                w.writerow([iss['row'], iss['ls'], iss['lr'], iss['fix'], iss['type'], iss['note']])

        w.writerow([])
        for info in result.get('drg_info', []):
            w.writerow(['DRG лист', info['file'], 'листов: %d' % info['sheets'], 'деталей в файле: %d' % info['parts']])

        w.writerow([])
        w.writerow(['Деталь', 'Excel', 'RNS', 'DRG', 'Отклонение', 'Статус', 'Примечание', 'Источники'])
        for row in result['rows']:
            w.writerow([
                row['display'], row['excel'], row['rns'], row['drg'],
                row['diff'], row['status'], row['note'], row['sources']
            ])

        w.writerow([])
        w.writerow(['Итого Excel', s['excel']])
        w.writerow(['Итого RNS', s['rns']])
        w.writerow(['Итого DRG', s['drg']])
        w.writerow(['OK', s['ok']])
        w.writerow(['Предупреждения', s['warn']])
        w.writerow(['Ошибки', s['error']])