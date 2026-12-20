"""Operator-entered names and exact confirmed mapping storage.

Legacy descriptions/aliases remain readable. They are not promoted to future
exact-path confirmations, and unknown JSON fields survive every mutation.
"""
import copy
import difflib
import json
import logging
import os
import re
import threading
import time

import config_store
from naming import clean_part_name, strip_bracket_note

NAMES_FILE = os.path.join(config_store.DATA_DIR, 'sym_names.json')
CODE_RE = re.compile(r'^\d+(?:[.\-]\d+)*$')
TRUST_MANUAL = 'manual'
TRUST_CONFIRMED = 'confirmed'
TRUST_INNER = 'inner'
TRUST_AUTO = 'auto'
TRUST_GUESS = 'guess'
TRUST_WEIGHT = {TRUST_MANUAL: 100, TRUST_CONFIRMED: 80, TRUST_INNER: 60, TRUST_AUTO: 40, TRUST_GUESS: 10}
_STORE_LOCK = threading.RLock()


def canon_code(value):
    text = clean_part_name(value)
    text = re.sub(r'\[[^\[\]]*\]', '', text)
    text = re.sub(r'_\s*\d+(?:[-./]\d+)+\s*_?\s*$', '', text)
    text = strip_bracket_note(text).replace(',', '.')
    text = re.sub(r'\s+', '', text)
    text = re.sub(r'^(?:LS|LR)[-_\s]*', '', text, flags=re.I)
    return text.upper()


def memory_key(value):
    text = clean_part_name(value)
    match = re.match(r'^(.*?)\s*(?:\(\s*([^()]*)\s*\)|\[\s*([^\[\]]*)\s*\]|_\s*(\d+(?:[-./]\d+)+)\s*_?)\s*$', text)
    if not match:
        return canon_code(text)
    notice = next((part for part in match.groups()[1:] if part is not None), '')
    notice = re.sub(r'\s+', '', notice).upper().replace('–', '-').replace('—', '-')
    return '%s|%s' % (canon_code(match.group(1)), notice) if notice else canon_code(match.group(1))


def split_execution(code):
    match = re.match(r'^(.*?)-(\d{1,3})$', code)
    return (match.group(1), match.group(2)) if match else (code, '')


def is_code_like(text):
    return bool(text) and bool(CODE_RE.match(text))


def edit_distance(a, b):
    return int(round(difflib.SequenceMatcher(None, a, b).ratio() * 100))


def empty_store():
    return {'version': 3, 'entries': {}, 'aliases': {}, 'order': [], 'links': {}}


def _load_raw(strict=False):
    if not os.path.exists(NAMES_FILE):
        return empty_store()
    try:
        with open(NAMES_FILE, 'r', encoding='utf-8') as handle:
            data = json.load(handle)
        if not isinstance(data, dict):
            raise ValueError('Память имён должна быть JSON-объектом.')
        data.setdefault('version', 1)
        for field in ('entries', 'aliases', 'links'):
            data.setdefault(field, {})
            if not isinstance(data[field], dict):
                raise ValueError('Неподдерживаемый формат секции %s.' % field)
        data.setdefault('order', [])
        if not isinstance(data['order'], list):
            raise ValueError('Неподдерживаемый порядок памяти имён.')
        return data
    except Exception as error:
        logging.error('Ошибка чтения памяти имён: %s', error)
        if strict:
            raise
        return empty_store()


def _save_raw(data):
    try:
        config_store._atomic_write(NAMES_FILE, data, 2)
        return True
    except Exception as error:
        logging.error('Ошибка сохранения памяти имён: %s', error)
        return False


def load_entries():
    return copy.deepcopy(_load_raw().get('entries') or {})


def load_aliases():
    return copy.deepcopy(_load_raw().get('aliases') or {})


def load_links():
    return copy.deepcopy(_load_raw().get('links') or {})


def links_snapshot_complete():
    return _load_raw().get('links_snapshot_complete') is True


def save_links(links):
    with _STORE_LOCK:
        try:
            data = _load_raw(strict=True)
            data['links'] = copy.deepcopy(links or {})
            # The caller saved a complete snapshot, including any read-only legacy
            # overlay. This flag prevents a deliberately forgotten old link from
            # reappearing, without rewriting/deleting the old server_links file.
            data['links_snapshot_complete'] = True
            return _save_raw(data)
        except Exception as error:
            logging.error('Связи не сохранены: %s', error)
            return False


def get_entry(code):
    return copy.deepcopy(_load_raw()['entries'].get(memory_key(code)))


def remember_name(code, correct_name, source=TRUST_MANUAL, note=''):
    key = memory_key(code)
    if not key or not str(correct_name or '').strip():
        return None
    if source != TRUST_MANUAL:
        return get_entry(code)
    with _STORE_LOCK:
        try:
            data = _load_raw(strict=True)
            entry = copy.deepcopy(data['entries'].get(key) or {})
            entry.update(correct_name=str(correct_name).strip(), source=source,
                         updated=time.strftime('%Y-%m-%dT%H:%M:%S'), hits=int(entry.get('hits', 0)) + 1)
            if note:
                entry['note'] = note
            data['entries'][key] = entry
            if key not in data['order']:
                data['order'].append(key)
            return copy.deepcopy(entry) if _save_raw(data) else None
        except Exception as error:
            logging.error('Имя не сохранено: %s', error)
            return None


def forget_name(code):
    with _STORE_LOCK:
        try:
            data = _load_raw(strict=True)
            key = memory_key(code)
            data['entries'].pop(key, None)
            if key in data['order']:
                data['order'].remove(key)
            return _save_raw(data)
        except Exception as error:
            logging.error('Имя не удалено: %s', error)
            return False


def remember_alias(wrong, right):
    # Notices are independent exact links, not bare LR aliases.
    if '|' in memory_key(wrong):
        return True
    wrong, right = canon_code(wrong), canon_code(right)
    if not wrong or not right or wrong == right:
        return True
    with _STORE_LOCK:
        try:
            data = _load_raw(strict=True)
            old = data['aliases'].get(wrong)
            if old and old != right:
                conflicts = data.setdefault('alias_conflicts', {})
                values = conflicts.setdefault(wrong, [old])
                if right not in values:
                    values.append(right)
            else:
                data['aliases'][wrong] = right
            return _save_raw(data)
        except Exception as error:
            logging.error('Алиас не сохранён: %s', error)
            return False


def forget_alias(wrong):
    if '|' in memory_key(wrong):
        return True
    with _STORE_LOCK:
        try:
            data = _load_raw(strict=True)
            key = canon_code(wrong)
            data['aliases'].pop(key, None)
            data.get('alias_conflicts', {}).pop(key, None)
            return _save_raw(data)
        except Exception as error:
            logging.error('Алиас не удалён: %s', error)
            return False


def forget_record(code):
    """Atomically forget all three memory components for one LR+notice."""
    with _STORE_LOCK:
        try:
            from sym_links import load_links as load_link_snapshot, make_key
            data = _load_raw(strict=True)
            if data.get('links_snapshot_complete') is not True:
                data['links'] = load_link_snapshot()
            key = memory_key(code)
            data['entries'].pop(key, None)
            if key in data['order']:
                data['order'].remove(key)
            if '|' not in key:
                data['aliases'].pop(key, None)
                data.get('alias_conflicts', {}).pop(key, None)
            target = make_key(code)
            for old_key, entry in list(data['links'].items()):
                equivalent = old_key == target
                if isinstance(entry, dict) and entry.get('excel_name'):
                    equivalent = equivalent or make_key(entry['excel_name']) == target
                if '|' in str(old_key):
                    base, notice = str(old_key).split('|', 1)
                    equivalent = equivalent or make_key(base, notice) == target
                if equivalent:
                    data['links'].pop(old_key, None)
            data['links_snapshot_complete'] = True
            return _save_raw(data)
        except Exception as error:
            logging.error('Память не удалена: %s', error)
            return False


def resolve_alias(code):
    if '|' in memory_key(code):
        return canon_code(code)
    code, seen = canon_code(code), set()
    data = _load_raw()
    while code in data['aliases'] and code not in seen:
        if code in data.get('alias_conflicts', {}):
            return code
        seen.add(code)
        right = data['aliases'][code]
        if not isinstance(right, str):
            break
        code = right
    return code


def suggest(code, candidates, limit=5):
    code = canon_code(code)
    if not code:
        return []
    scored = []
    for candidate in candidates:
        value = canon_code(candidate)
        if not value or value == code:
            continue
        base_a, _exec_a = split_execution(code)
        base_b, _exec_b = split_execution(value)
        score = edit_distance(code, value)
        if base_a == base_b:
            score += 40
        if edit_distance(base_a, base_b) >= 90:
            score += 25
        if len(code) != len(value):
            score -= 10
        scored.append((score, value))
    scored.sort(key=lambda item: (-item[0], item[1]))
    return scored[:limit]


def diagnose(code, candidates):
    code = canon_code(code)
    result = {'code': code, 'kind': 'ок', 'reason': '', 'suggestions': []}
    if not code:
        result['kind'] = 'пусто'
        return result
    if any(canon_code(candidate) == code for candidate in candidates):
        result['kind'] = 'найден'
        return result
    suggestions = suggest(code, candidates)
    result['suggestions'] = [item[1] for item in suggestions]
    if not suggestions:
        result.update(kind='нет', reason='в папке нет похожих кодов')
        return result
    best = suggestions[0][1]
    if abs(len(best) - len(code)) == 1:
        reason = 'лишняя или пропущенная цифра: %s' % best
    elif split_execution(best)[0] == split_execution(code)[0]:
        reason = 'тот же код, но другое исполнение: %s' % best
    else:
        reason = 'похожий код: %s' % best
    result.update(kind='похоже', reason=reason)
    return result


TABLE_COLUMNS = [
    ('code', 'Код детали', 150), ('correct_name', 'Правильное имя', 200),
    ('thickness', 'Толщ.', 55), ('long_side', 'Длина', 65), ('short_side', 'Ширина', 65),
    ('area_mm2', 'Площадь', 80), ('cycle_time', 'Цикл, мин', 75), ('weight', 'Масса, кг', 75),
    ('priority', 'Приор.', 55), ('orient', 'Ориент.', 55), ('material', 'Материал', 90),
    ('strategy', 'Стратегия', 130), ('workflow_status', 'Статус', 70), ('localized', 'Локал.', 50),
    ('folder', 'Папка', 50), ('file_name', 'Файл', 240), ('trust', 'Источник имени', 90),
]


def build_table(rows):
    entries, table = load_entries(), []
    for row in rows:
        stem = row.get('stem') or os.path.splitext(os.path.basename(row.get('path', '')))[0]
        code = canon_code(stem)
        # Self-contained metadata transformation (also used by isolated AST clients).
        match = re.match(r'^(.*?)\s*(?:\(\s*([^()]*)\s*\)|\[\s*([^\[\]]*)\s*\]|_\s*(\d+(?:[-./]\d+)+)\s*_?)\s*$', stem)
        notice = next((part for part in match.groups()[1:] if part is not None), '') if match else ''
        notice = re.sub(r'\s+', '', notice).upper().replace('–', '-').replace('—', '-')
        key = code + '|' + notice if notice else code
        inner, entry = row.get('inner_name') or '', entries.get(key) or {}
        if entry.get('correct_name'):
            name, trust = entry['correct_name'], entry.get('source', TRUST_MANUAL)
        elif inner and canon_code(inner) != code:
            name, trust = inner, TRUST_INNER
        else:
            name, trust = '', ''
        record = dict(row, code=code, notice=notice, memory_key=key,
                      correct_name=name, trust=trust, stored_name=stem, inner_name=inner,
                      mismatch=bool(name and canon_code(name) != code),
                      folder=os.path.basename(os.path.dirname(row.get('path', ''))))
        table.append(record)
    table.sort(key=lambda record: (record['code'], record['notice'], record.get('path', '').lower()))
    return table


def apply_memory(rows, remember=True):
    # Kept for compatibility: showing/parsing a file never teaches confirmed memory.
    return build_table(rows)


def audit(table, aliases=None, links=None, availability=None):
    """Metadata-only audit. Same code in different folders is informational."""
    aliases = aliases if aliases is not None else load_aliases()
    codes, issues, duplicates = set(record['code'] for record in table), [], {}
    for record in table:
        code = record['code']
        if code in aliases and not record.get('notice'):
            issues.append({'kind': 'алиас', 'code': code, 'text': 'старый алиас: %s' % aliases[code],
                           'suggestions': [aliases[code]], 'severity': 'info'})
        inner = record.get('inner_name')
        if inner and canon_code(inner) != code:
            issues.append({'kind': 'имя внутри не совпадает', 'code': code,
                           'text': 'внутри файла: %s' % inner, 'suggestions': [canon_code(inner)],
                           'severity': 'warning', 'path': record.get('path', '')})
        if os.path.splitext(record.get('file_name', ''))[1].lower() != '.sym':
            issues.append({'kind': 'неверное расширение', 'code': code, 'text': 'Ожидается .sym',
                           'suggestions': [], 'severity': 'warning', 'path': record.get('path', '')})
        duplicates.setdefault((code, record.get('notice', '')), []).append(record)
        base, execution = split_execution(code)
        if execution and base not in codes:
            issues.append({'kind': 'нет родителя', 'code': code, 'text': 'исполнение -%s без %s' % (execution, base),
                           'suggestions': [base], 'severity': 'info'})
    for (code, notice), records in sorted(duplicates.items()):
        if len(records) > 1:
            issues.append({'kind': 'дубликат', 'code': code, 'notice': notice,
                           'text': 'Путей с этим кодом: %d; разные папки сами по себе не ошибка.' % len(records),
                           'suggestions': [], 'severity': 'info'})
    for key, entry in (links or {}).items():
        if not isinstance(entry, dict):
            continue
        variants = entry.get('variants')
        variants = [v for v in variants if isinstance(v, dict)] if isinstance(variants, list) else [entry]
        confirmed_by_path = {}
        for variant in variants:
            path = variant.get('server_path')
            if (variant.get('source') == 'manual' and isinstance(path, str) and path
                    and variant.get('confirmed') is not False and os.path.splitext(path)[1].lower() == '.sym'):
                confirmed_by_path.setdefault(os.path.normcase(os.path.normpath(path)), variant)
        confirmed = list(confirmed_by_path.values())
        code, _separator, notice = str(key).partition('|')
        if len(confirmed) > 1:
            issues.append({'kind': 'несколько подтверждений', 'code': code, 'notice': notice,
                           'memory_key': key, 'text': 'Для LR + извещения подтверждено путей: %d. Нужен выбор строки.' % len(confirmed),
                           'suggestions': [v.get('server_name', '') for v in confirmed], 'severity': 'warning'})
        elif not confirmed:
            issues.append({'kind': 'не подтверждено', 'code': code, 'notice': notice, 'memory_key': key,
                           'text': 'Старая подсказка не является ручным подтверждением точного пути.',
                           'suggestions': [], 'severity': 'info'})
        for variant in confirmed:
            path = variant['server_path']
            state = (availability or {}).get(os.path.normcase(os.path.normpath(path)))
            if isinstance(state, dict) and state.get('available') is False:
                issues.append({'kind': 'подтверждённый путь недоступен', 'code': code, 'notice': notice,
                               'memory_key': key, 'path': path, 'text': state.get('error') or path,
                               'suggestions': [], 'severity': 'warning'})
    return issues


def explain_missing(code, table):
    info = diagnose(code, [record['code'] for record in table])
    by_code = {}
    for record in table:
        by_code.setdefault(record['code'], record)
    details = []
    for candidate in info['suggestions'][:3]:
        record = by_code.get(candidate)
        if record:
            details.append({'code': candidate, 'name': record.get('correct_name') or record.get('stem', ''),
                            'file_name': record.get('file_name', ''), 'folder': record.get('folder', ''),
                            'thickness': record.get('thickness'), 'long_side': record.get('long_side'),
                            'short_side': record.get('short_side')})
    info['details'] = details
    return info


def find_code(code, table):
    pair = memory_key(code)
    notice = pair.split('|', 1)[1] if '|' in pair else ''
    aliased = resolve_alias(code)
    matches = [record for record in table if record['code'] == aliased and (not notice or record.get('notice') == notice)]
    if len(matches) == 1:
        return matches[0]
    if matches or notice:
        return None
    guess = suggest(aliased, [record['code'] for record in table], limit=1)
    if guess and guess[0][0] >= 85:
        matches = [record for record in table if record['code'] == guess[0][1]]
        return matches[0] if len(matches) == 1 else None
    return None
