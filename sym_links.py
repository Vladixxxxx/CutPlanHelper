"""Notice-qualified, operator-confirmed Excel/LR → exact SYM mappings.

Snapshots and indexes are only hints. New persistent memory is written solely by
an explicit manual confirmation, and conflicting confirmations retain variants.
"""
import copy
import json
import logging
import ntpath
import os
import re
import time

import config_store
import file_index
import naming
import sym_names
from naming import clean_part_name, strip_bracket_note
from sym_names import canon_code

LEGACY_FILE = os.path.join(config_store.DATA_DIR, 'server_links.json')
SOURCE_MANUAL = 'manual'
SOURCE_SYM_BASE = 'sym_base'
SOURCE_INDEX = 'index'
SOURCE_AUTO = 'auto'
SOURCE_EXEC = 'execution'
SOURCE_LOCAL = 'local'
SOURCE_LABEL = {SOURCE_MANUAL: 'подтверждено вручную', SOURCE_SYM_BASE: 'старая подсказка базы',
                SOURCE_INDEX: 'из каталога', SOURCE_AUTO: 'автоматическая подсказка',
                SOURCE_EXEC: 'подсказка исполнения', SOURCE_LOCAL: 'из дополнительной папки'}
WEIGHT = {SOURCE_MANUAL: 100, SOURCE_SYM_BASE: 70, SOURCE_INDEX: 50,
          SOURCE_AUTO: 20, SOURCE_EXEC: 30, SOURCE_LOCAL: 60}
EXTRA_RE = re.compile(r'^(.*?)\s*(?:\(\s*([^()]*)\s*\)|\[\s*([^\[\]]*)\s*\]|_\s*(\d+(?:[-./]\d+)+)\s*_?)\s*$')
EXEC_RE = re.compile(r'^(.*?)-(\d{1,3})$')


def split_extra(code):
    code = str(code or '').split(';', 1)[0].strip()
    if code.lower().endswith('.sym'):
        code = code[:-4].strip()
    match = EXTRA_RE.match(code)
    if match:
        extra = next((value for value in match.groups()[1:] if value is not None), '')
        return match.group(1).strip(), extra.strip()
    return code, ''


def make_key(code, extra=''):
    base, extra_from_code = split_extra(code)
    notice = str(extra or extra_from_code or '').strip().strip('()[]_').strip()
    notice = re.sub(r'\s+', '', notice).upper().replace('–', '-').replace('—', '-')
    return '%s|%s' % (canon_code(base), notice)


def key_of(code):
    return tuple(make_key(code).split('|', 1))


def _empty():
    return {'version': 1, 'links': {}}


def _migrate():
    """Explicit legacy migration API; normal reads never invoke it."""
    if not os.path.exists(LEGACY_FILE):
        return
    try:
        with open(LEGACY_FILE, 'r', encoding='utf-8') as handle:
            data = json.load(handle)
        old = data.get('links') if isinstance(data, dict) else None
        if not isinstance(old, dict):
            logging.warning('Неизвестный формат старой базы связей: %s; файл сохранён.', LEGACY_FILE)
            return
        if old:
            merged = sym_names.load_links()
            for key, entry in old.items():
                merged.setdefault(key, entry)
            if not sym_names.save_links(merged):
                raise OSError('Не удалось сохранить мигрированные связи; старый файл сохранён.')
        # Only this explicitly requested migration removes the verified legacy file.
        os.remove(LEGACY_FILE)
    except Exception as error:
        logging.error('Ошибка переноса старых связей: %s', error)


def load_links():
    links = sym_names.load_links()
    # Backward-compatible, read-only overlay. Unknown records remain untouched.
    complete = getattr(sym_names, 'links_snapshot_complete', lambda: False)()
    if not complete and os.path.exists(LEGACY_FILE):
        try:
            with open(LEGACY_FILE, 'r', encoding='utf-8') as handle:
                old = json.load(handle)
            if isinstance(old, dict) and isinstance(old.get('links'), dict):
                for key, entry in old['links'].items():
                    links.setdefault(key, copy.deepcopy(entry))
        except Exception as error:
            logging.warning('Старая база связей не прочитана: %s', error)
    return links


def _save(links):
    return sym_names.save_links(links)


def _path_key(path):
    return ntpath.normcase(ntpath.normpath(str(path or '')))


def entry_variants(entry, manual_only=False):
    """Pure detached variants; a legacy manual exact path is still readable."""
    if not isinstance(entry, dict):
        return []
    raw = entry.get('variants')
    raw = raw if isinstance(raw, list) else [entry]
    output, seen = [], set()
    for variant in raw:
        if not isinstance(variant, dict):
            continue
        path = str(variant.get('server_path') or '').strip()
        is_manual = (variant.get('source') == SOURCE_MANUAL and bool(path)
                     and variant.get('confirmed') is not False
                     and ntpath.splitext(path)[1].lower() == '.sym')
        if manual_only and not is_manual:
            continue
        if not path and not variant.get('server_name'):
            continue
        identity = ('path', _path_key(path)) if path else ('name', str(variant.get('server_name')).casefold())
        if identity in seen:
            continue
        seen.add(identity)
        detached = copy.deepcopy(variant)
        detached.pop('variants', None)
        if is_manual:
            detached['confirmed'] = True
        output.append(detached)
    return output


def _snapshot_entry(excel_name, links, extra=''):
    key, matches = make_key(excel_name, extra), []
    for old_key, candidate in links.items():
        if not isinstance(candidate, dict):
            continue
        equivalent = old_key == key
        old_name = candidate.get('excel_name')
        if old_name and make_key(old_name) == key:
            equivalent = True
        if '|' in str(old_key):
            base, notice = str(old_key).split('|', 1)
            equivalent = equivalent or make_key(base, notice) == key
        if equivalent:
            matches.append(candidate)
    if not matches:
        return None
    if len(matches) == 1:
        return matches[0]
    # Differently spelled legacy keys may normalize to one pair. Union their
    # confirmations rather than taking the first record. Original keys survive.
    merged = copy.deepcopy(matches[0])
    merged['variants'] = [variant for match in matches for variant in entry_variants(match)]
    return merged


def lookup_variants(excel_name, extra='', links=None):
    snapshot = load_links() if links is None else links
    if isinstance(snapshot.get('links'), dict):
        snapshot = snapshot['links']
    return entry_variants(_snapshot_entry(excel_name, snapshot, extra), manual_only=True)


def _hit_count(value):
    try:
        return max(0, int(value or 0))
    except (ValueError, TypeError, OverflowError):
        return 0


def _aggregate(old, variants, excel_name):
    entry = copy.deepcopy(old or {})
    entry['excel_name'] = str(excel_name).strip()
    entry['variants'] = copy.deepcopy(variants)
    entry['source'] = SOURCE_MANUAL
    entry['confirmed'] = len(variants) == 1
    entry['ambiguous'] = len(variants) > 1
    dates = [variant.get('updated') for variant in variants if isinstance(variant.get('updated'), str)]
    if dates:
        entry['updated'] = max(dates)
    entry['hits'] = sum(_hit_count(variant.get('hits')) for variant in variants)
    if len(variants) == 1:
        entry.update(server_name=variants[0]['server_name'], server_path=variants[0]['server_path'])
    else:
        entry.update(server_name='', server_path='')
    return entry


def remember(excel_name, server_name, server_path='', source=SOURCE_MANUAL, note=''):
    """Persist one manual exact-path confirmation, retaining conflicting variants.

    Returns the caller-selected variant (so save verification can compare path),
    not a default future choice. lookup/resolve return ambiguity for multiple paths.
    Metadata availability is checked by the caller's resolver before confirmation.
    """
    server_name, server_path = str(server_name or '').strip(), str(server_path or '').strip()
    if source != SOURCE_MANUAL:
        return lookup(excel_name)
    if (not server_name or not server_path or not canon_code(split_extra(excel_name)[0])
            or ntpath.splitext(server_path)[1].lower() != '.sym'):
        return None
    with sym_names._STORE_LOCK:
        links = load_links()
        key = make_key(excel_name)
        old = _snapshot_entry(excel_name, links) or {}
        variants = entry_variants(old, manual_only=True)
        selected = next((variant for variant in variants if _path_key(variant['server_path']) == _path_key(server_path)), None)
        if selected is None:
            selected = {}
            variants.append(selected)
        selected.update(excel_name=str(excel_name).strip(), server_name=server_name,
                        server_path=server_path, source=SOURCE_MANUAL, confirmed=True,
                        updated=time.strftime('%Y-%m-%dT%H:%M:%S'), hits=_hit_count(selected.get('hits')) + 1)
        if note:
            selected['note'] = note
        entry = _aggregate(old, variants, excel_name)
        # Retain a displaced nonmanual legacy hint as history, not confirmation.
        if old and not entry_variants(old, manual_only=True) and 'legacy_record' not in entry:
            entry['legacy_record'] = copy.deepcopy(old)
        links[key] = entry
        if not _save(links):
            return None
        result = copy.deepcopy(selected)
        result.update(variants=copy.deepcopy(variants), ambiguous=len(variants) > 1, memory_key=key)
        return result


def remember_many(confirmations):
    """Persist an explicit batch of (Excel LR, actual name, exact path) once.

    The caller verifies availability and geometry. Existing conflicting manual
    variants and unknown legacy fields are retained, exactly as in remember().
    Invalid input or a failed atomic write commits none of the batch.
    """
    prepared = []
    for original, name, path in confirmations:
        original, name, path = str(original or '').strip(), str(name or '').strip(), str(path or '').strip()
        if not original or not name or not canon_code(split_extra(original)[0]) or ntpath.splitext(path)[1].lower() != '.sym':
            return None
        prepared.append((original, name, path))
    if not prepared:
        return []
    with sym_names._STORE_LOCK:
        links, results = load_links(), []
        for original, name, path in prepared:
            key = make_key(original)
            old = _snapshot_entry(original, links) or {}
            variants = entry_variants(old, manual_only=True)
            selected = next((variant for variant in variants if _path_key(variant['server_path']) == _path_key(path)), None)
            if selected is None:
                selected = {}
                variants.append(selected)
            selected.update(excel_name=original, server_name=name, server_path=path,
                            source=SOURCE_MANUAL, confirmed=True,
                            updated=time.strftime('%Y-%m-%dT%H:%M:%S'), hits=_hit_count(selected.get('hits')) + 1)
            entry = _aggregate(old, variants, original)
            if old and not entry_variants(old, manual_only=True) and 'legacy_record' not in entry:
                entry['legacy_record'] = copy.deepcopy(old)
            links[key] = entry
            result = copy.deepcopy(selected)
            result.update(variants=copy.deepcopy(variants), ambiguous=len(variants) > 1, memory_key=key)
            results.append(result)
        return results if _save(links) else None


def lookup(excel_name, extra=''):
    entry = _snapshot_entry(excel_name, load_links(), extra)
    if entry is None:
        return None
    variants = entry_variants(entry, manual_only=True)
    if variants:
        return _aggregate(entry, variants, excel_name)
    return copy.deepcopy(entry)


def forget(excel_name, extra='', server_path=''):
    """Forget one exact pair, or one variant if server_path is supplied."""
    with sym_names._STORE_LOCK:
        links = load_links()
        key = make_key(excel_name, extra)
        entry = _snapshot_entry(excel_name, links, extra)
        if entry is None:
            return False
        matching_keys = []
        for old_key, candidate in links.items():
            if not isinstance(candidate, dict):
                continue
            equivalent = old_key == key or (candidate.get('excel_name') and make_key(candidate['excel_name']) == key)
            if '|' in str(old_key):
                base, notice = str(old_key).split('|', 1)
                equivalent = equivalent or make_key(base, notice) == key
            if equivalent:
                matching_keys.append(old_key)
        if server_path:
            variants = entry_variants(entry, manual_only=True)
            kept = [variant for variant in variants if _path_key(variant['server_path']) != _path_key(server_path)]
            if len(kept) == len(variants):
                return False
            for old_key in matching_keys:
                links.pop(old_key, None)
            if kept:
                links[key] = _aggregate(entry, kept, excel_name)
        else:
            for old_key in matching_keys:
                links.pop(old_key, None)
        return bool(_save(links))


def as_index():
    result = {}
    for entry in load_links().values():
        variants = entry_variants(entry, manual_only=True)
        if len(variants) == 1:
            name = variants[0].get('server_name')
            if name:
                result.setdefault(canon_code(name), name)
    return result


def from_sym_table(table, source=SOURCE_SYM_BASE):
    # Compatibility no-op: indexing filenames is not operator confirmation.
    return 0


def from_index(index):
    return 0


def sibling_key(excel_name):
    base, extra = split_extra(excel_name)
    match = EXEC_RE.match(canon_code(base))
    return make_key(match.group(1), extra) if match else None


def inherit_execution(excel_name, links=None):
    links = links if links is not None else load_links()
    marker = sibling_key(excel_name)
    if not marker:
        return None
    entry = links.get(marker)
    if not isinstance(entry, dict) or entry.get('ambiguous') or not entry.get('server_name'):
        return None
    base, _extra = split_extra(excel_name)
    match = EXEC_RE.match(canon_code(base))
    if not match:
        return None
    suffix = '-' + match.group(2)
    server_base, server_extra = split_extra(entry['server_name'])
    if not canon_code(server_base).endswith(suffix) and suffix not in server_base:
        server_base += suffix
    server_name = '%s (%s)' % (server_base, server_extra) if server_extra else server_base
    return {'excel_name': clean_part_name(excel_name), 'server_name': server_name,
            'server_path': '', 'source': 'execution', 'inherited_from': entry['server_name']}


def _lookup_any(excel_name, extra=''):
    # No fallback from a notified revision to bare LR memory.
    return lookup(excel_name, extra)


def local_lookup(excel_name, local_index=None):
    if not local_index:
        return None
    code = naming.digits_code(excel_name)
    if not code:
        return None
    paths = local_index.get(canon_code(code).lower())
    if not paths:
        return None
    paths = [paths] if isinstance(paths, str) else paths
    unique = {}
    for path in paths:
        unique.setdefault(_path_key(path), path)
    desired = clean_part_name(excel_name).casefold()
    exact = [path for path in unique.values() if clean_part_name(ntpath.splitext(ntpath.basename(path))[0]).casefold() == desired]
    matches = exact or list(unique.values())
    if len(matches) != 1:
        return None
    path = matches[0]
    return {'excel_name': clean_part_name(excel_name), 'server_name': clean_part_name(ntpath.splitext(ntpath.basename(path))[0]),
            'server_path': path, 'source': SOURCE_LOCAL,
            'result': clean_part_name(ntpath.splitext(ntpath.basename(path))[0])}


def resolve(excel_name, index=None, extra='', probe=None, cache=None):
    from sym_resolution import resolve_symbol
    name = '%s (%s)' % (split_extra(excel_name)[0], extra) if extra else excel_name
    result = resolve_symbol(name, index or {}, links=load_links(), probe=probe, cache=cache)
    if result['status'] != 'available':
        return None
    return {'excel_name': clean_part_name(excel_name), 'server_name': result['name'],
            'server_path': result['path'], 'source': result['source'], 'result': result['name']}


def unresolved(items, index=None, attr='part_name'):
    return [item for item in items if item.get(attr) and resolve(item[attr], index) is None]


def apply_to_items(items, index=None, attr='part_name'):
    changed = 0
    for item in items:
        original = item.get('excel_name') or item.get(attr, '')
        if not original:
            continue
        item.setdefault('excel_name', original)
        found = resolve(original, index)
        if not found:
            changed += item.get(attr) != original
            item[attr], item['server_name'] = original, None
            for key in ('server_path', 'found_path', 'link_source'):
                item.pop(key, None)
            continue
        if item.get(attr) != found['result']:
            changed += 1
            item.pop('found_path', None)
        item.update({attr: found['result'], 'server_name': found['result'],
                     'server_path': found.get('server_path', ''), 'link_source': found.get('source', '')})
    return changed


def stats():
    links, by, variants, ambiguous = load_links(), {}, 0, 0
    for entry in links.values():
        if not isinstance(entry, dict):
            continue
        by[entry.get('source', '?')] = by.get(entry.get('source', '?'), 0) + 1
        confirmed = entry_variants(entry, manual_only=True)
        variants += len(confirmed)
        ambiguous += len(confirmed) > 1
    return {'total': len(links), 'by_source': by, 'confirmed_variants': variants, 'ambiguous': ambiguous}
