"""Resolve a SYM using immutable catalog/link snapshots and metadata only.

No SYM contents, configuration or persisted link stores are loaded by resolver calls.
A supplied mutable cache is batch-local scratch storage: the caller must reset it
for every new check. No cache is retained by this module.
"""
from collections.abc import Mapping, MutableMapping
import ntpath
import os
import stat

from file_index import find_candidates
from naming import clean_part_name, digits_code, strip_bracket_note, is_lettered_code
from sym_links import inherit_execution, make_key, split_extra

STATUS_LABELS = {
    'available': 'Файл найден и доступен',
    'unavailable': 'Есть запись, но файл недоступен',
    'ambiguous': 'Несколько вариантов',
    'missing': 'Не найден',
}
_AUTOMATIC_SOURCES = frozenset(('index', 'auto', 'execution', 'inner', 'guess', 'confirmed', 'local', 'sym_base'))


def _text(value):
    return value.strip() if isinstance(value, str) else ''


def _path_text(value):
    if isinstance(value, os.PathLike):
        value = os.fspath(value)
    return _text(value)


def _path_key(path):
    # Windows string normalization, not realpath/stat; retain first original spelling.
    return ntpath.normcase(ntpath.normpath(path))


def _path_name(path):
    return ntpath.splitext(ntpath.basename(ntpath.normpath(path)))[0]


def _exact_name(name):
    base, extra = split_extra(_text(name))
    return strip_bracket_note(clean_part_name(base)).casefold() + '|' + make_key(base, extra).split('|', 1)[1]


def _snapshot_link(name, links):
    """Pure exact-pair lookup. A notice must never inherit bare LR confirmation."""
    key, matches = make_key(name), []
    for old_key, candidate in links.items():
        if not isinstance(candidate, Mapping):
            continue
        equivalent = old_key == key
        if candidate.get('excel_name') and make_key(candidate['excel_name']) == key:
            equivalent = True
        if '|' in str(old_key):
            base, extra = str(old_key).split('|', 1)
            equivalent = equivalent or make_key(base, extra) == key
        if equivalent:
            matches.append(candidate)
    if not matches:
        return None
    if len(matches) == 1:
        return matches[0]
    merged = dict(matches[0])
    merged['variants'] = []
    for candidate in matches:
        raw = candidate.get('variants')
        merged['variants'].extend(raw if isinstance(raw, (list, tuple)) else [candidate])
    return merged


def _confirmed_variants(entry):
    if not isinstance(entry, Mapping):
        return []
    raw = entry.get('variants')
    raw = raw if isinstance(raw, (tuple, list)) else [entry]
    output, seen = [], set()
    for variant in raw:
        if not isinstance(variant, Mapping) or variant.get('source') != 'manual' or variant.get('confirmed') is False:
            continue
        path = _path_text(variant.get('server_path'))
        if not path or ntpath.splitext(path)[1].lower() != '.sym' or _path_key(path) in seen:
            continue
        seen.add(_path_key(path))
        output.append(dict(variant))
    return output


def _probe_result(raw):
    if hasattr(raw, 'st_mode'):
        available = stat.S_ISREG(raw.st_mode)
        error = '' if available else 'Путь не является обычным SYM-файлом.'
    elif isinstance(raw, bool):
        available, error = raw, ''
    elif isinstance(raw, Mapping):
        flag = raw.get('available', False)
        available = flag if isinstance(flag, bool) else False
        error = str(raw.get('error') or '').strip()
        if not isinstance(flag, bool):
            error = 'Поле available проверки метаданных должно быть bool.'
    elif isinstance(raw, tuple) and len(raw) == 2 and isinstance(raw[0], bool):
        available, error = raw[0], _text(raw[1])
    else:
        available, error = False, 'Проверка метаданных вернула неподдерживаемый результат.'
    if available:
        error = ''
    elif not error:
        error = 'Доступность файла не подтверждена.'
    return {'available': bool(available), 'error': error}


def _availability(path, probe, cache):
    key = _path_key(path)
    if ntpath.splitext(ntpath.basename(path))[1].casefold() != '.sym':
        result = {'available': False, 'error': 'Путь не является SYM-файлом (.sym).'}
    elif key in cache:
        return _probe_result(cache[key])
    else:
        try:
            result = _probe_result(probe(path) if probe is not None else os.stat(path))
        except Exception as error:
            detail = str(error).strip()
            result = {'available': False,
                      'error': '%s: %s' % (type(error).__name__, detail) if detail else type(error).__name__}
    if isinstance(cache, MutableMapping):
        cache[key] = dict(result)
    return dict(result)


def _result(status, name, path, source, candidates, message):
    return {'status': status, 'label': STATUS_LABELS[status], 'name': name,
            'path': path, 'source': source, 'candidates': candidates, 'message': message}


def resolve_exact_path(path, probe=None, cache=None):
    """Validate only the explicitly selected SYM; do not probe its alternatives."""
    path = _path_text(path)
    if len(path) >= 2 and path[0] == path[-1] == '"':
        path = path[1:-1].strip()
    name = _path_name(path) if path else ''
    metadata = _availability(path, probe, cache if cache is not None else {})
    selected = dict(path=path, name=name, available=metadata['available'], error=metadata['error'])
    status = 'available' if metadata['available'] else 'unavailable'
    message = ('Проверен выбранный файл.' if metadata['available']
               else 'Выбранный файл недоступен: %s' % metadata['error'])
    return _result(status, name, path, 'manual', [selected], message)


def resolve_symbol(excel_name, index, local_index=None, links=None,
                   preferred_path='', preferred_name='', probe=None, cache=None):
    """Return one availability result without opening SYM or changing snapshots.

    Explicit preferred_path or exactly one manually confirmed stored variant is
    confirmed: an inaccessible confirmed path never falls back to another file.
    Several stored variants require row selection even when only one is online.
    Automatic link/name hints only collect candidates. Exact filename stems and
    notices narrow canonical collisions; duplicate full paths do not create
    ambiguity, but multiple distinct accessible eligible paths always do.

    probe(path) may return bool, {available, error}, (bool, error), or stat_result.
    Without probe only os.stat and a regular-file/.sym check are used. cache=None
    is fresh for this call; a supplied cache must be fresh for the caller's batch.
    Business inputs are immutable; only supplied mutable cache scratch is populated.
    """
    original = _text(excel_name)
    index = index if isinstance(index, Mapping) else {}
    local_index = local_index if isinstance(local_index, Mapping) else {}
    snapshot = links if isinstance(links, Mapping) else {}
    if isinstance(snapshot.get('links'), Mapping):
        snapshot = snapshot['links']
    batch_cache = cache if isinstance(cache, Mapping) else {}
    entry = _snapshot_link(original, snapshot) if original else None
    inherited = None
    if entry is None and original:
        # Always provide a snapshot, even {}; the pure helper must never load storage.
        try:
            inherited = inherit_execution(original, snapshot)
        except Exception:
            inherited = None
    variants = _confirmed_variants(entry)
    single = variants[0] if len(variants) == 1 else entry
    stored_name = _text(single.get('server_name')) if single is not None else ''
    stored_path = _path_text(single.get('server_path')) if single is not None else ''
    stored_source = _text(single.get('source')) if single is not None else ''
    inherited_name = _text(inherited.get('server_name')) if isinstance(inherited, Mapping) else ''
    explicit = _path_text(preferred_path)
    confirmed = explicit or (stored_path if len(variants) == 1 else '')
    confirmed_source = 'manual'
    display_name = _text(preferred_name) or stored_name or inherited_name or original

    hints, seen_hints = [], set()
    variant_names = [_text(variant.get('server_name')) for variant in variants]
    for name in [_text(preferred_name), stored_name, inherited_name, original] + variant_names:
        if not name:
            continue
        base, _extra = split_extra(name)
        for hint in (name, base):
            key = hint.casefold()
            if hint and key not in seen_hints:
                hints.append(hint)
                seen_hints.add(key)
    exact_names = {_exact_name(hint) for hint in hints if _exact_name(hint)}
    records = {}

    def add(path, source):
        path = _path_text(path)
        if not path:
            return
        key = _path_key(path)
        if key not in records:
            records[key] = {'path': path, 'name': _path_name(path), 'source': source}

    if confirmed:
        add(confirmed, confirmed_source)
    for variant in variants:
        add(variant.get('server_path'), 'manual')
    if stored_path:
        # Automatic paths are hints, not permission to reuse a stale parent/other SYM.
        # Confirmed mappings may intentionally bind a different Excel code to a file.
        stored_code = make_key(_path_name(stored_path)).split('|', 1)[0]
        hinted_code = make_key(stored_name or original).split('|', 1)[0]
        if stored_source == 'manual' or stored_code == hinted_code:
            add(stored_path, stored_source or 'legacy')
    for hint in hints:
        for path in find_candidates(index, hint):
            add(path, 'index')
        local_hints = [hint]
        # Legacy additional-folder indexes group numbered variants by digits_code.
        code = digits_code(hint)
        if code and code != hint:
            local_hints.append(('A ' if is_lettered_code(hint) else '') + code)
        for local_hint in local_hints:
            for path in find_candidates(local_index, local_hint):
                add(path, 'local')
    all_records = list(records.values())
    exact = [record for record in all_records if _exact_name(record['name']) in exact_names]
    eligible = exact or all_records
    if len(variants) > 1:
        # Saved variants represent a known mapping conflict, even if only one is
        # currently online. Availability must not silently choose another revision.
        variant_keys = {_path_key(variant['server_path']) for variant in variants}
        eligible = [record for record in all_records if _path_key(record['path']) in variant_keys] + [
            record for record in eligible if _path_key(record['path']) not in variant_keys]
    if confirmed:
        key = _path_key(confirmed)
        eligible = [records[key]] + [record for record in eligible if _path_key(record['path']) != key]

    candidates = []
    for record in eligible:
        metadata = _availability(record['path'], probe, batch_cache)
        candidates.append({'path': record['path'], 'name': record['name'],
                           'available': metadata['available'], 'error': metadata['error']})
    if confirmed:
        selected = candidates[0]
        status = 'available' if selected['available'] else 'unavailable'
        message = ('Проверен выбранный файл.' if selected['available']
                   else 'Выбранный файл недоступен: %s' % selected['error'])
        return _result(status, selected['name'], selected['path'], confirmed_source, candidates, message)
    if len(variants) > 1:
        return _result('ambiguous', display_name, '', 'manual', candidates,
                       'Для этого LR + извещения подтверждено несколько вариантов (%d); выберите точный путь для строки.' % len(variants))
    available = [candidate for candidate in candidates if candidate['available']]
    if len(available) > 1:
        return _result('ambiguous', display_name, '', '', candidates,
                       'Доступно несколько разных файлов (%d); выберите точный путь.' % len(available))
    if len(available) == 1:
        selected = available[0]
        source = records[_path_key(selected['path'])]['source']
        return _result('available', selected['name'], selected['path'], source, candidates,
                       'Найден единственный доступный подходящий файл.')
    if candidates:
        if len(candidates) == 1:
            selected = candidates[0]
            source = records[_path_key(selected['path'])]['source']
            return _result('unavailable', selected['name'], selected['path'], source, candidates,
                           'Найденная запись недоступна: %s' % selected['error'])
        return _result('unavailable', display_name, '', '', candidates,
                       'Все подходящие записи недоступны (%d).' % len(candidates))
    if entry is not None:
        return _result('unavailable', display_name, '', stored_source or 'legacy', [],
                       'Сохранено соответствие имени, но путь в каталогах не найден.')
    return _result('missing', display_name, '', 'execution' if inherited_name else '', [],
                   'В общей и дополнительной базе нет подходящих записей.')
