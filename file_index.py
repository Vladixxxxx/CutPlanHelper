import json
import logging
import ntpath
import os
import tempfile

from config_store import INDEX_FILE
from naming import clean_part_name, strip_bracket_note
from sym_names import canon_code


class _CanonicalIndex(dict):
    """A normalized dict: missing canonical lookups do not require a full scan."""


def index_key(part_name):
    return canon_code(part_name).lower()


def _path_list(value):
    if isinstance(value, str):
        return [value]
    if isinstance(value, list):
        return [p for p in value if isinstance(p, str)]
    return []


def _merge_paths(target, paths):
    for path in paths:
        if path not in target:
            target.append(path)


def _windows_path_key(path):
    """Compare stored Windows paths without stat, realpath or SYM reads."""
    return ntpath.normcase(ntpath.normpath(path))


def merge_index(existing, incoming):
    """Return a new cumulative canonical index, leaving both inputs untouched.

    Keep the first spelling/order of paths within each canonical key. Legacy
    string/list values are accepted; aliases under different keys are retained.
    Missing files are not pruned: this catalog records all previously seen paths.
    """
    result = _CanonicalIndex()
    seen_by_key = {}
    for source in (existing, incoming):
        for name, value in (source or {}).items():
            key = index_key(name)
            paths = result.setdefault(key, [])
            seen = seen_by_key.setdefault(key, set())
            for path in _path_list(value):
                if not path:
                    continue
                path_key = _windows_path_key(path)
                if path_key not in seen:
                    seen.add(path_key)
                    paths.append(path)
    return result


def _catalog_paths(index):
    """Collect unique paths globally, keeping each path's first spelling."""
    paths = {}
    for value in (index or {}).values():
        for path in _path_list(value):
            if path:
                paths.setdefault(_windows_path_key(path), path)
    return paths


def count_files(index):
    """Count unique Windows paths, including paths stored under alias keys."""
    return len(_catalog_paths(index))


def catalog_rows(index):
    """Return flat filename-only rows, sorted by normalized Windows path.

    The rows can be passed to sym_names.build_table. No attributes, material,
    thickness or filesystem availability are inferred from the source files.
    """
    rows = []
    for _key, path in sorted(_catalog_paths(index).items()):
        file_name = ntpath.basename(ntpath.normpath(path))
        rows.append({
            'path': path,
            'file_name': file_name,
            'stem': ntpath.splitext(file_name)[0],
            'inner_name': '',
        })
    return rows


def load_index():
    if not os.path.exists(INDEX_FILE):
        return _CanonicalIndex()
    try:
        with open(INDEX_FILE, 'r', encoding='utf-8') as f:
            raw = json.load(f)
        if not isinstance(raw, dict):
            return _CanonicalIndex()
        index = _CanonicalIndex()
        for key, value in raw.items():
            paths = index.setdefault(index_key(key), [])
            _merge_paths(paths, _path_list(value))
        return index
    except Exception as e:
        logging.error("Ошибка чтения индекса: %s", e)
        return _CanonicalIndex()


def save_index(index):
    tmp = None
    try:
        with tempfile.NamedTemporaryFile(
                mode='w', encoding='utf-8', prefix='.files-index-',
                suffix='.tmp', dir=os.path.dirname(INDEX_FILE) or '.',
                delete=False) as f:
            tmp = f.name
            json.dump(index, f, ensure_ascii=False)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, INDEX_FILE)
        return True
    except Exception as e:
        logging.error("Ошибка сохранения индекса: %s", e)
        return False
    finally:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


class ScanCancelled(Exception):
    """The scan was cancelled; its partial result must never be saved."""


def scan_server(search_path, stop_event=None, progress=None):
    new_index = _CanonicalIndex()
    seen = 0
    progress_error_logged = False

    def check_cancelled():
        if stop_event is not None and stop_event.is_set():
            logging.info("Сканирование прервано пользователем: %s", search_path)
            raise ScanCancelled(search_path)

    def onerror(err):
        logging.warning("Ошибка доступа при сканировании %s: %s",
                        getattr(err, 'filename', ''), err)
        # Even one unreadable subtree means that this is not a complete index.
        raise err

    check_cancelled()
    for root, dirs, files in os.walk(search_path, onerror=onerror):
        check_cancelled()
        dirs.sort()
        for f in files:
            check_cancelled()
            if not f.lower().endswith('.sym'):
                continue
            key = index_key(os.path.splitext(f)[0])
            if not key:
                continue
            new_index.setdefault(key, []).append(os.path.join(root, f))
            seen += 1
            if progress is not None and seen % 200 == 0:
                try:
                    progress(seen, len(new_index))
                except Exception as error:
                    if not progress_error_logged:
                        logging.warning('Не удалось обновить прогресс сканирования %s: %s; сканирование продолжается.',
                                        search_path, error)
                        progress_error_logged = True
    check_cancelled()
    logging.info("Сканирование завершено: %s, найдено SYM: %d", search_path, seen)
    return new_index


def _path_components(path):
    return [x.lower() for x in str(path).replace('/', '\\').split('\\')]


def find_candidates(index, part_name):
    """Find all paths for a code, including legacy keys in a supplied raw dict."""
    key = index_key(part_name)
    if not key:
        return []
    paths = []
    _merge_paths(paths, _path_list(index.get(key, [])))
    if isinstance(index, _CanonicalIndex):
        return paths
    for legacy_key, value in index.items():
        if legacy_key != key and index_key(legacy_key) == key:
            _merge_paths(paths, _path_list(value))
    return paths


def find_best(index, part_name, folder_code):
    cands = find_candidates(index, part_name)
    if not cands:
        return None
    desired = strip_bracket_note(clean_part_name(part_name)).casefold()
    exact_names = [path for path in cands
                   if strip_bracket_note(clean_part_name(os.path.splitext(os.path.basename(path))[0])).casefold() == desired]
    cands = exact_names or cands
    folder_lower = (folder_code or '').lower()
    if not folder_lower:
        return cands[0]
    exact = [
        p for p in cands
        if len(_path_components(p)) >= 2 and _path_components(p)[-2] == folder_lower
    ]
    pref = exact or [p for p in cands if folder_lower in _path_components(p)]
    return (pref or cands)[0]