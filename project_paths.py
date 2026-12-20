"""Destination policy: original lists use the chosen base; saved projects keep root.

Only the application controller creates the selected project directory; low-level
Excel/RNS writers still require an existing parent and never broaden their scope.
"""
import ntpath
import os
import re


def validate_base(base, server=''):
    """Validate the user-selected parent without creating or changing a project."""
    text = str(base or '').strip()
    if not text or not os.path.isabs(text):
        raise ValueError('Укажите полный путь базовой папки для запусков в настройках.')
    base = os.path.abspath(text)
    # A disk root is a valid parent: its child, not the disk itself, is the project.
    validate_root(os.path.join(base, 'zapusk 1'), server)
    # Junctions are resolved by ensure_project_folder immediately before an
    # actual write; validating a setting must not probe an offline SYM server.
    return base


def launch_root(base, launch):
    base = validate_base(base)
    number = str(launch or '').strip()
    if not re.fullmatch(r'[0-9]+', number) or int(number) <= 0:
        raise ValueError('В Excel не найден положительный номер запуска. '
                         'Укажите «Запуск в производство № ...» в перечне '
                         'или откройте существующий проект явно.')
    return validate_root(os.path.join(base, 'zapusk ' + number))


def validate_root(root, server=''):
    """Validate without creating directories or falling back to source folders."""
    text = str(root or '').strip()
    if not text or not os.path.isabs(text):
        raise ValueError('Укажите полный путь папки проекта.')
    root = os.path.abspath(text)
    name = os.path.basename(root)
    if (not name or name in ('.', '..') or name.endswith((' ', '.')) or
            re.search(r'[<>:"/\\|?*\x00-\x1f]', name) or
            re.match(r'^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)', name, re.I)):
        raise ValueError('Укажите допустимую папку проекта, не корень диска.')
    if server:
        key = ntpath.normcase(ntpath.normpath(root))
        source = ntpath.normcase(ntpath.normpath(os.path.abspath(server)))
        if key == source or key.startswith(source.rstrip('\\') + '\\'):
            raise ValueError('Папка проекта не должна находиться внутри исходной базы SYM.')
    return root


def saved_project_root(settings, server=''):
    """Recover an explicit saved root without probing old source/SYM paths."""
    name = str(settings.get('project_name') or '').strip()
    working = str(settings.get('last_project_excel') or '').strip()
    target = str(settings.get('target_rns_dir') or '').strip()
    candidates = [os.path.dirname(working)] if working and os.path.isabs(working) else []
    if target and os.path.isabs(target):
        candidates.append(target)
    for root in candidates:
        if ntpath.normcase(os.path.basename(os.path.normpath(root))) != ntpath.normcase(name):
            continue  # stale settings from another launch are not an active root
        try:
            return validate_root(root, server)
        except ValueError:
            continue
    return ''


def ensure_project_folder(root, server=''):
    """Create the configured project root, never an inferred input directory."""
    root = validate_root(root, server)
    # Resolve existing junctions as well, so a harmless-looking project alias
    # cannot send writes into the read-only symbol database.
    if server:
        validate_root(os.path.realpath(root), os.path.realpath(server))
    try:
        os.makedirs(root, exist_ok=True)
    except OSError as error:
        raise ValueError('Не удалось создать/открыть папку проекта %s: %s' % (root, error)) from error
    if not os.path.isdir(root):
        raise ValueError('Папка проекта недоступна: ' + root)
    return root
