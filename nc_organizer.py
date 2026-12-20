import logging
import os
import re
import shutil


def read_head(path, size=4000):
    try:
        with open(path, 'r', encoding='utf-8', errors='ignore') as f:
            return f.read(size)
    except Exception as e:
        logging.warning("Не удалось прочитать %s: %s", path, e)
        return ''


def detect_machine(head):
    m = re.search(r'\(\s*Material:\s*([^,\)]+)', head, re.I)
    token = m.group(1).strip() if m else ''

    if re.search(r'-\s*1\.3', token):
        return '1.3'
    if re.search(r'-\s*1\.8', token):
        return '1.8'
    return '2.0'


def _inside(path, parent):
    path = os.path.normcase(os.path.abspath(path))
    parent = os.path.normcase(os.path.abspath(parent))
    try:
        return os.path.commonpath([path, parent]) == parent
    except ValueError:
        return False


def _same_contents(source, target):
    with open(source, 'rb') as src, open(target, 'rb') as dst:
        while True:
            left = src.read(65536)
            right = dst.read(65536)
            if left != right:
                return False
            if not left:
                return True


def _copy_new(source, target):
    created = False
    try:
        with open(source, 'rb') as src, open(target, 'xb') as dst:
            created = True
            shutil.copyfileobj(src, dst)
            dst.flush()
            os.fsync(dst.fileno())
    except Exception:
        if created:
            try:
                os.remove(target)
            except OSError:
                pass
        raise
    try:
        shutil.copystat(source, target)
    except OSError as e:
        logging.warning("Метаданные NC не скопированы %s: %s", target, e)


def organize_nc_files(project_folder, base_dir, stop_event=None):
    project_folder = os.path.abspath(project_folder)
    base_dir = os.path.abspath(base_dir)
    project_name = os.path.basename(project_folder)

    prog_root = os.path.join(base_dir, 'Программы')
    copied = []
    skipped = []
    overwritten = []
    conflicts = []
    unchanged = []

    def onerror(err):
        logging.warning("Ошибка доступа при обходе %s: %s",
                        getattr(err, 'filename', ''), err)

    for root, dirs, files in os.walk(project_folder, onerror=onerror):
        if stop_event is not None and stop_event.is_set():
            logging.info("Раскладка NC прервана пользователем")
            break
        dirs[:] = [d for d in dirs if not _inside(os.path.join(root, d), prog_root)]
        if _inside(root, prog_root):
            dirs[:] = []
            continue
        rel_root = os.path.relpath(root, project_folder)

        for f in sorted(files):
            if not f.lower().endswith('.nc'):
                continue

            src = os.path.join(root, f)
            machine = detect_machine(read_head(src))
            rel_dir = '' if rel_root == '.' else rel_root

            dst_dir = os.path.join(prog_root, machine, project_name)
            if rel_dir:
                dst_dir = os.path.join(dst_dir, rel_dir)
            dst = os.path.join(dst_dir, f)

            record = {
                'file': f, 'machine': machine,
                'from': rel_dir or '(корень)', 'to': dst,
            }
            try:
                os.makedirs(dst_dir, exist_ok=True)
                if not os.path.exists(dst):
                    try:
                        _copy_new(src, dst)
                    except FileExistsError:
                        # A competing writer created the target; never overwrite it.
                        pass
                    else:
                        copied.append(record)
                        continue
                if _same_contents(src, dst):
                    unchanged.append(record)
                else:
                    msg = "NC уже существует и отличается; файл НЕ перезаписан: %s" % dst
                    conflict = dict(record, error=msg)
                    conflicts.append(conflict)
                    skipped.append({'file': f, 'error': msg, 'to': dst, 'reason': 'conflict'})
                    logging.warning(msg)
            except Exception as e:
                logging.error("Ошибка копирования NC %s: %s", src, e)
                skipped.append({'file': f, 'error': str(e)})

    return {'copied': copied, 'skipped': skipped, 'overwritten': overwritten,
            'prog_root': prog_root, 'conflicts': conflicts, 'unchanged': unchanged}