import copy
import json
import logging
import os
import shutil
import sys
import tempfile


def app_dir():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = app_dir()
# Explicit overrides allow diagnostics/tests to avoid the user's data and folders.
DATA_DIR = os.path.abspath(os.environ.get('CUTPLAN_DATA_DIR') or os.path.join(BASE_DIR, 'data'))
CONFIG_FILE = os.path.join(DATA_DIR, 'config.json')
INDEX_FILE = os.path.join(DATA_DIR, 'files_index.json')
TEMPLATES_DIR = os.path.abspath(os.environ.get('CUTPLAN_TEMPLATES_DIR') or os.path.join(BASE_DIR, 'Templates'))
LOG_FILE = os.path.join(DATA_DIR, 'radan.log')
ISSUES_LOG_FILE = os.path.join(DATA_DIR, 'несоответствия.csv')
MATERIALS_FILE = os.path.join(DATA_DIR, 'materials.json')
EXTRAS_FILE = os.path.join(DATA_DIR, 'extras.json')

DEFAULT_CONFIG = {
    'search_drive': "\\\\Srvl\\1. ктд утвержденная\\3. СЕРВИСНЫЕ ФАЙЛЫ\\2 - LR",
    'sym_auto_update': True,
    'sym_auto_update_interval': 21600,
    'workflow_version': 2,
    'orientation_mode': 'long_side',
    'stretch_ratio': 5.0,
    'preserve_sym_orient1': True,
    'priority_mode': 'group_relative',
    'priority_distribution': 'rank',
    'auto_project_excel': True,
    'theme': 'light',
    'accent_color': '#2563EB',
    'base_copy_dir': r"D:\Оптимальные раскладки\2026",
    'project_name': 'zapusk 613',
    'subfolder_name': '1.0',
    'target_rns_dir': '',
    'target_rns_name': '',
    'create_backup': True,
    'path_mode': 'server',
    'check_sym_materials': False,
    'last_template': '',
    'check_folder': '',
    'local_sym_dir': '',
    'prio_enabled': True,
    'orient_enabled': True,
    'prio_reverse': False,
    'orient_rules': [],
    'prio_rules': [],
    'skip_aluminium': True,

    'pdf_last_dir': '',
    'sym_last_dir': '',
    'font_path': r"C:\Windows\Fonts\arial.ttf",
    'font_size_num': 14,
    'font_size_text': 12,
    'stamp_x': 150,
    'stamp_y': 150,
    'circle_radius': 12,
    'circle_width': 1.2,
    'output_subdir': 'отчеты',
    'remove_blank_pages': True,
    'blank_pixel_threshold': 250,
    'blank_max_blocks': 3,
    'blank_max_area_pct': 6,
    'auto_size_nonstandard': True,
    'excel_auto': True,
    'sheet_rules': [
        [2500, 1250, 'лист'],
        [2400, 1250, 'лист'],
        [1800, 1250, 'лист'],
        [1500, 1250, 'лист'],
        [3000, 1250, 'лист'],
        [3000, 1500, 'лист'],
    ],
    'standard_sizes': [[2500, 1250]],
    'prefix_map': [['1.8', '1.8'], ['1.3', '1.3']],
    'default_prefix': '2.0',
}


def ensure_dirs():
    for d in (DATA_DIR, TEMPLATES_DIR):
        try:
            os.makedirs(d, exist_ok=True)
        except Exception as e:
            logging.error("Не удалось создать папку %s: %s", d, e)


def load_config():
    cfg = {}
    for key, value in DEFAULT_CONFIG.items():
        if isinstance(value, (list, dict)):
            cfg[key] = copy.deepcopy(value)
        else:
            cfg[key] = value

    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, 'r', encoding='utf-8-sig') as f:
                stored = json.load(f)
            if not isinstance(stored, dict):
                raise ValueError('Файл настроек должен содержать объект JSON.')
            for key, value in stored.items():
                cfg[key] = value
            if int(stored.get('workflow_version') or 0) < 2:
                cfg.update(workflow_version=2, sym_auto_update_interval=21600,
                           orientation_mode='long_side', stretch_ratio=5.0,
                           preserve_sym_orient1=True, priority_mode='group_relative')
        except Exception as e:
            logging.error("Ошибка загрузки настроек: %s", e)
    return cfg


def read_config_file():
    """Return (settings, error). An unreadable file is never overwritten blindly."""
    try:
        with open(CONFIG_FILE, 'r', encoding='utf-8-sig') as handle:
            data = json.load(handle)
        if not isinstance(data, dict):
            raise ValueError('Файл настроек должен содержать объект JSON.')
        return data, ''
    except FileNotFoundError:
        return {}, ''
    except Exception as error:
        return None, str(error)


def _atomic_write(path, data, indent):
    ensure_dirs()
    path = os.path.abspath(path)
    tmp = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8',
                                         prefix='.cutplan-json-', suffix='.tmp',
                                         dir=os.path.dirname(path), delete=False) as f:
            tmp = f.name
            json.dump(data, f, ensure_ascii=False, indent=indent)
            f.flush()
            os.fsync(f.fileno())
        if os.path.exists(path):
            try:
                shutil.copy2(path, path + '.bak')
            except Exception as e:
                logging.warning("Резервная копия %s не создана: %s", path, e)
        os.replace(tmp, path)
    finally:
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass


def save_config(cfg):
    _stored, error = read_config_file()
    if error:
        logging.error('Настройки не сохранены: текущий JSON повреждён/недоступен; файл и резервная копия сохранены: %s', error)
        return False
    if not isinstance(cfg, dict):
        logging.error('Настройки не сохранены: нужен объект JSON.')
        return False
    try:
        _atomic_write(CONFIG_FILE, cfg, 4)
        return True
    except Exception as e:
        logging.error("Ошибка сохранения настроек: %s", e)
        return False


def load_json_list(path, defaults):
    try:
        # Open directly: exists() can hide an access error as a missing file.
        with open(path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        if not isinstance(data, list):
            raise ValueError('Ожидался список JSON, получен %s.' % type(data).__name__)
        return data
    except FileNotFoundError:
        # Optional lists do not exist yet on a normal first launch.
        pass
    except Exception as error:
        logging.warning('Не удалось загрузить список %s: %s; используются значения по умолчанию.',
                        path, error)
    return list(defaults)


def save_json_list(path, items):
    try:
        _atomic_write(path, items, 2)
    except Exception as e:
        logging.error("Ошибка сохранения %s: %s", path, e)


ensure_dirs()