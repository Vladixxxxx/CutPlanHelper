"""Real first-tab migration on a copy of project 914; no SYM scan or production writes."""
import hashlib
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
import traceback
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
ORIGINAL = ROOT.parent / 'zapusk 914' / 'Перечень_исправленный.xlsx'
SNAPSHOT = ROOT.parent / 'backups' / 'CutPlanHelper_RNS_migration_20261107_1019' / '914_Перечень_исправленный.xlsx'
REPORT = ROOT / 'qa' / 'rns_914_migration_ui.json'


def main():
    original_hash = hashlib.sha256(ORIGINAL.read_bytes()).hexdigest()
    violations, errors, details = [], [], {}
    production_root = os.path.normcase(str(ORIGINAL.parent.resolve()))
    def guard(event, args):
        if event not in ('open', 'os.listdir', 'os.scandir', 'os.remove', 'os.rename', 'os.rmdir'):
            return
        values = args[:2] if event == 'os.rename' else args[:1]
        for value in values:
            if not isinstance(value, (str, bytes, os.PathLike)):
                continue
            raw = os.fsdecode(value)
            if '2 - lr' in [part.casefold() for part in raw.replace('/', '\\').split('\\')]:
                violations.append({'event': event, 'path': raw})
                raise PermissionError('SYM server access is forbidden in this test.')
            write = event in ('os.remove', 'os.rename', 'os.rmdir')
            if event == 'open':
                mode = args[1] if len(args) > 1 else ''
                flags = args[2] if len(args) > 2 else 0
                write = (isinstance(mode, str) and any(ch in mode for ch in 'wax+')) or bool(
                    isinstance(flags, int) and flags & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC | os.O_APPEND))
            absolute = os.path.normcase(os.path.abspath(raw))
            if write and (absolute == production_root or absolute.startswith(production_root + os.sep)):
                violations.append({'event': event, 'path': raw})
                raise PermissionError('Production project mutations are forbidden in this test.')
    sys.addaudithook(guard)
    app = None
    try:
        with tempfile.TemporaryDirectory(prefix='rns-914-ui-', dir=str(ROOT / 'qa')) as folder:
            base = Path(folder).resolve()
            assert (ROOT / 'qa').resolve() in base.parents
            project, data = base / 'zapusk 914', base / 'data'
            project.mkdir(); data.mkdir()
            working = project / 'Перечень_исправленный.xlsx'
            shutil.copy2(str(SNAPSHOT), str(working))
            os.environ['CUTPLAN_DATA_DIR'] = str(data)
            os.environ['CUTPLAN_TEMPLATES_DIR'] = str(base / 'Templates')
            (data / 'config.json').write_text(json.dumps({'search_drive': '', 'sym_auto_update': False,
                    'base_copy_dir': str(base), 'project_name': 'zapusk 914', 'last_template': '', 'local_sym_dir': ''}), encoding='utf-8')
            import ui
            import project_excel
            import project_model
            from tkinter import messagebox
            app = ui.RadanApp()
            app.withdraw()
            app._begin_first_tab_check = mock.Mock(return_value=False)
            app.review_lr_duplicates = mock.Mock(return_value=[])
            app.report_callback_exception = lambda kind, value, tb: errors.append(''.join(traceback.format_exception(kind, value, tb)))
            with mock.patch.object(messagebox, 'showinfo', return_value=None), \
                    mock.patch.object(messagebox, 'showwarning', side_effect=lambda title, message, **kwargs: errors.append(title + ': ' + str(message))), \
                    mock.patch.object(messagebox, 'showerror', side_effect=lambda title, message, **kwargs: errors.append(title + ': ' + str(message))), \
                    mock.patch.object(messagebox, 'askyesno', return_value=False):
                assert app._load_project_file(str(working))
                assert len(app.grouped_parts) == 12
                assert len(app._first_tab_items()) == 183
                expected = {key: project_model.default_rns_name('zapusk 914', current)
                            for key, current in app.excel_meta['group_info'].items()}
                assert app.excel_meta['rns_names'] == expected, app.excel_meta['rns_names']
                assert 'zapusk 914 -0.8.rns' in expected.values()
                assert len(app.excel_meta['rns_name_migrations']) == 12
                for key, cell in app._project_rns_cells.items():
                    assert cell.value.get() == expected[key]
                reopened, count, launch, stored = project_excel.read_project_excel(str(working))
                assert (count, launch) == (183, '914')
                assert stored['rns_names'] == expected
                assert all(state['source'] == 'auto' for state in stored['rns_name_state'].values())
                details.update(migrated_groups=12, positions=183, displayed_names=list(expected.values()),
                               clean_names_saved_to_working_excel=True)
                key = next(key for key, name in expected.items() if name == 'zapusk 914 -0.8.rns')
                manual = 'P8 zapusk 914 -0.8.rns'
                assert app.apply_project_rns_name(key=key, value=manual)
                assert app._project_save_now(silent=False)
                assert app._load_project_file(str(working))
                app.update_idletasks()
                app.update()
                assert app.excel_meta['rns_names'][key] == manual
                assert app.excel_meta['rns_name_state'][key] == {'source': 'manual'}
                assert app._project_rns_cells[key].value.get() == manual
                assert 'rns_name_migrations' not in app.excel_meta
                details.update(manual_name_survives_reopen=True, repeated_open_does_not_remigrate=True,
                               no_sym_check_or_rns_release=True)
                app.on_closing()
                app = None
    except Exception:
        errors.append(traceback.format_exc())
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
    after_hash = hashlib.sha256(ORIGINAL.read_bytes()).hexdigest()
    details['original_unchanged'] = original_hash == after_hash
    report = {'passed': not errors and not violations and original_hash == after_hash,
              'errors': errors, 'protected_violations': violations, 'details': details}
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
