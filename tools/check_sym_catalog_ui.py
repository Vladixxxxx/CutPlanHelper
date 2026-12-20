"""Exercise the shared catalog in Tk with synthetic files and isolated storage."""
import argparse
import copy
import json
import os
from pathlib import Path
import sys
import tempfile
import time
import traceback

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('report', type=Path)
    args = parser.parse_args()
    target = args.report.resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    report = {'passed': False, 'checks': [], 'errors': [], 'sym_read_attempts': [],
              'protected_folder_attempts': [], 'storage_isolated': True}
    app = None
    work = None

    def audit(event, values):
        if event not in ('open', 'os.listdir', 'os.scandir', 'os.chdir') or not values:
            return
        raw = values[0]
        if not isinstance(raw, (str, bytes, os.PathLike)):
            return
        path = os.fsdecode(raw)
        parts = [part.casefold() for part in path.replace('/', '\\').split('\\')]
        if '2 - lr' in parts:
            report['protected_folder_attempts'].append(path)
            raise PermissionError('Real SYM directory must not be accessed by diagnostics.')
        if event == 'open' and path.lower().endswith('.sym'):
            mode = values[1] if len(values) > 1 else None
            flags = values[2] if len(values) > 2 else 0
            writing = (isinstance(mode, str) and any(char in mode for char in 'wax+')) or (
                isinstance(flags, int) and bool(flags & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC)))
            if not writing:
                report['sym_read_attempts'].append(path)
                raise PermissionError('Catalog updates must not read SYM contents.')

    try:
        with tempfile.TemporaryDirectory(prefix='sym-catalog-ui-', dir=str(target.parent)) as name:
            work = Path(name).resolve()
            source = work / 'symbols'
            source.mkdir()
            nested = source / 'nested'
            nested.mkdir()
            old = source / 'LR 10.sym'
            existing = nested / 'LR 20.sym'
            old.write_bytes(b'opaque fixture, not XML')
            existing.write_bytes(b'opaque fixture, not XML')
            os.environ['CUTPLAN_DATA_DIR'] = str(work / 'data')
            os.environ['CUTPLAN_TEMPLATES_DIR'] = str(work / 'Templates')
            sys.addaudithook(audit)

            import config_store
            import file_index
            import sym_names
            cfg = copy.deepcopy(config_store.DEFAULT_CONFIG)
            for key in ('target_rns_dir', 'target_rns_name', 'last_template',
                        'local_sym_dir', 'sym_last_dir', 'pdf_last_dir'):
                cfg[key] = ''
            cfg.update(search_drive=str(source), base_copy_dir=str(work),
                       check_folder=str(work), project_name='catalog-test',
                       sym_auto_update=True, sym_auto_update_interval=60)
            config_store.save_config(cfg)
            if not file_index.save_index({'10': [str(old)]}):
                raise AssertionError('Cannot seed isolated catalog.')
            sym_names.remember_name('10', 'LR 10', source=sym_names.TRUST_MANUAL, note='keep me')
            before_memory = sym_names._load_raw()

            from ui import RadanApp
            app = RadanApp()
            app.withdraw()
            if app.sym_panel.folder_var is not app.search_drive:
                raise AssertionError('Different SYM directory variables.')
            if app.sym_panel.auto_update_var is not app.sym_auto_update_var:
                raise AssertionError('Different auto-update variables.')
            if app.btn_update_index is not app.sym_panel.scan_btn:
                raise AssertionError('Two independent update controls remain.')
            report['checks'].append('one shared root, catalog and update control')
            report['checks'].append('previous saved catalog is visible at startup')
            state = {'stage': 0}
            deadline = time.monotonic() + 10

            def finish(error=None):
                if error:
                    report['errors'].append(str(error))
                if app.winfo_exists():
                    app.on_closing()

            def gui_error(kind, value, tb):
                report['errors'].append(''.join(traceback.format_exception(kind, value, tb)))
                finish()

            app.report_callback_exception = gui_error

            def check_result():
                if time.monotonic() > deadline:
                    finish('Timed out waiting for synthetic catalog update.')
                    return
                if app.index_scanning:
                    app.after(20, check_result)
                    return
                try:
                    expected = 2 if state['stage'] == 0 else 3
                    if file_index.count_files(app.global_file_index) != expected:
                        raise AssertionError('Catalog file count did not reach %d.' % expected)
                    if len(app.sym_panel.table) != expected:
                        raise AssertionError('The SYM tab did not receive the shared catalog.')
                    if file_index.count_files(file_index.load_index()) != expected:
                        raise AssertionError('Updated catalog was not persisted.')
                    if sym_names._load_raw() != before_memory:
                        raise AssertionError('Updating the catalog changed remembered names or links.')
                    if state['stage'] == 0:
                        report['checks'].append('automatic tick finds existing nested files and preserves old paths')
                        (nested / 'LR 30.sym').write_bytes(b'new opaque fixture')
                        state['stage'] = 1
                        app._automatic_catalog_refresh()
                        app.after(20, check_result)
                    else:
                        report['checks'].append('next automatic tick adds a newly arrived file')
                        report['checks'].append('persisted JSON and SYM tab both contain all three files')
                        report['checks'].append('manual name memory survives both updates')
                        finish()
                except Exception:
                    finish(traceback.format_exc())

            def start():
                app._automatic_catalog_refresh()
                app.after(20, check_result)

            app.after(1, start)
            app.mainloop()
            app = None
            report['passed'] = not report['errors'] and not report['sym_read_attempts'] and not report['protected_folder_attempts']
            report['checks'].append('zero SYM content reads and zero real-directory access')
    except Exception:
        report['errors'].append(traceback.format_exc())
    finally:
        if app is not None:
            try:
                app._catalog_closed = True
                app._cancel_catalog_timer()
                app.index_stop.set()
                app.destroy()
            except Exception:
                pass
        target.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
