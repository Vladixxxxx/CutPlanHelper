"""Safe diagnostics for the frozen application: no user's configuration or scans."""
import copy
import importlib
import json
import os
from pathlib import Path
import struct
import sys
import tempfile
import traceback


def host_environment():
    """Record the actual Windows version, separate from a successful smoke test."""
    bits = struct.calcsize('P') * 8
    version = None
    workstation = False
    if os.name == 'nt':
        detected = sys.getwindowsversion()
        version = tuple(getattr(detected, 'platform_version',
                                (detected.major, detected.minor, detected.build)))
        workstation = getattr(detected, 'product_type', 1) == 1
    return {'windows_platform_version': list(version) if version is not None else None,
            'native_windows7_sp1_x64': bool(version is not None and version[:2] == (6, 1)
                                          and version[2] >= 7601 and workstation and bits == 64)}


def _wait_for_ui(app, ready, label, timeout_ms=10000):
    """Wait through the real Tk event loop, never sleep or call Tk in a worker."""
    passed = [False]
    poll = [None]

    def check():
        poll[0] = None
        if ready():
            passed[0] = True
            app.quit()
        else:
            poll[0] = app.after(25, check)

    timeout = app.after(timeout_ms, app.quit)
    poll[0] = app.after(0, check)
    try:
        app.mainloop()
    finally:
        for timer in (poll[0], timeout):
            if timer is not None:
                app.after_cancel(timer)
    if not passed[0]:
        raise AssertionError('PDF diagnostic timed out: ' + label)


def _check_pdf_opening(app, report, folder):
    """Exercise actual PDF workers and ImageTk in an isolated, hidden window."""
    from pdf_editor import pdf_file_signature
    panel = app.pdf_panel

    def loaded():
        return (not panel._loading and panel._file_worker_request is None
                and panel._preview_worker_request is None)

    _wait_for_ui(app, loaded, 'initial saved-folder load')
    if not panel.pdf_files:
        raise AssertionError('The saved PDF folder did not load any source cards.')
    files = list(panel.pdf_files)
    before = {name: pdf_file_signature(os.path.join(folder, name)) for name in files}
    first = files[0]
    panel.listbox.selection_clear(0, 'end')
    panel.listbox.selection_set(0)
    panel.on_file_select(None)
    # The hidden diagnostic canvas has no mapped size. Supply a fixed viewport
    # to the same real renderer; PhotoImage still must be created on the Tk thread.
    panel._preview_request_id += 1
    request_id = panel._preview_request_id
    panel._pending_preview = (request_id, panel.load_token, folder, first, 600, 480,
                              copy.deepcopy(panel.file_data[first]['source_signature']))
    panel._start_pending_preview()
    _wait_for_ui(app, lambda: (panel._preview_worker_request is None
                              and panel._pending_preview is None
                              and panel.tk_img is not None), 'first-card preview')
    pixels = [panel.tk_img.width(), panel.tk_img.height()]
    if min(pixels) <= 0 or not panel.canvas.find_withtag('bg'):
        raise AssertionError('The PDF worker did not install a nonempty canvas image.')
    panel.load_file_list()
    _wait_for_ui(app, loaded, 'repeat folder refresh')
    if panel.pdf_files != files:
        raise AssertionError('The repeat PDF refresh lost cards.')
    after = {name: pdf_file_signature(os.path.join(folder, name)) for name in files}
    if before != after:
        raise AssertionError('Read-only PDF diagnostics changed a source card.')
    report['pdf_opening'] = {'saved_folder': folder, 'source_files': files,
        'initial_load_complete': True, 'preview_pixels': pixels,
        'repeat_load_complete': True, 'source_cards_unchanged': True,
        'corrected_excel_required_for_preview': False,
        'preview_viewport': '600x480 in the hidden diagnostic window'}
    report['checks'].append('saved nonempty PDF folder: load, actual preview and repeat refresh')


def run_self_test(report_path):
    report_path = Path(report_path).resolve()
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report = {
        'python': sys.version,
        'bits': struct.calcsize('P') * 8,
        'frozen': bool(getattr(sys, 'frozen', False)),
        'storage_isolated': True,
        'blocked_folder_attempts': [],
        'checks': [],
        'errors': [],
    }
    report.update(host_environment())

    def forbid_protected_folder(event, args):
        if event not in ('open', 'os.listdir', 'os.scandir', 'os.chdir') or not args:
            return
        value = args[0]
        if not isinstance(value, (str, bytes, os.PathLike)):
            return
        value = os.fsdecode(value)
        if '2 - lr' in [part.casefold() for part in value.replace('/', '\\').split('\\')]:
            report['blocked_folder_attempts'].append(value)
            raise PermissionError('Diagnostics must not access the protected folder.')

    sys.addaudithook(forbid_protected_folder)
    keys = ('CUTPLAN_DATA_DIR', 'CUTPLAN_TEMPLATES_DIR')
    previous = {key: os.environ.get(key) for key in keys}
    app = None
    try:
        with tempfile.TemporaryDirectory(prefix='isolated-startup-', dir=str(report_path.parent)) as work:
            os.environ['CUTPLAN_DATA_DIR'] = os.path.join(work, 'data')
            os.environ['CUTPLAN_TEMPLATES_DIR'] = os.path.join(work, 'Templates')
            for name in ('fitz', 'PIL.Image', 'PIL.ImageTk', 'openpyxl', 'tkinter'):
                importlib.import_module(name)
                report['checks'].append('import ' + name)

            import config_store
            cfg = copy.deepcopy(config_store.DEFAULT_CONFIG)
            for key in ('search_drive', 'target_rns_dir', 'target_rns_name', 'last_template',
                        'local_sym_dir', 'sym_last_dir', 'pdf_last_dir'):
                cfg[key] = ''
            cfg['base_copy_dir'] = work
            cfg['check_folder'] = work
            cfg['project_name'] = 'self-test'
            cfg['sym_auto_update'] = False
            requested_pdf_folder = os.environ.get('CUTPLAN_SELF_TEST_PDF_DIR', '').strip()
            if requested_pdf_folder:
                from pdf_report import normalize_project_root
                pdf_folder = normalize_project_root(requested_pdf_folder)
                if not os.path.isdir(pdf_folder):
                    raise ValueError('PDF diagnostic folder does not exist: ' + pdf_folder)
            else:
                pdf_folder = os.path.join(work, 'self-test')
                os.makedirs(pdf_folder)
                import fitz
                with fitz.open() as document:
                    page = document.new_page(width=595, height=842)
                    page.insert_text((30, 40), 'Drawing Name startup-card\nMaterial FE37\n'
                        'Sheet Size 2500x1250\nNumber of Sheets 1\nLR 1.2 1')
                    document.save(os.path.join(pdf_folder, 'startup-card.pdf'))
            cfg['base_copy_dir'] = os.path.dirname(pdf_folder)
            cfg['project_name'] = os.path.basename(pdf_folder)
            cfg['check_folder'] = pdf_folder
            cfg['pdf_last_dir'] = pdf_folder
            config_store.save_config(cfg)

            from ui import RadanApp
            app = RadanApp()
            app.withdraw()

            def gui_error(kind, value, tb):
                report['errors'].append(''.join(traceback.format_exception(kind, value, tb)))

            app.report_callback_exception = gui_error
            app.update_idletasks()
            app.update()
            _check_pdf_opening(app, report, pdf_folder)
            report['window_title'] = app.title()
            report['tabs'] = [app.notebook.tab(tab, 'text') for tab in app.notebook.tabs()]
            columns = app.orient_rules_tree['columns']
            if len(columns) != 11 or 'align' not in columns:
                raise AssertionError('Orientation rule table has inconsistent columns.')
            for iid in app.orient_rules_tree.get_children():
                if len(app.orient_rules_tree.item(iid, 'values')) != len(columns):
                    raise AssertionError('Orientation rule row loses a value.')
            report['checks'].append('create and update all GUI tabs')
            report['checks'].append('all 11 orientation rule columns and values')
            if tuple(app.check_tree['columns']) != ('group', 'part', 'excel', 'rns', 'drg', 'diff', 'status', 'sources'):
                raise AssertionError('The quantity verification table must expose the exact RNS group.')
            report['checks'].append('eight verification columns including RNS group and full source values')
            if app.sym_panel.folder_var is not app.search_drive:
                raise AssertionError('SYM tab and search use different catalog roots.')
            if app.sym_panel.auto_update_var is not app.sym_auto_update_var:
                raise AssertionError('SYM tab does not use the shared auto-update setting.')
            if app.btn_update_index is not app.sym_panel.scan_btn:
                raise AssertionError('The application still has a separate index-update control.')
            app.sym_panel.refresh_catalog_view()
            report['checks'].append('shared flat SYM catalog and one update control')
            report['checks'].append('catalog auto-update disabled in isolated diagnostics')
            if app.check_sym_materials_var.get():
                raise AssertionError('Technological SYM material equality check must default to disabled.')
            for control in (app.check_sym_materials_btn, app.settings_check_sym_materials_btn):
                if str(control.cget('variable')) != str(app.check_sym_materials_var):
                    raise AssertionError('The material-check controls do not share one setting.')
            for enabled in (True, False):
                app.check_sym_materials_var.set(enabled)
                if app._project_rules_cfg()['check_sym_materials'] is not enabled:
                    raise AssertionError('The worker snapshot loses the material-check setting.')
                if config_store.load_config()['check_sym_materials'] is not enabled:
                    raise AssertionError('The material-check selection is not persisted.')
            report['checks'].append('optional SYM material check: off by default, shared controls, saved selection')
            from pdf_report import report_row
            if report_row({'out_name': '1.3_01_P60 zapusk 913-0.6.pdf'}, 1)[3] != 'P60 zapusk 913-0.6':
                raise AssertionError('The report still displays service markers in the layout name.')
            report['checks'].append('clean layout names in PDF reports; physical file names unchanged')
            # Load and type only the Win7 native APIs; never open PrintDlg or spool a job.
            import ctypes
            from print_adapter import BITMAPINFO, BITMAPINFOHEADER, PRINTDLGW, WindowsPrintBackend
            if (ctypes.sizeof(BITMAPINFOHEADER), ctypes.sizeof(BITMAPINFO), ctypes.sizeof(PRINTDLGW)) != (40, 44, 120):
                raise AssertionError('The Win7 x64 printer structures have incorrect sizes.')
            native_backend = WindowsPrintBackend()
            if not native_backend.gdi.StretchDIBits.argtypes or not native_backend.dialog.PrintDlgW.argtypes:
                raise AssertionError('The native printer API entry points are not typed.')
            report['checks'].append('load typed Win7 PrintDlgW/StretchDIBits APIs without dialog or spooling')

            app.local_conflicts = [{'excel_name': 'test', 'server': 'server', 'local': 'local',
                                    'item': {'part_name': 'test'}}]
            app.show_local_conflicts()
            app.update_idletasks()
            report['checks'].append('open local conflict dialog')
            app.destroy()
            app = None
            import fitz
            import PIL
            import openpyxl
            report['libraries'] = {'PyMuPDF': fitz.VersionBind, 'Pillow': PIL.__version__,
                                   'openpyxl': openpyxl.__version__}
    except Exception:
        report['errors'].append(traceback.format_exc())
    finally:
        if app is not None:
            try:
                app.destroy()
            except Exception:
                pass
        for key, value in previous.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value
    report['passed'] = not report['errors'] and not report['blocked_folder_attempts']
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    return report['passed']
