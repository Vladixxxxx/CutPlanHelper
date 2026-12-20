"""Real Tk workflow smoke test with synthetic XLSX/SYM and isolated storage."""
import argparse
import copy
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
import time
import traceback
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('report', type=Path)
    target = parser.parse_args().report.resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    report = {'passed': False, 'checks': [], 'errors': [], 'protected_attempts': [],
              'unexpected_sym_reads': [], 'storage_isolated': True}
    app = None
    phase = {'allow_sym_reads': False, 'stage': 'initial'}

    def audit(event, values):
        if event not in ('open', 'os.listdir', 'os.scandir', 'os.chdir') or not values:
            return
        value = values[0]
        if not isinstance(value, (str, bytes, os.PathLike)):
            return
        path = os.fsdecode(value)
        if '2 - lr' in [p.casefold() for p in path.replace('/', '\\').split('\\')]:
            report['protected_attempts'].append(path)
            raise PermissionError('Real SYM directory forbidden in diagnostics.')
        if event == 'open' and path.lower().endswith('.sym') and not phase['allow_sym_reads']:
            mode = values[1] if len(values) > 1 else None
            flags = values[2] if len(values) > 2 else 0
            writing = (isinstance(mode, str) and any(c in mode for c in 'wax+')) or (
                isinstance(flags, int) and bool(flags & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC)))
            if not writing:
                report['unexpected_sym_reads'].append(path)
                raise PermissionError('Lookup must be metadata only.')
    try:
        with tempfile.TemporaryDirectory(prefix='firsttab-e2e-', dir=str(target.parent)) as name:
            work = Path(name).resolve()
            if work.parent != target.parent or not work.name.startswith('firsttab-e2e-'):
                raise AssertionError('Unexpected temporary workspace.')
            symbols = work / 'symbols'
            symbols.mkdir()
            nested = symbols / 'nested'
            nested.mkdir()
            one = symbols / 'LR 10.sym'
            a = symbols / 'LR 30.sym'
            b = nested / 'LR 30.sym'
            xml = ('<RadanAttributes><Attr num="119" name="Material" value="FE37"/>'
                   '<Attr num="120" name="Thickness" value="1.0"/>'
                   '<Attr num="122" name="Orientation" value="7"/>'
                   '<Attr num="165" name="Bounding box X" value="200"/>'
                   '<Attr num="166" name="Bounding box Y" value="30"/></RadanAttributes>')
            for path in (one, a, b):
                path.write_text(xml, encoding='utf-8')
            from openpyxl import Workbook, load_workbook
            book = work / 'source.xlsx'
            wb = Workbook()
            sheet = wb.active
            sheet.append(['Запуск в производство №999'])
            sheet.append(['Дец. №', 'Сервисные файлы', 'Кол-во по запуску, шт.', 'Технологической инструкции'])
            sheet.append(['Лист ст3 1,0х1500х3000'])
            for row in [('LS 10', 'LR 10', 'bad', ''), ('LS 20', 'LR 20', 3, ''),
                        ('LS 30', 'LR 30', 2, ''), ('LS 40', 'LR 40', 1, '')]:
                sheet.append(row)
            wb.save(book)
            wb.close()
            before = hashlib.sha256(book.read_bytes()).hexdigest()
            os.environ['CUTPLAN_DATA_DIR'] = str(work / 'data')
            os.environ['CUTPLAN_TEMPLATES_DIR'] = str(work / 'Templates')
            sys.addaudithook(audit)
            import config_store, file_index, sym_links
            cfg = copy.deepcopy(config_store.DEFAULT_CONFIG)
            for key in ('target_rns_dir', 'target_rns_name', 'last_template', 'local_sym_dir', 'sym_last_dir', 'pdf_last_dir'):
                cfg[key] = ''
            cfg.update(search_drive=str(symbols), base_copy_dir=str(work), check_folder=str(work),
                       project_name='test', sym_auto_update=False, orient_enabled=False, prio_enabled=False)
            config_store.save_config(cfg)
            file_index.save_index({'10': [str(one)], '20': [str(symbols / 'missing' / 'LR 20.sym')],
                                   '30': [str(a), str(b)]})
            from ui import RadanApp
            from tkinter import filedialog, messagebox
            filedialog.askopenfilename = lambda **kwargs: str(book)
            messagebox.askyesno = lambda *args, **kwargs: True
            notices = []
            for method in ('showerror', 'showwarning', 'showinfo'):
                setattr(messagebox, method, lambda *args, **kwargs: notices.append(args))
            app = RadanApp()
            app.withdraw()
            app.file_content = ('<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails>'
                                '<Units>mm</Units><UseProjectSheets>n</UseProjectSheets>'
                                '<SheetSource source="single"><Sheet><Material>FE37</Material>'
                                '<Thickness>1.0</Thickness><ThickUnits>mm</ThickUnits>'
                                '<SheetX>2500</SheetX><SheetY>1250</SheetY><SheetUnits>mm</SheetUnits>'
                                '<StockID/></Sheet></SheetSource></JobDetails><Parts count="0"/></RadanSchedule>')
            app.template_enc = 'utf-8'
            deadline = time.monotonic() + 20

            def finish(error=None):
                if error:
                    report['errors'].append(str(error))
                app.on_closing()

            def check():
                if time.monotonic() > deadline:
                    finish('Timed out during ' + phase['stage'])
                    return
                if app._first_tab_check_running:
                    app.after(20, check)
                    return
                try:
                    items = app._first_tab_items()
                    by_name = {item['excel_name']: item for item in items}
                    stage = phase['stage']
                    if stage == 'initial':
                        assert len(app._first_tab_qty_errors()) == 1
                        assert by_name['20']['resolution_state'] == 'unavailable'
                        assert by_name['30']['resolution_state'] == 'ambiguous'
                        assert by_name['40']['resolution_state'] == 'missing'
                        report['checks'].append('invalid quantity and all metadata status types are visible')
                        app._apply_first_tab_quantity(by_name['10']['qty_sources'][0], '5')
                        phase['stage'] = 'quantity'
                    elif stage == 'quantity':
                        assert not app._first_tab_qty_errors()
                        assert by_name['10']['qty'] == '5'
                        app.only_problems_var.set(True)
                        app.refresh_tree()
                        assert by_name['10']['row_id'] not in app.tree.get_children()
                        assert by_name['30']['row_id'] in app._first_tab_table_map
                        report['checks'].append('quantity edit preserves source and problem filter keeps row identities')
                        app._confirm_first_tab_symbol(by_name['30'], str(b), 'LR 30')
                        phase['stage'] = 'choice'
                    elif stage == 'choice':
                        assert by_name['30']['server_path'] == str(b)
                        assert sym_links.lookup('30')['server_path'] == str(b)
                        report['checks'].append('selected duplicate persists its exact full path')
                        phase['allow_sym_reads'] = True
                        app.generate_rns()
                        phase['stage'] = 'production'
                    elif stage == 'production':
                        prod = Path(app.target_rns_dir.get()) / app.target_rns_name.get()
                        assert not prod.exists()
                        report['checks'].append('unavailable and missing SYM block production RNS')
                        app.rns_mode_var.set('draft')
                        app._update_rns_preview()
                        app.generate_rns()
                        phase['stage'] = 'draft'
                    elif stage == 'draft':
                        import rns_release
                        draft = Path(app.target_rns_dir.get()) / rns_release.release_filename(app.target_rns_name.get(), 'draft')
                        root = ET.fromstring(draft.read_text(encoding='utf-8'))
                        ns = {'r': 'http://www.radan.com/ns/rns'}
                        parts = root.findall('r:Parts/r:Part', ns)
                        assert len(parts) == 2 and sum(int(p.findtext('r:Number', namespaces=ns)) for p in parts) == 7
                        assert root.findtext('r:JobDetails/r:SheetSource/r:Sheet/r:SheetX', namespaces=ns) == '3000'
                        assert (Path(str(draft) + '.пропуски.txt')).is_file()
                        report['checks'].append('marked draft contains only verified parts, original size and omission report')
                        phase['stage'] = 'fixed'
                        def close_review():
                            dialog = app._first_tab_review_dialog
                            assert not app.fixed_excel_path
                            report['checks'].append('Excel write has not started before problem review closes')
                            if dialog is not None:
                                dialog._close()
                        app.after(50, close_review)
                        app.make_fixed_excel()
                    elif stage == 'fixed':
                        if not app.fixed_excel_path:
                            app.after(20, check)
                            return
                        corrected = load_workbook(app.fixed_excel_path)
                        assert corrected.active['C4'].value == 5
                        corrected.close()
                        assert hashlib.sha256(book.read_bytes()).hexdigest() == before
                        report['checks'].append('corrected Excel has numeric edit and original source remains unchanged')
                        report['passed'] = True
                        finish()
                        return
                    app.after(20, check)
                except Exception:
                    finish(traceback.format_exc())

            def gui_error(kind, error, tb):
                finish(''.join(traceback.format_exception(kind, error, tb)))
            app.report_callback_exception = gui_error
            app.load_from_excel()
            app.after(20, check)
            app.mainloop()
            app = None
            report['passed'] = report['passed'] and not report['errors'] and not report['protected_attempts'] and not report['unexpected_sym_reads']
    except Exception:
        report['errors'].append(traceback.format_exc())
        report['passed'] = False
    finally:
        if app is not None:
            try:
                app._catalog_closed = True
                app._cancel_first_tab_check()
                app._cancel_catalog_timer()
                app.destroy()
            except Exception:
                pass
        target.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
