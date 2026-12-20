"""Real Tk RNS-name editing, layout, saved-name reload and release on private data."""
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
import traceback
from unittest import mock
import xml.etree.ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
REPORT = ROOT / 'qa' / 'rns_names_ui_check.json'
SCREENSHOT = ROOT / 'qa' / 'rns_names_first_tab.png'


def main():
    import openpyxl
    from PIL import ImageGrab
    (ROOT / 'qa').mkdir(exist_ok=True)
    details, errors = {}, []
    with tempfile.TemporaryDirectory(prefix='rns-name-ui-', dir=str(ROOT / 'qa')) as folder:
        base = Path(folder).resolve()
        data, symbols, project = base / 'data', base / 'symbols', base / 'zapusk 911'
        data.mkdir(); symbols.mkdir(); project.mkdir()
        os.environ['CUTPLAN_DATA_DIR'] = str(data)
        os.environ['CUTPLAN_TEMPLATES_DIR'] = str(base / 'Templates')
        (data / 'config.json').write_text(json.dumps({'sym_auto_update': False, 'search_drive': str(symbols),
                    'base_copy_dir': str(base), 'project_name': 'zapusk 911', 'last_template': '', 'local_sym_dir': ''}), encoding='utf-8')
        specs = [('10.1', 'FE37-1.8kW', '1.0'), ('20.1', 'SS304-2.0kW', '1.5'), ('30.1', 'SS304-2.0kW', '0.8')]
        paths = []
        for code, material, thickness in specs:
            path = symbols / ('LR %s (01-123-24).sym' % code)
            values = [(119, material), (120, thickness), (121, 'mm'), (122, '7'),
                      (162, '2000'), (165, '200'), (166, '30'), (169, 'mm')]
            path.write_text('<RadanAttributes>' + ''.join('<Attr num="%s" value="%s"/>' % pair for pair in values) + '</RadanAttributes>', encoding='utf-8')
            paths.append(path)
        original = project / 'original.xlsx'
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.append(['Запуск в производство №911'])
        sheet.append(['Деталь', 'Сервисные файлы', '№ Технологической инструкции', 'Кол-во по Запуску, шт.'])
        for material, code, tech in (
                ('Лист х/к 1,0х1250х2500мм Ст.08пс', '10.1', ''),
                ('Лист нержавеющий 1,5х1250х2500мм AISI 304L с пленкой для лазерной резки', '20.1', 'ТТИ 123.001'),
                ('Лист нержавеющий 0,8х1250х1800мм AISI 304L с пленкой для лазерной резки', '30.1', '')):
            sheet.append([material])
            sheet.append(['LS ' + code, 'LR %s (01-123-24)' % code, tech, 2])
        book.save(original); book.close()
        original_hash = hashlib.sha256(original.read_bytes()).hexdigest()
        import ui
        import file_index
        from tkinter import messagebox
        app = ui.RadanApp()
        app.withdraw()
        app.geometry('%dx%d+10+10' % (min(1400, app.winfo_screenwidth() - 40),
                                      min(900, app.winfo_screenheight() - 70)))
        app.global_file_index = {file_index.index_key(path.stem): [str(path)] for path in paths}
        app.file_content = '''<?xml version="1.0" encoding="UTF-8"?>
<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails><Units>mm</Units>
<JobName>old launch</JobName><NestFolder>old-folder</NestFolder><Strategy>KEEP-STRATEGY</Strategy>
<UseProjectSheets>n</UseProjectSheets><SheetSource source="single"><Sheet>
<Material>FE37-1.8kW</Material><Thickness>1</Thickness><ThickUnits>mm</ThickUnits>
<SheetX>2500</SheetX><SheetY>1250</SheetY><SheetUnits>mm</SheetUnits><StockID/>
</Sheet></SheetSource></JobDetails><Parts count="0"/></RadanSchedule>'''
        app.template_enc = 'utf-8'
        finished = {'value': False}
        expected_manual = 'P8 zapusk 911-1800x1250-0.8n.rns'

        def fail(message):
            if finished['value']:
                return
            finished['value'] = True
            errors.append(message)
            app._project_dirty = False
            app.destroy()

        app.report_callback_exception = lambda kind, value, tb: fail(''.join(traceback.format_exception(kind, value, tb)))

        def checked():
            if app._first_tab_check_running:
                app.after(20, checked)
                return
            try:
                assert all(item['resolution_state'] == 'available' and not item.get('attributes_error') for item in app._first_tab_items())
                names = list(app.excel_meta['rns_names'].values())
                assert names == ['zapusk 911 -1.0.rns', 'zapusk 911 -1.5n-nofoil.rns', 'zapusk 911-1800x1250-0.8n.rns'], names
                keys = list(app.grouped_parts)
                key = keys[-1]
                app.deiconify()
                app._project_select_name_group(key)
                app.update_idletasks()
                cells = dict(app._project_rns_cells)
                cell = cells[key]
                cell.value.set(expected_manual[:-4])
                assert cell.pending
                app.refresh_tree()
                app.update_idletasks()
                assert app._project_rns_cells[key] is cell
                assert cell.value.get() == expected_manual[:-4] and cell.pending
                assert app._project_save_now(silent=False)
                assert app.excel_meta['rns_names'][key] == expected_manual
                assert not cell.pending
                assert '1800x1250' in app.project_legend_var.get()
                details.update(default_names=names, manual_name=expected_manual,
                               pending_edit_survives_refresh=True, save_commits_active_field=True)
                app.after(150, capture_and_release)
            except Exception:
                fail(traceback.format_exc())

        def capture_and_release():
            try:
                app.update_idletasks()
                def trees(widget):
                    return int(widget.winfo_class() == 'Treeview') + sum(trees(child) for child in widget.winfo_children())
                assert trees(app.tab_main) == 1
                assert len(app.tree['columns']) == 11
                for key, cell in app._project_rns_cells.items():
                    iid = 'group:' + app.excel_meta['group_info'][key]['group_id']
                    bounds = app.tree.bbox(iid, 'rns_name')
                    assert bounds, iid
                    placement = cell.place_info()
                    assert placement and int(placement['y']) == bounds[1] + 2, (bounds, placement)
                    assert len(app.tree.item(iid, 'values')) == len(app.tree['columns'])
                for item in app._first_tab_items():
                    assert len(app.tree.item(item['row_id'], 'values')) == len(app.tree['columns'])
                x, y = app.winfo_rootx(), app.winfo_rooty()
                ImageGrab.grab(bbox=(x, y, x + app.winfo_width(), y + app.winfo_height())).save(str(SCREENSHOT))
                details.update(first_tab_tables=1, editable_fields=3, fields_aligned_to_sheet_rows=True, screenshot=str(SCREENSHOT))
                app._project_generate_all()
                app.after(20, released)
            except Exception:
                fail(traceback.format_exc())

        def released():
            if app._first_tab_check_running or app._project_batch_running:
                app.after(20, released)
                return
            try:
                outputs = list(project.glob('*.rns'))
                assert len(outputs) == 3, (outputs, app.first_tab_summary_var.get())
                target = project / expected_manual
                ns = {'r': 'http://www.radan.com/ns/rns'}
                document = ET.fromstring(target.read_text(encoding='utf-8'))
                assert document.find('r:JobDetails/r:JobName', ns).text == target.stem
                assert document.find('r:JobDetails/r:SheetSource/r:Sheet/r:SheetX', ns).text == '1800'
                assert document.find('r:JobDetails/r:SheetSource/r:Sheet/r:SheetY', ns).text == '1250'
                assert document.find('r:JobDetails/r:Strategy', ns).text == 'KEEP-STRATEGY'
                details.update(released_rns=3, manual_name_used_in_file_and_job=True, actual_sheet_size_preserved=True)
                saved = app.fixed_excel_path
                assert app._load_project_file(saved)
                app.after(20, reopened)
            except Exception:
                fail(traceback.format_exc())

        def reopened():
            if app._first_tab_check_running:
                app.after(20, reopened)
                return
            try:
                assert expected_manual in app.excel_meta['rns_names'].values()
                key = next(key for key, name in app.excel_meta['rns_names'].items() if name == expected_manual)
                assert app._project_rns_cells[key].value.get() == expected_manual
                assert hashlib.sha256(original.read_bytes()).hexdigest() == original_hash
                details.update(manual_name_survives_saved_project_reload=True, original_unchanged=True)
                finished['value'] = True
                app.on_closing()
            except Exception:
                fail(traceback.format_exc())

        with mock.patch.object(messagebox, 'showinfo', return_value=None), \
                mock.patch.object(messagebox, 'askyesno', return_value=True), \
                mock.patch.object(messagebox, 'showwarning', side_effect=lambda title, message, **kwargs: errors.append(title + ': ' + str(message))), \
                mock.patch.object(messagebox, 'showerror', side_effect=lambda title, message, **kwargs: errors.append(title + ': ' + str(message))):
            def start():
                try:
                    assert app._load_project_file(str(original))
                    app.after(20, checked)
                except Exception:
                    fail(traceback.format_exc())
            app.after(0, start)
            app.after(20000, lambda: fail('RNS-name UI test timed out'))
            app.mainloop()
    report = {'passed': not errors, 'errors': errors, 'details': details}
    REPORT.write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
