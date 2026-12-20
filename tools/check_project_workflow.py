"""Real Tk/worker integration on generated temporary files, never user projects."""
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
import traceback
import xml.etree.ElementTree as ET
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def main():
    import openpyxl
    with tempfile.TemporaryDirectory(prefix='project-ui-', dir=str(ROOT/'qa')) as work:
        base = Path(work).resolve()
        assert (ROOT/'qa').resolve() in base.parents
        data, symbols, project = base/'data', base/'symbols', base/'zapusk 42'
        data.mkdir(); symbols.mkdir(); project.mkdir()
        os.environ['CUTPLAN_DATA_DIR'] = str(data)
        os.environ['CUTPLAN_TEMPLATES_DIR'] = str(base/'Templates')
        (data/'config.json').write_text(json.dumps({'sym_auto_update': False, 'search_drive': str(symbols),
                'base_copy_dir': str(base), 'project_name': 'zapusk 42', 'last_template': '', 'local_sym_dir': ''}), encoding='utf-8')
        paths = []
        for code, x, y, area, orient in (('10.1', 300, 20, 1000, 1), ('20.1', 20, 300, 2000, 7)):
            path = symbols/('LR %s (01-123-24).sym' % code)
            values = [(119, 'FE37-1.8kW'), (120, '1'), (121, 'mm'), (122, str(orient)),
                      (162, str(area)), (165, str(x)), (166, str(y)), (169, 'mm')]
            path.write_text('<RadanAttributes>' + ''.join('<Attr num="%s" value="%s"/>' % pair for pair in values) + '</RadanAttributes>', encoding='utf-8')
            paths.append(path)
        original = project/'original.xlsx'
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.append(['Запуск в производство №42'])
        sheet.append(['Деталь', 'Сервисные файлы', '№ Технологической инструкции', 'Кол-во по Запуску, шт.'])
        sheet.append(['01.00002 Лист х/к 1,0х1250х2500мм Ст.08пс'])
        sheet.append(['LS 10.1', 'LR 10.1 (01-123-24)', '', 2])
        sheet.append(['LS 20.1', 'LR 20.1 (01-123-24)', '', 3])
        book.save(original); book.close()
        original_hash = hashlib.sha256(original.read_bytes()).hexdigest()
        import ui
        import file_index
        from tkinter import messagebox
        app = ui.RadanApp()
        app.withdraw()
        app.global_file_index = {file_index.index_key(path.stem): [str(path)] for path in paths}
        app.file_content = '''<?xml version="1.0" encoding="UTF-8"?>
<RadanSchedule xmlns="http://www.radan.com/ns/rns"><JobDetails><Units>mm</Units>
<JobName>old launch</JobName><NestFolder>old-folder</NestFolder><Strategy>KEEP-MACHINE-STRATEGY</Strategy>
<UseProjectSheets>n</UseProjectSheets><SheetSource source="single"><Sheet>
<Material>FE37-1.8kW</Material><Thickness>1</Thickness><ThickUnits>mm</ThickUnits>
<SheetX>2500</SheetX><SheetY>1250</SheetY><SheetUnits>mm</SheetUnits><StockID/>
</Sheet></SheetSource></JobDetails><Parts count="0"/></RadanSchedule>'''
        app.template_enc = 'utf-8'
        errors, details = [], {}
        finished = {'value': False}
        def fail(message):
            if finished['value']:
                return
            finished['value'] = True
            errors.append(message)
            app._project_dirty = False
            app.on_closing()
        def wait_checked():
            if app._first_tab_check_running:
                app.after(20, wait_checked)
                return
            try:
                items = app._first_tab_items()
                assert len(items) == 2
                assert all(item['resolution_state'] == 'available' for item in items), items
                assert all(not item.get('attributes_error') for item in items), items
                assert [item['attributes']['orient'] for item in items] == ['1', '6'], items
                assert [item['attributes']['priority'] for item in items] == ['9', '1'], items
                assert Path(app.fixed_excel_path).is_file()
                app.only_problems_var.set(True)
                app.refresh_tree()
                assert app.tree.get_children() == ()
                app._project_generate_all()
                app.after(20, wait_released)
            except Exception:
                fail(traceback.format_exc())
        def wait_released():
            if app._first_tab_check_running or app._project_batch_running:
                app.after(20, wait_released)
                return
            try:
                targets = list(project.glob('*.rns'))
                assert len(targets) == 1, (targets, app.first_tab_summary_var.get())
                root = ET.fromstring(targets[0].read_text(encoding='utf-8'))
                ns = {'r': 'http://www.radan.com/ns/rns'}
                parts = root.findall('r:Parts/r:Part', ns)
                assert len(parts) == 2
                assert sum(int(part.find('r:Number', ns).text) for part in parts) == 5
                assert [part.find('r:Priority', ns).text for part in parts] == ['9', '1']
                assert [part.find('r:Orient', ns).text for part in parts] == ['1', '6']
                assert root.find('r:JobDetails/r:JobName', ns).text == targets[0].stem
                assert root.find('r:JobDetails/r:Strategy', ns).text == 'KEEP-MACHINE-STRATEGY'
                assert 'zapusk 42' in root.find('r:JobDetails/r:NestFolder', ns).text
                assert hashlib.sha256(original.read_bytes()).hexdigest() == original_hash
                details.update(positions=2, quantity=5, orientations=['1','6'], priorities=['9','1'],
                               filtered_view_did_not_filter_release=True, original_unchanged=True,
                               rns_name=targets[0].name, root_context=app._project_context()['root'])
                finished['value'] = True
                app.on_closing()
            except Exception:
                fail(traceback.format_exc())
        with mock.patch.object(messagebox, 'showinfo', return_value=None), \
                mock.patch.object(messagebox, 'showwarning', side_effect=lambda title, message, **kwargs: errors.append(title + ': ' + str(message))), \
                mock.patch.object(messagebox, 'showerror', side_effect=lambda title, message, **kwargs: errors.append(title + ': ' + str(message))):
            def start():
                try:
                    assert app._load_project_file(str(original))
                    app.after(20, wait_checked)
                except Exception:
                    fail(traceback.format_exc())
            app.after(0, start)
            app.after(15000, lambda: fail('UI workflow timed out'))
            app.mainloop()
        print(json.dumps({'passed': not errors, 'errors': errors, 'details': details}, ensure_ascii=False, indent=2))
        return 0 if not errors else 1


if __name__ == '__main__':
    raise SystemExit(main())
