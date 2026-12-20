"""Cross-tab integration on generated temporary projects only; no printer/server."""
import hashlib
import json
import os
from pathlib import Path
import sys
import tempfile
import traceback

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def main():
    import openpyxl
    import fitz
    with tempfile.TemporaryDirectory(prefix='cross-tab-', dir=str(ROOT / 'qa')) as work:
        base = Path(work).resolve()
        assert (ROOT / 'qa').resolve() in base.parents, base
        data, symbols, project = base / 'data', base / 'symbols', base / 'zapusk 42'
        data.mkdir(); symbols.mkdir(); project.mkdir()
        os.environ['CUTPLAN_DATA_DIR'] = str(data)
        os.environ['CUTPLAN_TEMPLATES_DIR'] = str(base / 'Templates')
        (data / 'config.json').write_text(json.dumps({
            'sym_auto_update': False, 'search_drive': str(symbols), 'base_copy_dir': str(base),
            'project_name': 'zapusk 42', 'last_template': '', 'local_sym_dir': '', 'pdf_last_dir': ''}),
            encoding='utf-8')
        symbol_paths = []
        for code, x, y, area in (('10.1', 300, 20, 1000), ('20.1', 20, 300, 2000)):
            path = symbols / ('LR %s (01-123-24).sym' % code)
            values = [(119, 'FE37-1.8kW'), (120, '1'), (121, 'mm'), (122, '7'),
                      (162, str(area)), (165, str(x)), (166, str(y)), (169, 'mm')]
            path.write_text('<RadanAttributes>' + ''.join(
                '<Attr num="%s" value="%s"/>' % pair for pair in values) + '</RadanAttributes>', encoding='utf-8')
            symbol_paths.append(path)
        original = project / 'original.xlsx'
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.append(['Запуск в производство №42'])
        sheet.append(['Деталь', 'Сервисные файлы', '№ Технологической инструкции', 'Кол-во по Запуску, шт.'])
        sheet.append(['01.00002 Лист х/к 1,0х1250х2500мм Ст.08пс'])
        sheet.append(['LS 10.1', 'LR 10.1 (01-123-24)', '', 2])
        sheet.append(['LS 20.1', 'LR 20.1 (01-123-24)', '', 3])
        book.save(original); book.close()
        original_hash = hashlib.sha256(original.read_bytes()).hexdigest()
        # A processed output must reach the report but never be treated as input.
        reports = project / 'Отчеты'
        reports.mkdir()
        with fitz.open() as document:
            page = document.new_page(width=400, height=400)
            page.insert_text((20, 20), 'Drawing Name LR 10.1 (01-123-24)\nMaterial FE37-1.8\n'
                             'Sheet Size 2500x1250\nNumber of Sheets 1\nRun Time 0 Hrs. 3 Min. 0 Sec.')
            document.save(str(reports / '1.8_01_LR_10.1.pdf'))
        import ui
        import file_index
        import pdf_report
        import verify_grouped
        from tkinter import messagebox
        app = ui.RadanApp()
        app.withdraw()
        app.global_file_index = {file_index.index_key(path.stem): [str(path)] for path in symbol_paths}
        app.file_content = ('<?xml version="1.0" encoding="UTF-8"?><RadanSchedule xmlns="http://www.radan.com/ns/rns">'
                            '<JobDetails><Units>mm</Units><JobName>old</JobName><NestFolder>old</NestFolder>'
                            '<SheetSource source="single"><Sheet><Material>FE37</Material><Thickness>1</Thickness>'
                            '<ThickUnits>mm</ThickUnits><SheetX>2500</SheetX><SheetY>1250</SheetY>'
                            '<SheetUnits>mm</SheetUnits><StockID/></Sheet></SheetSource></JobDetails>'
                            '<Parts count="0"/></RadanSchedule>')
        app.template_enc = 'utf-8'
        errors, details = [], {}
        state = {'step': 0}
        NOTES = []

        def fail(message):
            if message not in errors:
                errors.append(message)
            finish()

        def finish():
            if state.get('closed'):
                return
            state['closed'] = True
            try:
                app._project_dirty = False
                app.on_closing()
            except Exception:
                errors.append(traceback.format_exc())

        def wait_check(next_step):
            if app._first_tab_check_running:
                app.after(20, lambda: wait_check(next_step))
                return
            try:
                next_step()
            except Exception:
                fail(traceback.format_exc())

        def after_load():
            try:
                assert app._project_context()['root'] == str(project)
                assert app.pdf_panel.input_dir.get() == str(project), app.pdf_panel.input_dir.get()
                context = app.pdf_panel.project_context
                assert context.get('fixed_excel') == app.fixed_excel_path, context.get('fixed_excel')
                assert len(app._first_tab_items()) == 2
                assert all(item['resolution_state'] == 'available' for item in app._first_tab_items())
                app.only_problems_var.set(True); app.refresh_tree()
                assert app.tree.get_children() == ()
                app.only_problems_var.set(False); app.refresh_tree()
                assert len(app.tree.get_children()) == 1
                assert len(app.tree.get_children(app.tree.get_children()[0])) == 2
                result = verify_grouped.compare_project(str(project), app.fixed_excel_path, context=app._project_context())
                assert not result['errors'], result['errors']
                assert len(result['rows']) == 2
                details['verify_groups'] = sorted({row['group'] for row in result['rows']})
                report = pdf_report.build_project_report(str(project), corrected_excel=app.fixed_excel_path,
                                                         context=app._project_context())
                assert report['files'], report['errors']
                assert len(report['rows']) == 1, report['rows']
                details['report'] = {'headers': report['headers'], 'row': report['rows'][0]}
                app._accept_pdf_report(report)
                assert len(app.report_tree.get_rows()) == 1
                app._project_generate_all()
                app.after(20, lambda: wait_check(wait_release_then_release))
            except Exception:
                fail(traceback.format_exc())

        def wait_release_then_release():
            # The pre-release check finishes first; the batch runs after it.
            if app._first_tab_check_running or app._project_batch_running:
                app.after(30, wait_release_then_release)
                return
            after_release()

        def after_release():
            try:
                generated = list(project.glob('*.rns'))
                assert len(generated) == 1, (generated, app.first_tab_summary_var.get(), getattr(app, '_project_batch_messages', []), NOTES)
                rns = generated[0]
                after = verify_grouped.compare_project(str(project), app.fixed_excel_path, context=app._project_context())
                assert not after['errors'], (after['errors'], NOTES)
                assert all(row['level'] in ('ok', 'warn') for row in after['rows']), (after['rows'], NOTES)
                assert all(row['rns'] == row['excel'] for row in after['rows']), after['rows']
                app._move_project_rows([item['row_id'] for item in app._first_tab_items()][:1], app.current_group.get())
                assert hashlib.sha256(original.read_bytes()).hexdigest() == original_hash
                details.update(original_unchanged=True, generated=rns.name,
                               status_summary=app.first_tab_summary_var.get(),
                               verify_after_release=[row['status'] for row in after['rows']])
                finish()
            except Exception:
                fail(traceback.format_exc())

        with mock_patch(messagebox) as patches:
            NOTES = patches.notes
            def start():
                try:
                    assert app._load_project_file(str(original))
                    app.after(20, lambda: wait_check(after_load))
                except Exception:
                    fail(traceback.format_exc())
            app.after(0, start)
            app.after(20000, lambda: fail('cross-tab workflow timed out'))
            app.mainloop()
        print(json.dumps({'passed': not errors, 'errors': errors, 'details': details},
                         ensure_ascii=False, indent=2, default=str))
        return 0 if not errors else 1


def mock_patch(messagebox):
    from unittest import mock
    parent = mock.patch.object
    notes = []
    class Patches:
        def __enter__(self):
            self.stack = []
            self.notes = notes
            def record(kind):
                def handler(*a, **k):
                    notes.append((kind, a))
                    return None
                return handler
            for name in ('showinfo', 'showwarning', 'showerror'):
                patch = parent(messagebox, name, side_effect=record(name))
                patch.start(); self.stack.append(patch)
            ask = parent(messagebox, 'askyesno', return_value=True)
            ask.start(); self.stack.append(ask)
            return self
        def __exit__(self, *exc):
            for patch in reversed(self.stack):
                patch.stop()
            return False
    return Patches()


if __name__ == '__main__':
    raise SystemExit(main())
