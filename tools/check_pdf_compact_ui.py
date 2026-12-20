"""Real Tk layout and double-click checks; no production PDFs, clipboard or printer."""
import json
import os
from pathlib import Path
import sys
import tempfile
import traceback
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def main():
    errors, details = [], {}
    with tempfile.TemporaryDirectory(prefix='pdf-compact-ui-', dir=str(ROOT / 'qa')) as folder:
        base = Path(folder).resolve()
        assert (ROOT / 'qa').resolve() in base.parents
        data, project = base / 'data', base / 'ui-test'
        data.mkdir(); project.mkdir()
        os.environ['CUTPLAN_DATA_DIR'] = str(data)
        os.environ['CUTPLAN_TEMPLATES_DIR'] = str(base / 'Templates')
        (data / 'config.json').write_text(json.dumps({'search_drive': '', 'sym_auto_update': False,
            'base_copy_dir': str(base), 'project_name': 'ui-test', 'pdf_last_dir': '', 'last_template': '', 'local_sym_dir': ''}), encoding='utf-8')
        import ui
        import pdf_panel
        import openpyxl
        from PIL import ImageGrab
        from report_table import display_cell
        from tkinter import messagebox
        app = ui.RadanApp()
        app.report_callback_exception = lambda kind, value, tb: errors.append(''.join(traceback.format_exception(kind, value, tb)))
        app.geometry('1200x800+10+10')
        app.notebook.select(app.tab_pdf)
        app.update_idletasks(); app.update()
        panel = app.pdf_panel
        body = [[index + 1, index + 1, 'Лист нержавеющий AISI 304L с пленкой — полная номенклатура ' * 5,
                 'P%d zapusk 914-0.8.pdf' % index, 3, '1.8', (index + 1) / 1000.0, False, None] for index in range(50)]
        report = {'headers': list(pdf_panel.REPORT_HEADERS), 'rows': body, 'files': [], 'errors': [], 'root': str(project)}
        def bounds(widget):
            return widget.winfo_rootx(), widget.winfo_rooty(), widget.winfo_width(), widget.winfo_height()
        def screenshot(widget, name):
            was_topmost = widget.attributes('-topmost')
            widget.attributes('-topmost', True)
            widget.lift()
            widget.update_idletasks(); widget.update()
            if os.name == 'nt':
                import ctypes
                ctypes.windll.dwmapi.DwmFlush()
            x, y, width, height = bounds(widget)
            path = ROOT / 'qa' / name
            try:
                ImageGrab.grab(bbox=(x, y, x + width, y + height)).save(str(path))
            finally:
                widget.attributes('-topmost', was_topmost)
            return str(path)
        def double_click(table, row, column, clock):
            copied = {}
            table.clipboard_clear = lambda: copied.clear()
            table.clipboard_append = lambda text: copied.update(text=text)
            x = int(sum(table.widths[:column]) + 10 - table.body.canvasx(0))
            y = int(row * table.row_height + table.row_height / 2 - table.body.canvasy(0))
            assert 0 <= x < table.body.winfo_width() and 0 <= y < table.body.winfo_height(), (x, y, bounds(table.body))
            for offset, event in ((0, '<ButtonPress-1>'), (30, '<ButtonRelease-1>'),
                                  (100, '<ButtonPress-1>'), (130, '<ButtonRelease-1>')):
                table.body.event_generate(event, x=x, y=y, time=clock + offset)
            app.update_idletasks(); app.update()
            assert copied.get('text') == display_cell(table.get_rows()[row][column], column), copied
        with mock.patch.object(messagebox, 'showinfo', return_value=None), \
                mock.patch.object(messagebox, 'showwarning', return_value=None), \
                mock.patch.object(messagebox, 'showerror', side_effect=lambda title, message, **kwargs: errors.append(title + ': ' + str(message))):
            try:
                names = ('save_current_btn', 'process_all_btn', 'save_report_btn', 'show_report_btn', 'print_btn', 'cancel_btn')
                rectangles = {name: bounds(getattr(panel, name)) for name in names}
                ax, ay, aw, ah = bounds(app)
                for name, (x, y, width, height) in rectangles.items():
                    assert getattr(panel, name).winfo_ismapped(), name
                    assert width > 100 and height > 15 and x >= ax and y >= ay and x + width <= ax + aw and y + height <= ay + ah, (name, rectangles[name], bounds(app))
                panel._pdf_options_canvas.yview_moveto(1)
                app.update_idletasks(); app.update()
                assert rectangles == {name: bounds(getattr(panel, name)) for name in names}
                details.update(window='1200x800', visible_action_buttons=6, actions_stay_fixed_when_options_scroll=True)
                details['tab_screenshot'] = screenshot(app, 'pdf_compact_tab3.png')
                panel.input_dir.set(str(project))
                panel.report_result = report
                with mock.patch.object(panel, '_process') as process:
                    panel.save_current_btn.invoke(); panel.process_all_btn.invoke()
                    assert process.call_args_list == [mock.call(is_batch=False), mock.call(is_batch=True)]
                with mock.patch.object(panel, 'make_report', return_value=report):
                    panel.save_report_btn.invoke()
                saved = project / 'Отчеты' / 'Отчет.xlsx'
                book = openpyxl.load_workbook(str(saved), data_only=False)
                assert book.active.max_row == 51 and book.active['C2'].value == body[0][2]
                assert book.active['G2'].value == body[0][6]
                book.close()
                details['save_report_preserves_full_values'] = True
                fake_report = dict(report, files=['not-a-real-processed-file.pdf'])
                with mock.patch.object(panel, 'make_report', return_value=fake_report), \
                        mock.patch.object(pdf_panel.print_adapter, 'choose_printer', return_value=(mock.Mock(), None)) as printer:
                    panel.print_btn.invoke()
                    printer.assert_called_once()
                    assert panel.last_print_result['cancelled']
                with mock.patch.object(pdf_panel, 'build_project_report', return_value=report):
                    panel.show_report_btn.invoke()
                app.update_idletasks(); app.update()
                table, win = panel._report_table, panel._report_window
                assert table.row_height < 46 and table.header_height < 66 and sum(table.widths) <= 1150
                double_click(table, 0, 2, 1000)
                details.update(row_height=table.row_height, header_height=table.header_height,
                               table_width=sum(table.widths), real_double_click_copies_complete_value=True)
                win.geometry('800x360+20+20')
                app.update_idletasks(); app.update()
                wx, wy, ww, wh = bounds(win)
                for child in win.winfo_children():
                    for button in child.winfo_children():
                        if button.winfo_class() == 'Button':
                            x, y, width, height = bounds(button)
                            assert button.winfo_ismapped() and y + height <= wy + wh and x + width <= wx + ww
                table.body.xview_moveto(0.5); table.body.yview_moveto(0.5)
                app.update_idletasks(); app.update()
                row = int(table.body.canvasy(0) // table.row_height) + 1
                double_click(table, row, 6, 2000)
                assert abs(table.body.xview()[0] - table.header.xview()[0]) < 0.01
                details.update(copy_after_both_scrolls=True, report_save_buttons_visible_at='800x360',
                               system_clipboard_untouched=True, no_real_printer_used=True)
                win.geometry('1200x480+10+10')
                table.body.xview_moveto(0); table.body.yview_moveto(0)
                app.update_idletasks(); app.update()
                details['report_screenshot'] = screenshot(win, 'pdf_compact_report.png')
                win.destroy()
            except Exception:
                errors.append(traceback.format_exc())
            finally:
                app._project_dirty = False
                app.on_closing()
    result = {'passed': not errors, 'errors': errors, 'details': details}
    (ROOT / 'qa' / 'pdf_compact_ui_check.json').write_text(json.dumps(result, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
