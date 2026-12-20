"""Compact report rendering, complete cell copying and accessible PDF actions."""
import ast
from pathlib import Path
import sys
import types
import unittest
from unittest import mock
import tkinter as tk

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import pdf_panel
from pdf_report import REPORT_HEADERS
from report_table import ReportTable, display_cell, ellipsize


def rows(count=8):
    return [[index + 1, index + 1, 'Длинная номенклатура материала ' * 12,
             'P%d zapusk 914-0.8.pdf' % index, 3, '1.8', 0.125 + index / 1000.0,
             index % 2 == 0, None] for index in range(count)]


def fake_table(data=None):
    table = ReportTable.__new__(ReportTable)
    table.headers = list(REPORT_HEADERS)
    table.widths = [42, 88, 280, 210, 102, 78, 132, 64, 116]
    table.row_height = 26
    table.body, table.header = mock.Mock(), mock.Mock()
    table.body.canvasx.side_effect = lambda value: value
    table.body.canvasy.side_effect = lambda value: value
    table.body.winfo_width.return_value = 800
    table.body.winfo_height.return_value = 200
    table.body.xview.return_value = (0.0, 1.0)
    table.body.yview.return_value = (0.0, 1.0)
    table._copy_info_var = mock.Mock()
    table.clipboard_clear, table.clipboard_append = mock.Mock(), mock.Mock()
    table.update_idletasks = mock.Mock()
    table.after = mock.Mock(return_value='copy-timer')
    table.after_cancel = mock.Mock()
    table.set_rows(rows() if data is None else data)
    return table


class CompactReportTests(unittest.TestCase):
    def test_ellipsize_fits_width_and_preserves_source_text(self):
        original = 'Очень длинный материал для карты раскроя'
        text = ellipsize(original, 80, lambda value: len(value) * 7)
        self.assertTrue(text.endswith('…'))
        self.assertLessEqual(len(text) * 7, 80)
        self.assertEqual(original, 'Очень длинный материал для карты раскроя')

    def test_ellipsize_short_and_multiline_values_are_single_line(self):
        self.assertEqual(ellipsize('abc', 30, lambda value: len(value) * 6), 'abc')
        self.assertEqual(ellipsize('a\nb\tc', 100, lambda value: len(value) * 6), 'a b c')
        self.assertEqual(ellipsize('long', 2, lambda value: len(value) * 6), '')

    def test_compact_render_does_not_wrap_text_into_other_rows(self):
        table = fake_table()
        for call in table.body.create_text.call_args_list:
            self.assertNotIn('width', call.kwargs)
            self.assertNotIn('\n', call.kwargs['text'])
        self.assertLessEqual(sum(table.widths), 1150)
        self.assertEqual(table.get_rows(), rows())

    def test_double_click_copies_complete_material_not_the_ellipsis(self):
        table = fake_table()
        result = table.copy_event(types.SimpleNamespace(x=140, y=10, widget=table.body))
        self.assertEqual(result, 'break')
        table.clipboard_append.assert_called_once_with(rows()[0][2])
        table._copy_info_var.set.assert_called_once()
        self.assertIn('полное значение', table._copy_info_var.set.call_args[0][0])

    def test_copy_coordinates_follow_both_scroll_offsets(self):
        table = fake_table()
        table.body.canvasx.side_effect = lambda value: value + 310
        table.body.canvasy.side_effect = lambda value: value + 3 * table.row_height
        table.copy_event(types.SimpleNamespace(x=510, y=13, widget=table.body))
        table.clipboard_append.assert_called_once_with('0.128')

    def test_click_outside_body_does_not_clear_clipboard_after_scroll(self):
        table = fake_table()
        table.body.canvasy.side_effect = lambda value: value + 3 * table.row_height
        table.body.canvasx.side_effect = lambda value: value + 310
        for x, y in ((-1, 1), (1, -1), (800, 1), (1, 200)):
            table.copy_event(types.SimpleNamespace(x=x, y=y, widget=table.body))
        table.clipboard_clear.assert_not_called()
        table.clipboard_append.assert_not_called()

    def test_empty_cell_copy_uses_empty_value_and_preserves_none_data(self):
        table = fake_table()
        self.assertTrue(table.copy_cell(0, 8))
        table.clipboard_append.assert_called_once_with('')
        self.assertIsNone(table.get_rows()[0][8])

    def test_invalid_indexes_do_not_access_clipboard(self):
        table = fake_table()
        for row, column in ((-1, 0), (100, 0), (0, -1), (0, 9)):
            self.assertFalse(table.copy_cell(row, column))
        table.clipboard_clear.assert_not_called()

    def test_clipboard_failure_is_reported_without_callback_exception(self):
        table = fake_table()
        table.clipboard_clear.side_effect = tk.TclError('clipboard busy')
        self.assertFalse(table.copy_cell(0, 2))
        table.clipboard_append.assert_not_called()
        self.assertIn('недоступен', table._copy_info_var.set.call_args[0][0])

    def test_displayed_numeric_precision_and_booleans_are_kept(self):
        self.assertEqual(display_cell(0.1236, 6), '0.124')
        self.assertEqual(display_cell(2.0, 5), '2.0')
        self.assertEqual(display_cell(True, 7), '✓')
        self.assertEqual(display_cell(False, 7), '')

    def test_only_repeated_material_cells_are_gray(self):
        table = fake_table()
        self.assertEqual(table.get_cell_color(0, 2), '#000000')
        self.assertEqual(table.get_cell_color(1, 2), '#808080')
        self.assertEqual(table.get_cell_color(1, 3), '#000000')

    def test_table_refresh_preserves_scroll_and_complete_rows(self):
        table = fake_table()
        table.body.xview.return_value = (0.2, 0.8)
        table.body.yview.return_value = (0.4, 0.7)
        table.set_rows(rows())
        table.body.xview_moveto.assert_called_with(0.2)
        table.header.xview_moveto.assert_called_with(0.2)
        table.body.yview_moveto.assert_called_with(0.4)
        self.assertEqual(table.get_rows(), rows())

    def test_repeated_copies_cancel_previous_highlight_timer(self):
        table = fake_table()
        event = types.SimpleNamespace(x=140, y=10, widget=table.body)
        table.copy_event(event)
        table.copy_event(event)
        table.after_cancel.assert_called_once_with('copy-timer')


class PdfActionTests(unittest.TestCase):
    def owner(self):
        return types.SimpleNamespace(processing=False, _loading=False, printing=False,
                make_report=mock.Mock(return_value={'rows': [], 'files': []}), save_report_default=mock.Mock())

    def test_save_report_refreshes_actual_data_before_saving(self):
        owner = self.owner()
        calls = mock.Mock()
        calls.attach_mock(owner.make_report, 'refresh')
        calls.attach_mock(owner.save_report_default, 'save')
        pdf_panel.PdfPanel.save_current_report(owner)
        self.assertEqual(calls.mock_calls, [mock.call.refresh(show=False), mock.call.save()])

    def test_save_report_does_not_run_during_processing_loading_or_printing(self):
        for busy in ('processing', '_loading', 'printing'):
            owner = self.owner()
            setattr(owner, busy, True)
            with mock.patch.object(pdf_panel.messagebox, 'showwarning') as warning:
                pdf_panel.PdfPanel.save_current_report(owner)
            warning.assert_called_once()
            owner.make_report.assert_not_called()
            owner.save_report_default.assert_not_called()

    def test_save_report_without_project_warns_and_does_not_save(self):
        owner = self.owner()
        owner.make_report.return_value = None
        with mock.patch.object(pdf_panel.messagebox, 'showwarning') as warning:
            pdf_panel.PdfPanel.save_current_report(owner)
        warning.assert_called_once()
        owner.save_report_default.assert_not_called()

    def test_options_wheel_is_local_and_preserves_focused_combobox(self):
        widget = mock.Mock()
        widget.winfo_class.return_value = 'TCombobox'
        owner = types.SimpleNamespace(listbox=mock.Mock(), focus_get=mock.Mock(return_value=widget),
                                      _pdf_options_canvas=mock.Mock())
        event = types.SimpleNamespace(widget=widget, delta=120, num=None)
        self.assertIsNone(pdf_panel.PdfPanel._scroll_pdf_options(owner, event))
        owner._pdf_options_canvas.yview_scroll.assert_not_called()
        owner.focus_get.return_value = None
        self.assertEqual(pdf_panel.PdfPanel._scroll_pdf_options(owner, event), 'break')
        owner._pdf_options_canvas.yview_scroll.assert_called_once_with(-1, 'units')

    def test_options_wheel_does_not_replace_listbox_scrolling(self):
        listbox = mock.Mock()
        owner = types.SimpleNamespace(listbox=listbox, _pdf_options_canvas=mock.Mock())
        event = types.SimpleNamespace(widget=listbox, delta=120)
        self.assertIsNone(pdf_panel.PdfPanel._scroll_pdf_options(owner, event))
        owner._pdf_options_canvas.yview_scroll.assert_not_called()

    def test_main_report_copy_uses_canvas_table_api_not_obsolete_treeview_api(self):
        path = ROOT / 'ui.py'
        source = ast.parse(path.read_text(encoding='utf-8'))
        method = next(node for node in ast.walk(source) if isinstance(node, ast.FunctionDef) and node.name == 'copy_report_cell')
        namespace = {}
        exec(compile(ast.Module(body=[method], type_ignores=[]), str(path), 'exec'), namespace)
        owner = types.SimpleNamespace(report_tree=mock.Mock())
        event = types.SimpleNamespace(x=10, y=10)
        namespace['copy_report_cell'](owner, event)
        owner.report_tree.copy_event.assert_called_once_with(event)
        owner.report_tree.identify_row.assert_not_called()


if __name__ == '__main__':
    unittest.main()
