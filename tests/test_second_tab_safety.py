"""Headless second-tab root/token/group/stale-report regressions; no Tk window."""
import copy
import hashlib
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import ui
import verify_grouped
from pdf_report import REPORT_HEADERS


def variable(value):
    obj = types.SimpleNamespace(value=value)
    obj.get = lambda: obj.value
    obj.set = lambda value: setattr(obj, 'value', value)
    return obj


class SecondTabControllerTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory(prefix='second-tab-safety-')
        self.addCleanup(work.cleanup)
        self.root = Path(work.name)
        self.fixed = self.root / 'fixed.xlsx'
        self.fixed.write_bytes(b'Synthetic bytes; backend is injected')
        self.owner = types.SimpleNamespace(
            ctx={'root': str(self.root), 'fixed_excel': str(self.fixed), 'data_revision': 7,
                 'fixed_excel_fingerprint': self.fingerprint(), 'unsaved_changes': False},
            _project_workflow=True, _catalog_closed=False, _active_check_request=None, _check_request_id=0,
            check_folder=variable(str(self.root)), skip_al_var=variable(False), btn_run_check=mock.Mock(),
            check_info_var=variable('OLD STATUS'), check_summary_var=variable('OLD SUMMARY'),
            check_tree=mock.Mock(), last_check_result=None, _fill_report_tree=mock.Mock(),
            report_status_var=variable('OLD REPORT'), clipboard_clear=mock.Mock(), clipboard_append=mock.Mock())
        self.owner.check_tree.get_children.return_value = ()
        self.owner._project_context = lambda: copy.deepcopy(self.owner.ctx)
        self.owner.pdf_panel = types.SimpleNamespace(project_context=copy.deepcopy(self.owner.ctx))
        for name in ('_reset_check_result', '_check_done', '_check_failed', '_invalidate_stale_check_result', '_accept_pdf_report'):
            setattr(self.owner, name, types.MethodType(getattr(ui.RadanApp, name), self.owner))

    def fingerprint(self):
        return hashlib.sha256(self.fixed.read_bytes()).hexdigest()

    def result(self, request=None):
        value = {'folder': str(self.root), 'excel_file': self.fixed.name, 'launch': '42',
            'fixed_excel_fingerprint': self.fingerprint(), 'errors': [], 'issues': [],
            'rows': [{'group': 'P8 custom RNS group.rns', 'display': '10.1 (01-001-24)',
                      'excel': 1, 'rns': 1, 'drg': 1, 'diff': 0, 'status': 'OK', 'sources': 'A.rns; A.drg', 'level': 'ok'}],
            'summary': {'excel': 1, 'rns': 1, 'drg': 1, 'ok': 1, 'warn': 0, 'error': 0, 'rns_files': 1, 'drg_files': 1}}
        if request:
            value['_request'] = request
        return value

    def request(self, number=1):
        return ui._check_context_key(self.owner.ctx) + (number,)

    def report(self):
        return {'root': self.owner.ctx['root'], 'fixed_excel': self.owner.ctx['fixed_excel'],
                'data_revision': self.owner.ctx.get('data_revision'),
                'fixed_excel_fingerprint': self.fingerprint(),
                'headers': list(REPORT_HEADERS), 'rows': [], 'files': [], 'errors': []}

    def accept_result(self):
        request = self.request()
        self.owner._active_check_request = request
        value = self.result(request)
        self.owner._check_done(value)
        return value

    def test_different_check_folder_cannot_mix_current_excel_with_other_project(self):
        other = self.root / 'B'; other.mkdir()
        self.owner.check_folder.set(str(other))
        with mock.patch.object(verify_grouped, 'compare_project') as compare, \
                mock.patch.object(ui.messagebox, 'showwarning') as warning:
            ui.RadanApp.run_check(self.owner)
        compare.assert_not_called(); warning.assert_called_once()
        self.assertIsNone(self.owner._active_check_request)

    def test_unsaved_working_context_cannot_start_comparison(self):
        self.owner.ctx['unsaved_changes'] = True
        with mock.patch.object(ui.threading, 'Thread') as thread, \
                mock.patch.object(ui.messagebox, 'showwarning') as warning:
            ui.RadanApp.run_check(self.owner)
        thread.assert_not_called(); warning.assert_called_once()

    def test_worker_failure_is_bound_to_the_same_request_and_reenables_only_that_job(self):
        class DirectThread:
            def __init__(self, target, **kwargs):
                self.target = target
            def start(self):
                self.target()
        with mock.patch.object(ui.threading, 'Thread', DirectThread), \
                mock.patch.object(verify_grouped, 'compare_project', side_effect=ValueError('synthetic read failure')), \
                mock.patch.object(ui, 'ui_call', side_effect=lambda obj, callback, *args: callback(*args)), \
                mock.patch.object(ui.messagebox, 'showerror') as error:
            ui.RadanApp.run_check(self.owner)
        self.assertEqual(self.owner._check_request_id, 1)
        self.assertIsNone(self.owner._active_check_request)
        self.assertEqual(self.owner.btn_run_check.config.call_args.kwargs['state'], 'normal')
        error.assert_called_once()

    def test_stale_error_cannot_reenable_or_replace_new_running_check(self):
        old = self.request(1)
        new = self.request(2)
        self.owner._active_check_request = new
        self.owner.check_info_var.set('NEW CHECK RUNNING')
        with mock.patch.object(ui.messagebox, 'showerror') as error:
            self.owner._check_failed('old failure', old)
        self.owner.btn_run_check.config.assert_not_called()
        self.assertEqual(self.owner.check_info_var.get(), 'NEW CHECK RUNNING')
        self.assertEqual(self.owner._active_check_request, new)
        error.assert_not_called()

    def test_stale_success_cannot_replace_new_running_check(self):
        old, new = self.request(1), self.request(2)
        self.owner._active_check_request = new
        self.owner._check_done(self.result(old))
        self.owner.check_tree.insert.assert_not_called()
        self.owner.btn_run_check.config.assert_not_called()
        self.assertIsNone(self.owner.last_check_result)
        self.assertEqual(self.owner._active_check_request, new)

    def test_working_file_change_after_backend_read_rejects_old_green_result(self):
        request = self.request()
        self.owner._active_check_request = request
        result = self.result(request)
        self.fixed.write_bytes(b'Changed after comparison')
        self.owner._check_done(result)
        self.assertIsNone(self.owner.last_check_result)
        self.owner.check_tree.insert.assert_not_called()
        self.assertIn('изменился', self.owner.check_info_var.get())

    def test_pending_unsaved_change_without_revision_increment_still_rejects_old_result(self):
        request = self.request()
        self.owner._active_check_request = request
        result = self.result(request)
        self.owner.ctx['unsaved_changes'] = True
        self.owner._check_done(result)
        self.assertIsNone(self.owner.last_check_result)
        self.owner.check_tree.insert.assert_not_called()

    def test_success_renders_group_explicitly_and_keeps_all_eight_values(self):
        result = self.accept_result()
        values = self.owner.check_tree.insert.call_args.kwargs['values']
        self.assertEqual(len(values), 8)
        self.assertEqual(values[0], 'P8 custom RNS group.rns')
        self.assertEqual(values[1], '10.1 (01-001-24)')
        self.assertEqual(values[-1], 'A.rns; A.drg')
        self.assertEqual(result['_check_context'], ui._check_context_key(self.owner.ctx))

    def test_unchanged_poll_does_not_clear_current_verification(self):
        accepted = self.accept_result()
        self.owner.check_tree.delete.reset_mock()
        self.owner._accept_pdf_report(self.report())
        self.assertIs(self.owner.last_check_result, accepted)
        self.owner.check_tree.delete.assert_not_called()

    def test_report_callback_never_reopens_working_excel_on_tk_thread(self):
        accepted = self.accept_result()
        report = self.report()
        with mock.patch('pdf_editor.pdf_file_signature', side_effect=AssertionError('disk hash in Tk')), \
                mock.patch.object(ui.os, 'stat', side_effect=AssertionError('disk stat in Tk')):
            self.owner._accept_pdf_report(report)
        self.assertIs(self.owner.last_check_result, accepted)

    def test_missing_worker_fingerprint_cannot_keep_an_old_green_check(self):
        self.accept_result()
        report = self.report()
        report.pop('fixed_excel_fingerprint')
        self.owner._accept_pdf_report(report)
        self.assertIsNone(self.owner.last_check_result)
        self.assertIn('повторите', self.owner.check_info_var.get())

    def test_old_report_revision_cannot_invalidate_current_check(self):
        accepted = self.accept_result()
        report = self.report()
        report['data_revision'] -= 1
        report['fixed_excel_fingerprint'] = 'stale worker observation'
        self.owner._accept_pdf_report(report)
        self.assertIs(self.owner.last_check_result, accepted)

    def test_new_root_revision_or_exact_file_bytes_invalidates_previous_verification(self):
        for change in ('root', 'revision', 'fingerprint'):
            with self.subTest(change=change):
                self.owner.ctx = {'root': str(self.root), 'fixed_excel': str(self.fixed), 'data_revision': 7,
                                  'unsaved_changes': False}
                self.fixed.write_bytes(b'initial stable bytes')
                self.owner.pdf_panel.project_context = copy.deepcopy(self.owner.ctx)
                self.accept_result()
                self.owner.check_tree.get_children.return_value = ('old',)
                if change == 'root':
                    other = self.root / 'OTHER'
                    other.mkdir(exist_ok=True)
                    self.owner.ctx['root'] = str(other)
                elif change == 'revision':
                    self.owner.ctx['data_revision'] += 1
                else:
                    self.fixed.write_bytes(b'new external working bytes')
                self.owner.pdf_panel.project_context = copy.deepcopy(self.owner.ctx)
                self.owner._accept_pdf_report(self.report())
                self.assertIsNone(self.owner.last_check_result)
                self.assertIn('повторите', self.owner.check_info_var.get())
                self.owner.check_tree.delete.assert_called_with('old')
                self.owner.check_tree.get_children.return_value = ()

    def test_old_project_pdf_callback_does_not_clear_new_valid_verification(self):
        accepted = self.accept_result()
        old_report = self.report()
        old_report['root'] = str(self.root / 'OLD PROJECT')
        self.owner._accept_pdf_report(old_report)
        self.assertIs(self.owner.last_check_result, accepted)

    def test_group_and_full_row_copy_include_complete_not_clipped_data(self):
        values = ('P8 LONG FULL GROUP.rns', '10.1 (01-001-24)', 1, 1, 1, 0, 'OK', 'A.rns; A.drg')
        self.owner.check_tree.identify_row.return_value = 'row'
        self.owner.check_tree.identify_column.return_value = '#1'
        self.owner.check_tree.item.return_value = values
        ui.RadanApp.copy_check_cell(self.owner, types.SimpleNamespace(x=10, y=20))
        self.owner.clipboard_append.assert_called_with(values[0])
        self.owner.check_tree.selection.return_value = ('row',)
        ui.RadanApp.copy_check_rows(self.owner)
        self.owner.clipboard_append.assert_called_with('\t'.join(str(value) for value in values))


class FakeWidget:
    def __init__(self, *args, **kwargs):
        self.options, self.headings, self.columns, self.bindings = dict(kwargs), {}, {}, {}
        self.xview, self.yview, self.set = mock.Mock(), mock.Mock(), mock.Mock()
        self.itemconfigure = mock.Mock()
    def pack(self, **kwargs):
        pass
    def grid(self, **kwargs):
        pass
    def configure(self, **kwargs):
        self.options.update(kwargs)
    config = configure
    def bind(self, event, callback, **kwargs):
        self.bindings[event] = callback
    def create_window(self, *args, **kwargs):
        return 42
    def bbox(self, *args):
        return 0, 0, 1000, 1000
    def heading(self, name, **kwargs):
        self.headings[name] = kwargs
    def column(self, name, **kwargs):
        self.columns[name] = kwargs
    def tag_configure(self, *args, **kwargs):
        pass
    def rowconfigure(self, *args, **kwargs):
        pass
    def columnconfigure(self, *args, **kwargs):
        pass


class SecondTabLayoutTests(unittest.TestCase):
    def test_group_column_horizontal_scroll_and_canvas_width_are_bound_without_real_Tk(self):
        owner = types.SimpleNamespace(check_folder=variable('QA'), skip_al_var=variable(False),
            check_info_var=variable(''), check_summary_var=variable(''), nc_info_var=variable(''))
        for name in ('browse_check_folder', 'set_check_folder_current', 'run_check', 'build_pdf_report',
                     'save_pdf_report', 'organize_nc', 'copy_check_cell', 'copy_check_rows'):
            setattr(owner, name, mock.Mock())
        canvases = []
        def canvas(*args, **kwargs):
            widget = FakeWidget(*args, **kwargs)
            canvases.append(widget)
            return widget
        with mock.patch.object(ui.tk, 'Canvas', side_effect=canvas), \
                mock.patch.object(ui.tk, 'Frame', FakeWidget), mock.patch.object(ui.tk, 'LabelFrame', FakeWidget), \
                mock.patch.object(ui.tk, 'Entry', FakeWidget), mock.patch.object(ui.tk, 'Button', FakeWidget), \
                mock.patch.object(ui.tk, 'Label', FakeWidget), mock.patch.object(ui.tk, 'Checkbutton', FakeWidget), \
                mock.patch.object(ui.tk, 'StringVar', side_effect=lambda **kwargs: variable(kwargs.get('value', ''))), \
                mock.patch.object(ui.ttk, 'Scrollbar', FakeWidget), mock.patch.object(ui.ttk, 'Treeview', FakeWidget), \
                mock.patch.object(ui.ui_style, 'heading'), mock.patch.object(ui.ui_style, 'button', side_effect=FakeWidget), \
                mock.patch.object(ui, 'ReportTable', FakeWidget):
            ui.RadanApp.create_check_tab(owner, FakeWidget())
        self.assertEqual(owner.check_tree.options['columns'][0], 'group')
        self.assertEqual(owner.check_tree.headings['group']['text'], 'RNS-группа / лист')
        self.assertEqual(owner.check_hscroll.options['orient'], 'horizontal')
        self.assertIs(owner.check_tree.options['xscrollcommand'], owner.check_hscroll.set)
        self.assertIs(owner.check_tree.bindings['<Double-1>'], owner.copy_check_cell)
        self.assertTrue(all(not value['stretch'] for value in owner.check_tree.columns.values()))
        canvases[0].bindings['<Configure>'](types.SimpleNamespace(width=700))
        canvases[0].itemconfigure.assert_called_once_with(42, width=700)


if __name__ == '__main__':
    unittest.main()
