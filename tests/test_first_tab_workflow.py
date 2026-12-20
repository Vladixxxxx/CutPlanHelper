"""Focused workflow tests with fake Tk/storage/writers; no production user data."""
import copy
import importlib.util
import ntpath
from pathlib import Path
import sys
import threading
import types
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]


class Var:
    forbid = False
    def __init__(self, value=None, **kwargs): self.value = value
    def get(self):
        if self.forbid: raise AssertionError('Tk get in worker')
        return self.value
    def set(self, value):
        if self.forbid: raise AssertionError('Tk set in worker')
        self.value = value
    def trace_add(self, *args): return 'trace'


class Widget:
    created = []
    grab = None
    def __init__(self, master=None, **kwargs):
        self.master, self.kwargs, self.alive = master, kwargs, True
        self.created.append(self)
    def config(self, **kwargs): self.kwargs.update(kwargs)
    configure = config
    def pack(self, **kwargs): self.pack_options = kwargs
    def pack_forget(self): self.pack_options = None
    def grid(self, **kwargs): self.grid_options = kwargs
    def bind(self, *args): pass
    def rowconfigure(self, *args, **kwargs): pass
    def columnconfigure(self, *args, **kwargs): pass
    def title(self, *args): pass
    def geometry(self, *args): pass
    def transient(self, *args): pass
    def protocol(self, *args): pass
    def grab_set(self): Widget.grab = self
    def grab_current(self): return Widget.grab
    def winfo_exists(self): return self.alive
    def destroy(self):
        self.alive = False
        if Widget.grab is self: Widget.grab = None
    def lift(self): pass
    def set(self, *args): pass


class Tree(Widget):
    def __init__(self, master=None, **kwargs):
        super().__init__(master, **kwargs)
        self.rows = {}
        self.selected = ()
        self.hit_row = ''
        self.hit_column = ''
    def insert(self, parent, where, iid=None, values=(), tags=()):
        iid = iid or 'generated-%d' % len(self.rows)
        self.rows[iid] = {'values': values, 'tags': tags}
        return iid
    def get_children(self): return tuple(self.rows)
    def delete(self, iid):
        self.rows.pop(iid, None)
        self.selected = tuple(row for row in self.selected if row != iid)
    def selection(self): return self.selected
    def selection_set(self, rows): self.selected = (rows,) if isinstance(rows, str) else tuple(rows)
    def identify_row(self, value): return self.hit_row
    def identify_column(self, value): return self.hit_column
    def heading(self, *args, **kwargs): pass
    def column(self, *args, **kwargs): pass
    def tag_configure(self, *args, **kwargs): pass
    def focus(self, *args): pass
    def see(self, *args): pass
    def yview(self, *args): pass
    def xview(self, *args): pass


class Combo(Widget):
    def __setitem__(self, key, value): self.kwargs[key] = value
    def current(self, index): pass


class Thread:
    created = []
    def __init__(self, target, args=(), daemon=False):
        self.target, self.args, self.daemon = target, args, daemon
        self.created.append(self)
    def start(self): pass


def module(name, **values):
    result = types.ModuleType(name)
    result.__dict__.update(values)
    return result


def load_workflow():
    quantity_spec = importlib.util.spec_from_file_location('_workflow_quantity', str(ROOT / 'quantity_validation.py'))
    quantity = importlib.util.module_from_spec(quantity_spec)
    quantity_spec.loader.exec_module(quantity)
    messagebox = mock.Mock()
    filedialog = mock.Mock()
    ttk = module('tkinter.ttk', Frame=Widget, Treeview=Tree, Combobox=Combo, Scrollbar=Widget)
    tk = module('tkinter', Toplevel=Widget, Frame=Widget, LabelFrame=Widget, Label=Widget,
                Button=Widget, Checkbutton=Widget, Radiobutton=Widget, Entry=Widget,
                StringVar=Var, BooleanVar=Var, TclError=RuntimeError,
                ttk=ttk, filedialog=filedialog, messagebox=messagebox)
    style = module('ui_style', FONT_TITLE='title', FONT_BOLD='bold', FONT_H1='h1',
                   C_BG='bg', C_PRIMARY='blue', C_NEUTRAL='gray', C_WARNING='yellow',
                   C_SUCCESS='green', C_OK_BG='palegreen', heading=lambda *args: None)
    stores = {'entries': {}, 'aliases': {}, 'links': {}}
    links = module('sym_links', SOURCE_MANUAL='manual', load_links=mock.Mock(return_value={}),
                   make_key=lambda name: str(name).strip().upper(), remember=mock.Mock())
    def remember_link(excel, name, server_path='', source='manual'):
        return {'server_name': name, 'server_path': server_path, 'source': source}
    links.remember.side_effect = remember_link
    names = module('sym_names', TRUST_MANUAL='manual', canon_code=lambda name: str(name).strip().upper(),
                   load_entries=lambda: copy.deepcopy(stores['entries']),
                   load_aliases=lambda: dict(stores['aliases']))
    names.remember_alias = mock.Mock(side_effect=lambda wrong, right: stores['aliases'].update({wrong.upper(): right.upper()}))
    names.remember_name = mock.Mock(side_effect=lambda code, name, **kwargs: stores['entries'].update({code.upper(): {'correct_name': name}}))
    index = module('file_index', index_key=lambda name: name.casefold(),
                   save_index=mock.Mock(return_value=True))
    def merge(old, new):
        result = copy.deepcopy(old)
        for key, rows in new.items():
            for path in rows:
                if path not in result.setdefault(key, []): result[key].append(path)
        return result
    index.merge_index = merge
    index.catalog_rows = lambda value: [{'path': path, 'stem': ntpath.splitext(ntpath.basename(path))[0]}
                                        for rows in value.values() for path in rows]
    labels = {'available': 'Файл найден и доступен', 'unavailable': 'Есть запись, но файл недоступен',
              'ambiguous': 'Несколько вариантов', 'missing': 'Не найден'}
    resolution = module('sym_resolution', STATUS_LABELS=labels, resolve_symbol=mock.Mock())
    def resolve(excel, catalog, **kwargs):
        path = kwargs.get('preferred_path') or ('C:\\synthetic\\' + excel + '.sym')
        return {'status': 'available', 'label': labels['available'], 'name': excel,
                'path': path, 'source': 'manual' if kwargs.get('preferred_path') else 'index',
                'candidates': [], 'message': 'checked'}
    resolution.resolve_symbol.side_effect = resolve
    parser = module('excel_parser', parse_excel=mock.Mock())
    writer = module('excel_fix', write_fixed_excel=mock.Mock(return_value={
        'target': 'synthetic/corrected.xlsx', 'changed': [], 'skipped': [], 'quantity_changed': []}))
    name_module = module('naming', append_note=lambda old, extra: '; '.join(value for value in (old, extra) if value))
    safe = module('ui_safe', ui_call=lambda app, function, *args: app.queued.append((function, args)))
    imports = {'tkinter': tk, 'tkinter.ttk': ttk, 'excel_parser': parser, 'excel_fix': writer,
               'file_index': index, 'naming': name_module, 'quantity_validation': quantity,
               'sym_links': links, 'sym_names': names, 'sym_resolution': resolution,
               'ui_style': style, 'ui_safe': safe}
    spec = importlib.util.spec_from_file_location('_workflow_under_test', str(ROOT / 'first_tab_workflow.py'))
    workflow = importlib.util.module_from_spec(spec)
    with mock.patch.dict(sys.modules, imports): spec.loader.exec_module(workflow)
    workflow.threading = types.SimpleNamespace(Event=threading.Event, Thread=Thread)
    return workflow, types.SimpleNamespace(quantity=quantity, messages=messagebox,
                                          files=filedialog, links=links, names=names,
                                          index=index, resolution=resolution, parser=parser,
                                          writer=writer, stores=stores)


def source(row, raw, col=3):
    quantity_spec = importlib.util.spec_from_file_location('_workflow_source_quantity', str(ROOT / 'quantity_validation.py'))
    quantity = importlib.util.module_from_spec(quantity_spec)
    quantity_spec.loader.exec_module(quantity)
    checked = quantity.validate_quantity(raw)
    return {'row': row, 'qty_col': col, 'qty_raw': raw, 'qty_value': checked['value'],
            'qty_valid': checked['valid'], 'qty_error': checked['error'], 'qty_edited': False}


def item(name, source_row=None, quantity='1', state=None, path=''):
    result = {'part_name': name, 'excel_name': name, 'qty': quantity, 'note': '', 'status': 'pending'}
    if source_row is not None: result['qty_sources'] = [source_row]
    if state:
        result['resolution_state'] = state
        result['server_path'] = path
        result['server_name'] = name if state == 'available' else ''
        result['resolution_result'] = {'status': state, 'name': name, 'path': path, 'candidates': []}
    return result


def make_app(workflow):
    class App(workflow.FirstTabWorkflow, Widget):
        def __init__(self):
            Widget.__init__(self)
            self.cfg = {}
            self.grouped_parts = {}
            self.global_file_index = {}
            self.local_sym_index = {}
            self._catalog_closed = False
            self.queued = []
            self.excel_meta = {}
            self.last_excel_path = ''
            self.fixed_excel_path = ''
            self.local_conflicts = []
            for name in ('total_parts_var', 'group_count_var', 'current_group', 'group_full_var',
                         'link_status_var', 'project_name', 'base_copy_dir', 'check_folder',
                         'target_rns_dir', 'target_rns_name', 'rns_preview_var', 'sheet_size_info_var',
                         'template_info_var', 'local_sym_dir', 'local_sym_info'):
                setattr(self, name, Var(''))
            self.base_copy_dir.set('synthetic-base')
            self._init_first_tab_state()
            self.tree = Tree()
            for name in ('btn_search', 'btn_generate', 'btn_fix_excel', 'btn_link_sym'): setattr(self, name, Widget())
            self.notebook = types.SimpleNamespace(select=lambda *args: None)
            self.tab_settings = object()
            self._update_rns_preview = mock.Mock()
            self.browse_local_sym_dir = mock.Mock()
            self.clear_local_sym_dir = mock.Mock()
            self.browse_target_dir = mock.Mock()
            self.pick_existing_rns = mock.Mock()
            self.on_group_select = mock.Mock()
            self.generate_rns = mock.Mock()
            self.wait_window = mock.Mock()
        def update_group_dropdown(self):
            self.current_group.set(next(iter(self.grouped_parts), ''))
            self.refresh_tree()
        def drain(self):
            queued, self.queued = self.queued, []
            for function, args in queued: function(*args)
    return App()


class WorkflowTests(unittest.TestCase):
    def setUp(self):
        Widget.created, Widget.grab, Thread.created = [], None, []
        Var.forbid = False
        self.work, self.api = load_workflow()
        self.app = make_app(self.work)
    def add(self, *items):
        self.app.grouped_parts = {'group': list(items)}
        self.app.current_group.set('group')
        self.app._ensure_first_tab_ids()
    def test_state_defaults_and_public_controls(self):
        self.assertEqual(self.app.rns_mode_var.get(), 'production')
        self.assertFalse(self.app.only_problems_var.get())
        self.assertFalse(self.app.extra_sym_options_var.get())
        self.assertIn('не загружен', self.app.first_tab_file_var.get())
    def test_all_four_results_and_no_active_ambiguous_path(self):
        row = item('10')
        for state in self.work._FINAL_STATES:
            result = {'status': state, 'name': 'chosen', 'path': 'C:\\synthetic\\chosen.sym',
                      'source': 'manual', 'label': self.api.resolution.STATUS_LABELS[state]}
            row['confirmed_path'] = 'remembered'
            self.app._apply_first_tab_result(row, result)
            self.assertEqual(row['resolution_state'], state)
            self.assertEqual(row['status'], result['label'])
            self.assertEqual(row['server_path'], result['path'] if state == 'available' else '')
            self.assertEqual(row['confirmed_path'], 'remembered')
    def test_summary_counts_states_without_overwriting_paths(self):
        rows = [item(str(number), state=state, path='path-%d' % number)
                for number, state in enumerate(self.work._FINAL_STATES)]
        rows.append(item('bad', source(7, 'abc')))
        self.add(*rows)
        before = [row.get('server_path') for row in rows]
        self.app._update_link_status()
        self.assertEqual(before, [row.get('server_path') for row in rows])
        text = self.app.first_tab_summary_var.get()
        for part in ('Доступны: 1', 'Недоступны: 1', 'Варианты: 1', 'Не найдены: 1', 'Ошибки количества: 1'): self.assertIn(part, text)
    def test_begin_captures_indices_links_and_preserved_names(self):
        row = item('10', state='available', path='old')
        row['confirmed_path'], row['confirmed_name'] = 'chosen', 'exact'
        self.add(row)
        self.app.global_file_index = {'10': ['before']}
        self.app._begin_first_tab_check()
        thread = Thread.created[-1]
        dataset, check, event, rows, index, local, links, done, silent = thread.args
        self.app.global_file_index['10'].append('after')
        self.assertEqual(index, {'10': ['before']})
        self.assertEqual(rows[0]['preferred_path'], 'chosen')
        self.assertEqual(rows[0]['preferred_name'], 'exact')
        self.assertEqual(row['server_path'], '')
    def test_worker_never_gets_tk_or_mutates_model_and_cache_is_batch_local(self):
        row = item('10'); self.add(row)
        self.app._begin_first_tab_check()
        thread = Thread.created[-1]
        before = copy.deepcopy(row)
        Var.forbid = True
        thread.target(*thread.args)
        Var.forbid = False
        self.assertEqual(row, before)
        self.assertEqual(len(self.app.queued), 1)
        first_cache = self.api.resolution.resolve_symbol.call_args.kwargs['cache']
        self.app.drain()
        self.assertEqual(row['resolution_state'], 'available')
        self.app._begin_first_tab_check(); thread = Thread.created[-1]; thread.target(*thread.args)
        self.assertIsNot(first_cache, self.api.resolution.resolve_symbol.call_args.kwargs['cache'])
    def test_stale_dataset_or_check_does_not_apply_or_call_callback(self):
        row = item('10'); self.add(row)
        done = mock.Mock()
        self.app._begin_first_tab_check(on_done=done)
        thread = Thread.created[-1]; thread.target(*thread.args)
        self.app._cancel_first_tab_check()
        self.app.drain()
        self.assertNotEqual(row.get('resolution_state'), 'available'); done.assert_not_called()
        self.app._begin_first_tab_check(on_done=done); thread = Thread.created[-1]; thread.target(*thread.args)
        self.app._first_tab_dataset_generation += 1
        self.app.drain(); done.assert_not_called()
    def test_cancel_stops_worker_and_reenables_generate(self):
        self.add(item('10')); self.app._begin_first_tab_check(); thread = Thread.created[-1]
        self.app._cancel_first_tab_check(); thread.target(*thread.args)
        self.api.resolution.resolve_symbol.assert_not_called()
        self.assertEqual(self.app.btn_generate.kwargs['state'], 'normal')
        self.assertFalse(self.app.queued)
    def test_filter_and_double_click_use_stable_row_id_not_tree_index(self):
        good = item('good', state='available', path='good.sym')
        bad = item('bad', source(19, 0), state='missing')
        self.add(good, bad); good_id, bad_id = good['row_id'], bad['row_id']
        self.app.only_problems_var.set(True); self.app.refresh_tree()
        self.assertEqual(self.app.tree.get_children(), (bad_id,))
        self.app.tree.hit_row, self.app.tree.hit_column = bad_id, '#4'
        self.app.edit_first_tab_quantity = mock.Mock()
        self.app.manual_select_item(types.SimpleNamespace(x=0, y=0))
        self.app.edit_first_tab_quantity.assert_called_once_with(bad)
        self.app.only_problems_var.set(False); self.app.refresh_tree()
        self.assertEqual(good['row_id'], good_id)
    def test_quantity_edit_updates_shared_row_not_original_raw(self):
        shared = source(17, 'bad')
        first, second = item('10', shared), item('20', shared)
        self.add(first, second); self.app.excel_meta = {'rows': [shared]}
        self.app._begin_first_tab_check = mock.Mock()
        self.assertEqual(self.app._apply_first_tab_quantity(shared, '12'), '12')
        self.assertEqual((first['qty'], second['qty']), ('12', '12'))
        self.assertEqual(shared['qty_raw'], 'bad')
        self.assertEqual(self.api.quantity.quantity_corrections(self.app.excel_meta), [{'row': 17, 'col': 3, 'value': '12'}])
    def test_invalid_quantity_edit_preserves_model(self):
        shared = source(17, 2); row = item('10', shared); self.add(row)
        before = copy.deepcopy(shared)
        self.assertFalse(self.app._apply_first_tab_quantity(shared, '-3'))
        self.assertEqual(shared, before)
    def test_load_directly_preserves_parser_shared_references_and_auto_checks(self):
        shared = source(2, 3); parsed = {'g': [item('10', shared)]}; meta = {'rows': [shared]}
        self.api.files.askopenfilename.return_value = 'synthetic.xlsx'
        self.api.parser.parse_excel.return_value = (parsed, 1, '55', meta)
        self.app._begin_first_tab_check = mock.Mock()
        self.app.load_from_excel()
        self.assertIs(self.app.grouped_parts, parsed)
        self.assertIs(self.app.excel_meta, meta)
        self.assertIs(parsed['g'][0]['qty_sources'][0], meta['rows'][0])
        self.assertEqual(self.app.project_name.get(), 'zapusk 55')
        self.assertIn('synthetic.xlsx', self.app.first_tab_file_var.get())
        self.assertIn('55', self.app.first_tab_launch_var.get())
        self.app._begin_first_tab_check.assert_called_once_with(silent=True)
    def test_failed_or_canceled_load_does_not_replace_dataset(self):
        self.add(item('10')); original = self.app.grouped_parts
        self.api.files.askopenfilename.return_value = ''
        self.app.load_from_excel(); self.assertIs(self.app.grouped_parts, original)
        self.api.files.askopenfilename.return_value = 'synthetic.xlsx'
        self.api.parser.parse_excel.side_effect = ValueError('bad')
        self.app.load_from_excel(); self.assertIs(self.app.grouped_parts, original)
    def test_clear_confirm_and_reset_metadata(self):
        self.add(item('10')); self.app.last_excel_path = 'old'; self.app.excel_meta = {'rows': []}
        self.api.messages.askyesno.return_value = False
        self.app.clear_all_data(); self.assertTrue(self.app.grouped_parts)
        self.api.messages.askyesno.return_value = True
        self.app.clear_all_data(); self.assertFalse(self.app.grouped_parts)
        self.assertEqual(self.app.last_excel_path, ''); self.assertEqual(self.app.excel_meta, {})
        self.assertFalse(self.app._first_tab_table_map)
    def test_manual_exact_path_checked_before_persistence(self):
        row = item('original'); self.add(row)
        chosen = 'C:\\synthetic\\second\\same.sym'
        self.app._confirm_first_tab_symbol(row, chosen, 'same')
        self.api.links.remember.assert_not_called()
        thread = Thread.created[-1]; thread.target(*thread.args)
        self.api.links.remember.assert_not_called()
        self.app.drain()
        self.assertEqual(row['confirmed_path'], chosen)
        self.assertEqual(row['server_path'], chosen)
        self.assertEqual(self.api.links.remember.call_args.kwargs['server_path'], chosen)
        self.assertTrue(row['link_persisted'])
    def test_manual_save_failure_keeps_session_path_and_warns(self):
        row = item('10'); self.add(row)
        self.api.links.remember.return_value = None; self.api.links.remember.side_effect = None
        self.app._confirm_first_tab_symbol(row, 'C:\\synthetic\\10.sym', '10')
        thread = Thread.created[-1]; thread.target(*thread.args); self.app.drain()
        self.assertEqual(row['confirmed_path'], 'C:\\synthetic\\10.sym')
        self.assertFalse(row['link_persisted'])
        self.api.messages.showwarning.assert_called()
    def test_stale_manual_selection_does_not_cancel_new_dataset(self):
        stale = item('old'); self.add(stale)
        self.add(item('new')); generation = self.app._first_tab_check_generation
        self.app._confirm_first_tab_symbol(stale, 'old.sym', 'old')
        self.assertEqual(generation, self.app._first_tab_check_generation)
        self.assertFalse(Thread.created)
    def test_fixed_excel_waits_then_fresh_check_then_writes(self):
        shared = source(7, 2); row = item('10', shared, state='missing'); self.add(row)
        self.app.last_excel_path = 'synthetic.xlsx'; self.app.excel_meta = {'rows': [shared]}
        events = []; dialog = object()
        self.app.open_link_dialog = lambda: (events.append('review') or dialog)
        def wait(value):
            self.assertIs(value, dialog); events.append('wait')
            self.app._apply_first_tab_result(row, {'status': 'available', 'label': 'ok', 'name': '20', 'path': '20.sym'})
            self.api.quantity.apply_quantity_edit(self.app.grouped_parts, 7, 9)
        self.app.wait_window = wait
        def check(on_done=None, silent=True): events.append('check'); on_done()
        self.app._begin_first_tab_check = check
        self.api.writer.write_fixed_excel.side_effect = lambda *args, **kwargs: (events.append('write') or {'target': 'corrected.xlsx'})
        self.app.make_fixed_excel()
        self.assertEqual(events, ['review', 'wait', 'check', 'write'])
        kwargs = self.api.writer.write_fixed_excel.call_args.kwargs
        self.assertEqual(kwargs['quantity_changes'], [{'row': 7, 'col': 3, 'value': '9'}])
        resolver = self.api.writer.write_fixed_excel.call_args.args[2]
        self.assertEqual(resolver('10'), '20'); self.assertIsNone(resolver('missing'))
    def test_fixed_excel_blocks_quantity_errors_and_requires_explicit_partial(self):
        bad = item('bad', source(2, 'abc')); self.add(bad)
        self.app.last_excel_path = 'synthetic.xlsx'
        self.app._finish_first_tab_fixed_excel(0, 'synthetic.xlsx')
        self.api.writer.write_fixed_excel.assert_not_called()
        self.add(item('unresolved', source(3, 1), state='missing'))
        self.api.messages.askyesno.return_value = False
        self.app._finish_first_tab_fixed_excel(0, 'synthetic.xlsx')
        self.api.writer.write_fixed_excel.assert_not_called()
        self.api.messages.askyesno.return_value = True
        self.app._finish_first_tab_fixed_excel(0, 'synthetic.xlsx')
        self.api.writer.write_fixed_excel.assert_called_once()
    def test_fixed_excel_changed_dataset_does_not_resume(self):
        self.add(item('10', source(2, 1), state='missing')); self.app.last_excel_path = 'old.xlsx'
        self.app.open_link_dialog = lambda: object()
        self.app.wait_window = lambda dialog: setattr(self.app, '_first_tab_dataset_generation', 1)
        self.app._begin_first_tab_check = mock.Mock()
        self.app.make_fixed_excel(); self.app._begin_first_tab_check.assert_not_called()
    def test_catalog_choice_returns_selected_duplicate_full_path(self):
        row = item('10'); self.add(row)
        paths = ['C:\\synthetic\\a\\same.sym', 'C:\\synthetic\\b\\same.sym']
        selected = mock.Mock()
        dialog = self.work.SymbolChoiceDialog(self.app, row, [{'path': path, 'stem': 'same'} for path in paths], [], selected)
        dialog.tree.selection_set('choice-1'); dialog._accept()
        selected.assert_called_once_with(paths[1], 'same')
    def test_modal_child_restores_problem_review_grab(self):
        self.add(item('10', source(2, 0)))
        review = self.work.ProblemReviewDialog(self.app)
        self.assertIs(Widget.grab, review)
        dialog = self.work.QuantityEditDialog(self.app, self.app.grouped_parts['group'][0], [source(2, 0)])
        self.assertIs(Widget.grab, dialog)
        dialog.destroy(); self.assertIs(Widget.grab, review)
        review._close(); self.assertIsNone(Widget.grab)
    def test_manual_snapshot_failure_restores_actions_without_worker(self):
        row = item('10'); self.add(row)
        self.api.links.load_links.side_effect = OSError('storage unavailable')
        self.app._confirm_first_tab_symbol(row, 'C:\\synthetic\\10.sym', '10')
        self.assertFalse(Thread.created)
        self.assertFalse(self.app._first_tab_check_running)
        self.assertEqual(row['resolution_state'], 'unavailable')
        self.assertEqual(self.app.btn_generate.kwargs['state'], 'normal')
    def test_unavailable_manual_choice_never_persists(self):
        row = item('10'); self.add(row)
        self.api.resolution.resolve_symbol.return_value = {
            'status': 'unavailable', 'label': 'Недоступен', 'name': '10',
            'path': 'C:\\synthetic\\10.sym', 'message': 'missing', 'candidates': []}
        self.api.resolution.resolve_symbol.side_effect = None
        self.app._confirm_first_tab_symbol(row, 'C:\\synthetic\\10.sym', '10')
        thread = Thread.created[-1]; thread.target(*thread.args); self.app.drain()
        self.api.links.remember.assert_not_called()
        self.assertEqual(row['server_path'], '')
        self.assertNotIn('confirmed_path', row)
    def test_name_store_failure_is_verified_and_not_claimed_persistent(self):
        row = item('10'); self.add(row)
        self.api.names.remember_name.side_effect = None
        self.api.names.remember_name.return_value = {'correct_name': '10'}
        self.app._confirm_first_tab_symbol(row, 'C:\\synthetic\\10.sym', '10')
        thread = Thread.created[-1]; thread.target(*thread.args); self.app.drain()
        self.assertFalse(row['link_persisted'])
        self.assertEqual(row['confirmed_path'], 'C:\\synthetic\\10.sym')
        self.api.messages.showwarning.assert_called()
    def test_browser_is_only_an_explicit_fallback_after_catalog_display(self):
        row = item('10'); self.add(row)
        self.api.index.catalog_rows = lambda value: [{'path': 'C:\\synthetic\\10.sym', 'stem': '10'}]
        dialog = self.app.choose_first_tab_symbol(row)
        self.api.files.askopenfilename.assert_not_called()
        self.assertTrue(dialog.tree.rows)
        self.api.files.askopenfilename.return_value = ''
        dialog._browse()
        self.api.files.askopenfilename.assert_called_once()
    def test_review_close_requires_explicit_cancel_of_running_check(self):
        self.add(item('10', source(2, 1)))
        review = self.work.ProblemReviewDialog(self.app)
        self.app._first_tab_check_running = True
        self.api.messages.askyesno.return_value = False
        review._close()
        self.assertTrue(review.alive)
        self.assertTrue(self.app._first_tab_check_running)
        self.api.messages.askyesno.return_value = True
        review._close()
        self.assertFalse(review.alive)
        self.assertFalse(self.app._first_tab_check_running)
        self.assertTrue(self.app._first_tab_check_event.is_set())
    def test_layout_has_source_path_filter_collapsed_extra_and_one_rns_action(self):
        self.app.create_main_tab(Widget())
        self.assertIn('source_rows', self.app.tree.kwargs['columns'])
        self.assertIn('path', self.app.tree.kwargs['columns'])
        self.assertFalse(hasattr(self.app._first_tab_extra_frame, 'pack_options'))
        texts = [value.kwargs.get('text', '') for value in Widget.created]
        self.assertIn('Только проблемные', texts)
        self.assertEqual(texts.count('ПЕРЕЗАПИСАТЬ / СОХРАНИТЬ RNS'), 1)
        self.assertFalse(any('Обновить выбранный RNS' in str(text) for text in texts))
        self.assertIn('Производственный RNS', texts)
        self.assertIn('Черновик (не для производства)', texts)


if __name__ == '__main__': unittest.main()
