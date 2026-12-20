"""First-tab workflow; user files are only read by explicit parser/writer actions.

RadanApp owns RNS release/generation and general settings. This mixin owns the
first-tab model/view, metadata-only checks, in-memory quantity edits and dialogs.
Every background worker receives snapshots; Tk values/model changes stay on main.
"""
import copy
import logging
import ntpath
import os
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import excel_parser
import lr_duplicates
import excel_fix
import file_index
import naming
import quantity_validation
import sym_links
import sym_names
import sym_resolution
import ui_style
from ui_safe import ui_call


_FINAL_STATES = ('available', 'unavailable', 'ambiguous', 'missing')


def _text(value):
    return '' if value is None else str(value)


def _path_key(value):
    return ntpath.normcase(ntpath.normpath(value)) if value else ''


def _source_rows(item):
    rows, seen = [], set()
    for source in item.get('qty_sources') or []:
        if not isinstance(source, dict) or id(source) in seen:
            continue
        seen.add(id(source))
        rows.append(source)
    return rows


class FirstTabWorkflow:
    """Initialize with _init_first_tab_state before RadanApp.create_widgets."""

    def _init_first_tab_state(self):
        self.rns_mode_var = tk.StringVar(value='production')
        self.only_problems_var = tk.BooleanVar(value=False)
        self.extra_sym_options_var = tk.BooleanVar(value=False)
        self.first_tab_file_var = tk.StringVar(value='Excel: не загружен')
        self.first_tab_launch_var = tk.StringVar(value='Запуск: не определён')
        self.first_tab_summary_var = tk.StringVar(value='Загрузите перечень из Excel.')
        self._first_tab_table_map = {}
        self._first_tab_row_counter = 0
        self._first_tab_dataset_generation = 0
        self._first_tab_check_generation = 0
        self._first_tab_check_event = threading.Event()
        self._first_tab_check_running = False
        self._first_tab_review_dialog = None
        self._first_tab_input_launch = None

    def _first_tab_items(self):
        return [item for items in self.grouped_parts.values() for item in items]

    def _ensure_first_tab_ids(self):
        for item in self._first_tab_items():
            if not item.get('row_id'):
                self._first_tab_row_counter += 1
                item['row_id'] = 'ft-%d-%d' % (
                    self._first_tab_dataset_generation, self._first_tab_row_counter)
            item.setdefault('excel_name', item.get('part_name') or '')
        self._first_tab_table_map = {item['row_id']: item for item in self._first_tab_items()}

    def _first_tab_current(self, dataset, check):
        return (not getattr(self, '_catalog_closed', False)
                and dataset == self._first_tab_dataset_generation
                and check == self._first_tab_check_generation)

    def _first_tab_actions(self):
        state = 'normal' if self.grouped_parts and not self._first_tab_check_running else 'disabled'
        for name in ('btn_search', 'btn_generate', 'btn_fix_excel', 'btn_link_sym'):
            button = getattr(self, name, None)
            if button is not None:
                button.config(state=state)

    def _cancel_first_tab_check(self):
        event = getattr(self, '_first_tab_check_event', None)
        if event is not None:
            event.set()
        self._first_tab_check_generation += 1
        self._first_tab_check_running = False
        self._first_tab_actions()

    def _first_tab_qty_errors(self, items=None):
        rows = self._first_tab_items() if items is None else list(items)
        quantity_validation.refresh_item_quantities(rows)
        return [item for item in rows if not item.get('qty_valid', False)]

    def _first_tab_resolution_errors(self, items=None):
        rows = self._first_tab_items() if items is None else list(items)
        return [item for item in rows if item.get('resolution_state') != 'available']

    def _first_tab_item_problem(self, item):
        valid = item.get('qty_valid')
        if valid is None:
            valid = quantity_validation.validate_quantity(item.get('qty'))['valid']
        # Notes describe provenance/merges and are not blocking validation issues.
        return not valid or item.get('resolution_state') != 'available'

    def _apply_first_tab_result(self, item, result):
        result = dict(result)
        state = result.get('status')
        if state not in _FINAL_STATES:
            state = 'unavailable'
            result.update(status=state, label=sym_resolution.STATUS_LABELS[state],
                          path='', message='Достоверная проверка файла не выполнена.')
        if state == 'available' and not result.get('path'):
            state = 'unavailable'
            result.update(status=state, label=sym_resolution.STATUS_LABELS[state],
                          message='Доступный файл не имеет подтверждённого пути.')
        item['resolution_state'] = state
        item['resolution_result'] = result
        item['status'] = result.get('label') or sym_resolution.STATUS_LABELS[state]
        if state == 'available':
            name = result.get('name') or ntpath.splitext(ntpath.basename(result['path']))[0]
            item.update(part_name=name, server_name=name, server_path=result['path'],
                        found_path=result['path'], link_source=result.get('source') or '')
        else:
            item.update(part_name=item.get('excel_name') or item.get('part_name') or '',
                        server_name='', server_path='', found_path=None, link_source='')

    def _refresh_first_tab_views(self):
        self.update_total_count()
        self.refresh_tree()
        self._update_link_status()
        self._first_tab_actions()
        dialog = self._first_tab_review_dialog
        if dialog is not None:
            try:
                if dialog.winfo_exists():
                    dialog.refresh_items()
            except (tk.TclError, RuntimeError):
                pass

    def _begin_first_tab_check(self, on_done=None, silent=True):
        self._cancel_first_tab_check()
        self._ensure_first_tab_ids()
        dataset = self._first_tab_dataset_generation
        check = self._first_tab_check_generation
        event = threading.Event()
        self._first_tab_check_event = event
        self._first_tab_check_running = True
        self._first_tab_actions()
        self.first_tab_summary_var.set('Проверка доступности файлов по метаданным...')
        try:
            index = copy.deepcopy(self.global_file_index)
            local = copy.deepcopy(self.local_sym_index)
            links = copy.deepcopy(sym_links.load_links())
            rows = []
            for item in self._first_tab_items():
                rows.append({'row_id': item['row_id'], 'excel_name': item['excel_name'],
                             'preferred_path': item.get('confirmed_path') or '',
                             'preferred_name': item.get('confirmed_name') or item.get('server_name') or item.get('part_name') or ''})
                item['resolution_state'] = 'checking'
                item['status'] = 'Проверяется...'
                item.update(server_name='', server_path='', found_path=None, link_source='')
        except Exception as error:
            self._first_tab_check_done(dataset, check, [], str(error), on_done, silent)
            return check
        self.refresh_tree()
        threading.Thread(target=self._first_tab_check_worker,
                         args=(dataset, check, event, tuple(rows), index, local, links, on_done, silent),
                         daemon=True).start()
        return check

    def _first_tab_check_worker(self, dataset, check, event, rows, index, local, links, on_done, silent):
        results, error = [], None
        cache = {}
        try:
            for row in rows:
                if event.is_set():
                    return
                result = sym_resolution.resolve_symbol(
                    row['excel_name'], index, local_index=local, links=links,
                    preferred_path=row['preferred_path'], preferred_name=row['preferred_name'], cache=cache)
                results.append((row['row_id'], result))
            if event.is_set():
                return
        except Exception as exc:
            logging.exception('Ошибка проверки файлов первой вкладки')
            error = str(exc)
        ui_call(self, self._first_tab_check_done, dataset, check, results, error, on_done, silent)

    def _first_tab_check_done(self, dataset, check, results, error, on_done, silent):
        if not self._first_tab_current(dataset, check) or self._first_tab_check_event.is_set():
            return
        self._first_tab_check_running = False
        if error:
            for item in self._first_tab_items():
                self._apply_first_tab_result(item, {
                    'status': 'unavailable', 'label': sym_resolution.STATUS_LABELS['unavailable'],
                    'name': item['excel_name'], 'path': '', 'source': '',
                    'candidates': [], 'message': 'Ошибка проверки: ' + error})
            self._refresh_first_tab_views()
            self.first_tab_summary_var.set('Проверка не выполнена: ' + error)
            if not silent:
                messagebox.showerror('Проверка SYM', error, parent=self)
            return
        for row_id, result in results:
            item = self._first_tab_table_map.get(row_id)
            if item is not None:
                self._apply_first_tab_result(item, result)
        self._refresh_first_tab_views()
        if on_done is not None:
            on_done()

    def apply_server_links(self):
        return self._begin_first_tab_check(silent=True)

    def start_search(self):
        if not self.grouped_parts:
            messagebox.showwarning('Проверка', 'Сначала загрузите перечень из Excel.', parent=self)
            return
        self._begin_first_tab_check(silent=False)

    def _pending_link_names(self):
        result, seen = [], set()
        for item in self._first_tab_resolution_errors():
            name = item.get('excel_name') or item.get('part_name') or ''
            if name and name not in seen:
                result.append(name)
                seen.add(name)
        return result

    def _update_link_status(self):
        items = self._first_tab_items()
        states = {state: 0 for state in _FINAL_STATES}
        checking = 0
        for item in items:
            state = item.get('resolution_state')
            if state in states:
                states[state] += 1
            else:
                checking += 1
        invalid = len(self._first_tab_qty_errors(items))
        summary = ('Доступны: %d | Недоступны: %d | Варианты: %d | Не найдены: %d | Ошибки количества: %d' % (
            states['available'], states['unavailable'], states['ambiguous'], states['missing'], invalid))
        if checking:
            summary += ' | Не проверены: %d' % checking
        self.link_status_var.set(summary if items else '')
        self.first_tab_summary_var.set(summary if items else 'Загрузите перечень из Excel.')

    def review_lr_duplicates(self):
        """Mark group-local repetitions; project UI offers the explicit decision."""
        return lr_duplicates.find_batches(self.grouped_parts)

    def load_from_excel(self):
        path = filedialog.askopenfilename(title='Выберите файл Excel', filetypes=[('Excel', '*.xlsx')], parent=self)
        if not path:
            return
        try:
            groups, added, launch, meta = excel_parser.parse_excel(path, preserve_positions=True)
        except Exception as error:
            logging.exception('Не удалось загрузить перечень')
            messagebox.showerror('Загрузка Excel', str(error), parent=self)
            return
        self._cancel_first_tab_check()
        self._first_tab_dataset_generation += 1
        self._first_tab_row_counter = 0
        self.grouped_parts = groups
        self.excel_meta = meta or {}
        self.last_excel_path = path
        self.fixed_excel_path = ''
        self.last_check_result = None
        self.local_conflicts = []
        self._first_tab_input_launch = launch
        self.first_tab_file_var.set('Excel: ' + path)
        self.first_tab_launch_var.set('Запуск: ' + (_text(launch) if launch else 'не определён'))
        self.rns_mode_var.set('production')
        self.only_problems_var.set(False)
        self._ensure_first_tab_ids()
        quantity_validation.refresh_item_quantities(self._first_tab_items())
        if launch:
            self.project_name.set('zapusk %s' % launch)
            project = os.path.join(self.base_copy_dir.get().strip(), self.project_name.get().strip())
            self.check_folder.set(project)
            self.target_rns_dir.set(project)
        self.update_group_dropdown()
        self._refresh_first_tab_views()
        if groups:
            self.review_lr_duplicates()
            self._begin_first_tab_check(silent=True)
        else:
            messagebox.showwarning('Перечень пуст', 'В Excel не найдены позиции LS/LR.', parent=self)

    def clear_all_data(self):
        if self.grouped_parts and not messagebox.askyesno(
                'Очистить перечень', 'Удалить загруженный перечень из памяти? Исходный Excel и сохранённые связи не изменятся.', parent=self):
            return
        self._cancel_first_tab_check()
        self._first_tab_dataset_generation += 1
        self.grouped_parts = {}
        self.excel_meta = {}
        self.last_excel_path = ''
        self.fixed_excel_path = ''
        self.last_check_result = None
        self.local_conflicts = []
        self._first_tab_table_map = {}
        self._first_tab_input_launch = None
        self.first_tab_file_var.set('Excel: не загружен')
        self.first_tab_launch_var.set('Запуск: не определён')
        self.rns_mode_var.set('production')
        self.update_group_dropdown()
        self._refresh_first_tab_views()

    def update_total_count(self):
        items = self._first_tab_items()
        invalid = self._first_tab_qty_errors(items)
        total = sum(int(item['qty']) for item in items if item.get('qty_valid'))
        self.total_parts_var.set('Позиций: %d | Подтверждено штук: %d | Ошибок количества: %d' % (
            len(items), total, len(invalid)))

    def refresh_tree(self):
        self._ensure_first_tab_ids()
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        group = self.current_group.get()
        items = self.grouped_parts.get(group, [])
        quantity_validation.refresh_item_quantities(items)
        visible = [item for item in items if not self.only_problems_var.get() or self._first_tab_item_problem(item)]
        numbering = {id(item): number for number, item in enumerate(items, 1)}
        for item in visible:
            state = item.get('resolution_state')
            result = item.get('resolution_result') or {}
            rows = _source_rows(item)
            source_text = ', '.join(_text(row.get('row')) for row in rows) or '—'
            note = item.get('note') or ''
            if item.get('qty_error'):
                note = naming.append_note(note, 'Количество: ' + item['qty_error'])
            if result.get('message') and state != 'available':
                note = naming.append_note(note, result['message'])
            tags = ('qty_error',) if not item.get('qty_valid') else (
                'available' if state == 'available' else 'ambiguous' if state == 'ambiguous' else 'problem',)
            shown_status = 'Ошибка количества' if not item.get('qty_valid') else item.get('status') or 'Не проверено'
            self.tree.insert('', 'end', iid=item['row_id'], values=(
                numbering[id(item)], item.get('excel_name') or item.get('part_name') or '',
                item.get('server_name') or result.get('name') or '', item.get('qty') or '',
                source_text, shown_status, note,
                item.get('server_path') or (result.get('path') if state == 'unavailable' else '') or ''), tags=tags)
        total = sum(int(item['qty']) for item in items if item.get('qty_valid'))
        self.group_count_var.set('Группа: %d позиций | %d подтверждённых штук | показано: %d' % (
            len(items), total, len(visible)))

    def _needs_manual_check(self, item):
        return self._first_tab_item_problem(item)

    def manual_select_item(self, event=None):
        iid = self.tree.identify_row(event.y) if event is not None and hasattr(event, 'y') else ''
        if not iid:
            selection = self.tree.selection()
            iid = selection[0] if selection else ''
        item = self._first_tab_table_map.get(iid)
        if item is None:
            return
        column = self.tree.identify_column(event.x) if event is not None and hasattr(event, 'x') else ''
        if column == '#4':
            self.edit_first_tab_quantity(item)
        else:
            self.choose_first_tab_symbol(item)

    def edit_first_tab_quantity(self, item):
        sources = _source_rows(item)
        if not sources:
            messagebox.showwarning('Количество', 'У позиции нет исходной строки Excel. Перезагрузите перечень.', parent=self)
            return None
        return QuantityEditDialog(self, item, sources)

    def _apply_first_tab_quantity(self, source, raw):
        checked = quantity_validation.validate_quantity(raw)
        if not checked['valid']:
            messagebox.showwarning('Количество', checked['error'], parent=self)
            return False
        self._cancel_first_tab_check()
        try:
            canonical = quantity_validation.apply_quantity_edit(self.grouped_parts, source['row'], raw)
        except (ValueError, TypeError, KeyError) as error:
            messagebox.showerror('Количество', str(error), parent=self)
            return False
        self._refresh_first_tab_views()
        self._begin_first_tab_check(silent=True)
        return canonical

    def choose_first_tab_symbol(self, item):
        candidates = (item.get('resolution_result') or {}).get('candidates') or []
        rows = file_index.catalog_rows(self.global_file_index)
        # Include additional-folder candidates; no independent file scan is started.
        seen = {_path_key(row.get('path')) for row in rows}
        for candidate in candidates:
            if candidate.get('path') and _path_key(candidate['path']) not in seen:
                rows.append({'path': candidate['path'], 'file_name': ntpath.basename(candidate['path']),
                             'stem': candidate.get('name') or ntpath.splitext(ntpath.basename(candidate['path']))[0]})
                seen.add(_path_key(candidate['path']))
        return SymbolChoiceDialog(self, item, rows, candidates,
                                  lambda path, name: self._confirm_first_tab_symbol(item, path, name))

    def _confirm_first_tab_symbol(self, item, path, name):
        if not any(item is current for current in self._first_tab_items()):
            return
        self._cancel_first_tab_check()
        self._ensure_first_tab_ids()
        dataset, check = self._first_tab_dataset_generation, self._first_tab_check_generation
        row_id = item['row_id']
        event = threading.Event()
        self._first_tab_check_event = event
        self._first_tab_check_running = True
        item['resolution_state'] = 'checking'
        item['status'] = 'Проверяется выбранный файл...'
        item.update(server_name='', server_path='', found_path=None, link_source='')
        self._first_tab_actions()
        self.refresh_tree()
        try:
            index = copy.deepcopy(self.global_file_index)
            local = copy.deepcopy(self.local_sym_index)
            links = copy.deepcopy(sym_links.load_links())
        except Exception as error:
            self._first_tab_check_running = False
            self._apply_first_tab_result(item, {
                'status': 'unavailable', 'label': sym_resolution.STATUS_LABELS['unavailable'],
                'name': name, 'path': path, 'source': '', 'candidates': [],
                'message': 'Не удалось подготовить проверку выбранного файла: ' + str(error)})
            self._refresh_first_tab_views()
            messagebox.showwarning('Выбор не подтверждён', str(error), parent=self)
            return
        original = item['excel_name']
        threading.Thread(target=self._first_tab_manual_worker,
                         args=(dataset, check, event, row_id, original, path, name, index, local, links),
                         daemon=True).start()

    def _first_tab_manual_worker(self, dataset, check, event, row_id, original, path, name, index, local, links):
        if event.is_set():
            return
        try:
            result = sym_resolution.resolve_symbol(original, index, local_index=local,
                                                   links=links, preferred_path=path,
                                                   preferred_name=name, cache={})
        except Exception as error:
            result = {'status': 'unavailable', 'label': sym_resolution.STATUS_LABELS['unavailable'],
                      'name': name, 'path': path, 'source': 'manual', 'candidates': [], 'message': str(error)}
        if not event.is_set():
            ui_call(self, self._first_tab_manual_done, dataset, check, row_id, path, name, result)

    def _first_tab_manual_done(self, dataset, check, row_id, path, name, result):
        if not self._first_tab_current(dataset, check) or self._first_tab_check_event.is_set():
            return
        self._first_tab_check_running = False
        item = self._first_tab_table_map.get(row_id)
        if item is None:
            self._first_tab_actions()
            return
        if result.get('status') != 'available' or _path_key(result.get('path')) != _path_key(path):
            self._apply_first_tab_result(item, result)
            self._refresh_first_tab_views()
            messagebox.showwarning('Файл недоступен', result.get('message') or 'Путь не подтверждён.', parent=self)
            return
        item['confirmed_path'], item['confirmed_name'] = path, result.get('name') or name
        self._apply_first_tab_result(item, result)
        problems = []
        try:
            saved = sym_links.remember(item['excel_name'], item['confirmed_name'], server_path=path,
                                       source=sym_links.SOURCE_MANUAL)
            if not saved or _path_key(saved.get('server_path')) != _path_key(path):
                problems.append('Связь не записана в постоянную память.')
        except Exception as error:
            problems.append('Не удалось сохранить связь: ' + str(error))
        if not problems:
            try:
                sym_names.remember_alias(item['excel_name'], item['confirmed_name'])
                sym_names.remember_name(item['excel_name'], item['confirmed_name'],
                                        source=sym_names.TRUST_MANUAL, note='подтверждён точный путь')
                code = sym_names.canon_code(item['excel_name'])
                entry = sym_names.load_entries().get(code) or {}
                if entry.get('correct_name') != item['confirmed_name']:
                    problems.append('Не удалось подтвердить сохранение имени.')
                right = sym_names.canon_code(item['confirmed_name'])
                if code != right and sym_names.load_aliases().get(code) != right:
                    problems.append('Не удалось подтвердить сохранение алиаса.')
            except Exception as error:
                problems.append('Не удалось сохранить память имени: ' + str(error))
        try:
            merged = file_index.merge_index(self.global_file_index, {
                file_index.index_key(item['confirmed_name']): [path]})
            if merged != self.global_file_index:
                if file_index.save_index(merged):
                    self.global_file_index = merged
                    status_var = getattr(self, 'index_status_var', None)
                    if status_var is not None:
                        status_var.set('В общей базе SYM: %d файлов' % file_index.count_files(merged))
                else:
                    problems.append('Не удалось сохранить пополнение файлового каталога.')
        except Exception as error:
            problems.append('Не удалось сохранить каталог: ' + str(error))
        item['link_persisted'] = not problems
        self._refresh_first_tab_views()
        if hasattr(self, 'sym_panel'):
            self.sym_panel.refresh_catalog_view()
        if problems:
            messagebox.showwarning('Выбор действует в текущем сеансе', '\n'.join(problems) +
                                   '\nТочный выбранный путь сохранён в перечне до его очистки.', parent=self)
        else:
            self.first_tab_summary_var.set('Сохранена точная связь: %s → %s' % (item['excel_name'], path))

    def open_link_dialog(self):
        if not self.grouped_parts:
            messagebox.showwarning('Проблемы перечня', 'Сначала загрузите Excel.', parent=self)
            return None
        current = self._first_tab_review_dialog
        if current is not None:
            try:
                if current.winfo_exists():
                    current.lift()
                    current.refresh_items()
                    return current
            except (tk.TclError, RuntimeError):
                pass
        dialog = ProblemReviewDialog(self)
        self._first_tab_review_dialog = dialog
        return dialog

    def make_fixed_excel(self):
        source = getattr(self, 'last_excel_path', '') or ''
        if not self.grouped_parts or not source:
            messagebox.showwarning('Excel', 'Сначала загрузите исходный перечень.', parent=self)
            return
        dataset = self._first_tab_dataset_generation
        if self._first_tab_qty_errors() or self._first_tab_resolution_errors():
            dialog = self.open_link_dialog()
            if dialog is not None:
                self.wait_window(dialog)
        if dataset != self._first_tab_dataset_generation or source != self.last_excel_path:
            return
        self._begin_first_tab_check(
            on_done=lambda: self._finish_first_tab_fixed_excel(dataset, source), silent=True)

    def _finish_first_tab_fixed_excel(self, dataset, source):
        if dataset != self._first_tab_dataset_generation or source != self.last_excel_path:
            return
        invalid = self._first_tab_qty_errors()
        if invalid:
            messagebox.showwarning('Количество не исправлено',
                                   'В перечне осталось ошибок количества: %d. Копия Excel не записана.' % len(invalid), parent=self)
            return
        unresolved = self._first_tab_resolution_errors()
        if unresolved and not messagebox.askyesno(
                'Частично исправленный Excel',
                'Не подтверждено файлов: %d. Их имена останутся исходными.\nСохранить частично исправленную копию?' % len(unresolved), parent=self):
            return
        names = {}
        for item in self._first_tab_items():
            if item.get('resolution_state') == 'available' and item.get('server_path'):
                names.setdefault(sym_links.make_key(item['excel_name']), set()).add(item['server_name'])
        def resolver(name):
            found = names.get(sym_links.make_key(name)) or set()
            return next(iter(found)) if len(found) == 1 else None
        try:
            result = excel_fix.write_fixed_excel(
                source, self.excel_meta.get('rows') or [], resolver, target_path=None,
                quantity_changes=quantity_validation.quantity_corrections(self.excel_meta))
        except Exception as error:
            logging.exception('Ошибка записи исправленной копии Excel')
            messagebox.showerror('Excel', str(error), parent=self)
            return
        self.fixed_excel_path = result['target']
        self.check_folder.set(os.path.dirname(result['target']))
        messagebox.showinfo('Копия Excel создана',
                            '%s\nИзменено имён: %d\nИсправлено количеств: %d\nБез связи: %d' % (
                                result['target'], len(result.get('changed') or []),
                                len(result.get('quantity_changed') or []), len(result.get('skipped') or [])), parent=self)

    def create_main_tab(self, parent):
        ui_style.heading(parent, 'Перечень и раскрой',
                         'Excel → проверка файлов и количества → исправление проблем → сохранение RNS.')
        frame = tk.Frame(parent, bg=ui_style.C_BG)
        frame.pack(fill='both', expand=True)
        self._build_excel_section(frame)
        self._build_rns_section(frame)
        self._first_tab_actions()

    def _build_excel_section(self, parent):
        wrap = tk.LabelFrame(parent, text='1. Перечень и проверка', font=ui_style.FONT_TITLE,
                             fg=ui_style.C_PRIMARY, padx=8, pady=6)
        wrap.pack(fill='both', expand=True, pady=(0, 4))
        tk.Label(wrap, textvariable=self.first_tab_file_var, anchor='w', fg=ui_style.C_NEUTRAL,
                 wraplength=1250).pack(fill='x')
        tk.Label(wrap, textvariable=self.first_tab_launch_var, anchor='w', font=ui_style.FONT_BOLD).pack(fill='x')
        bar = tk.Frame(wrap)
        bar.pack(fill='x', pady=4)
        tk.Button(bar, text='ЗАГРУЗИТЬ ИЗ EXCEL', command=self.load_from_excel,
                  bg=ui_style.C_PRIMARY, fg='white').pack(side='left')
        tk.Button(bar, text='Очистить перечень', command=self.clear_all_data).pack(side='left', padx=6)
        tk.Label(bar, textvariable=self.total_parts_var, font=ui_style.FONT_BOLD).pack(side='left', padx=12)
        tk.Checkbutton(wrap, text='Дополнительная папка SYM — расширенные параметры',
                       variable=self.extra_sym_options_var, command=self._toggle_first_tab_extra).pack(anchor='w')
        self._first_tab_extra_frame = tk.Frame(wrap)
        tk.Label(self._first_tab_extra_frame, text='Доп. папка SYM:').pack(side='left')
        tk.Entry(self._first_tab_extra_frame, textvariable=self.local_sym_dir, width=55).pack(side='left', fill='x', expand=True, padx=5)
        tk.Button(self._first_tab_extra_frame, text='Обзор...', command=self.browse_local_sym_dir).pack(side='left')
        tk.Button(self._first_tab_extra_frame, text='Сбросить', command=self.clear_local_sym_dir).pack(side='left', padx=4)
        tk.Label(self._first_tab_extra_frame, textvariable=self.local_sym_info).pack(side='left')
        self._first_tab_group_frame = tk.Frame(wrap)
        self._first_tab_group_frame.pack(fill='x', pady=4)
        tk.Label(self._first_tab_group_frame, text='Группа:').pack(side='left')
        self.group_combo = ttk.Combobox(self._first_tab_group_frame, textvariable=self.current_group,
                                        state='readonly', width=80)
        self.group_combo.pack(side='left', fill='x', expand=True, padx=8)
        self.group_combo.bind('<<ComboboxSelected>>', self.on_group_select)
        tk.Label(self._first_tab_group_frame, textvariable=self.group_count_var).pack(side='left')
        tk.Label(wrap, textvariable=self.group_full_var, anchor='w', justify='left', wraplength=1250).pack(fill='x')
        tk.Checkbutton(wrap, text='Только проблемные', variable=self.only_problems_var,
                       command=self.refresh_tree).pack(anchor='w')
        area = tk.Frame(wrap)
        area.pack(fill='both', expand=True, pady=4)
        columns = ('num', 'excel_name', 'server_name', 'qty', 'source_rows', 'status', 'note', 'path')
        self.tree = ttk.Treeview(area, columns=columns, show='headings', height=10)
        for key, title, width in (
                ('num', '№', 45), ('excel_name', 'Имя в Excel', 210),
                ('server_name', 'Выбранный SYM', 230), ('qty', 'Кол-во', 80),
                ('source_rows', 'Строки Excel', 110), ('status', 'Статус', 220),
                ('note', 'Замечание', 300), ('path', 'Полный путь', 460)):
            self.tree.heading(key, text=title)
            self.tree.column(key, width=width, anchor='w')
        for tag, color in (('available', '#E8F5E9'), ('ambiguous', '#FFF3CD'),
                           ('problem', '#FEE2E2'), ('qty_error', '#F8D7DA')):
            self.tree.tag_configure(tag, background=color)
        vertical = ttk.Scrollbar(area, orient='vertical', command=self.tree.yview)
        horizontal = ttk.Scrollbar(area, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal.grid(row=1, column=0, sticky='ew')
        area.rowconfigure(0, weight=1)
        area.columnconfigure(0, weight=1)
        self.tree.bind('<Double-1>', self.manual_select_item)
        actions = tk.Frame(wrap)
        actions.pack(fill='x', pady=4)
        self.btn_search = tk.Button(actions, text='ПРОВЕРИТЬ ПО БАЗЕ SYM', command=self.start_search,
                                    bg=ui_style.C_PRIMARY, fg='white')
        self.btn_search.pack(side='left')
        self.btn_link_sym = tk.Button(actions, text='ИСПРАВИТЬ ПРОБЛЕМЫ', command=self.open_link_dialog,
                                      bg=ui_style.C_WARNING)
        self.btn_link_sym.pack(side='left', padx=6)
        self.btn_fix_excel = tk.Button(actions, text='СОЗДАТЬ ИСПРАВЛЕННЫЙ EXCEL', command=self.make_fixed_excel,
                                       bg=ui_style.C_SUCCESS, fg='white')
        self.btn_fix_excel.pack(side='left', padx=6)
        self.btn_conflicts = tk.Button(actions, text='ВАРИАНТЫ / КОНФЛИКТЫ', command=self.open_link_dialog)
        self.btn_conflicts.pack(side='left', padx=6)
        tk.Label(wrap, textvariable=self.first_tab_summary_var, anchor='w', wraplength=1250).pack(fill='x')

    def _toggle_first_tab_extra(self):
        if self.extra_sym_options_var.get():
            self._first_tab_extra_frame.pack(fill='x', pady=3, before=self._first_tab_group_frame)
        else:
            self._first_tab_extra_frame.pack_forget()

    def _build_rns_section(self, parent):
        wrap = tk.LabelFrame(parent, text='2. Создание RNS', font=ui_style.FONT_TITLE,
                             fg=ui_style.C_PRIMARY, padx=8, pady=6)
        wrap.pack(fill='x', pady=4)
        row = tk.Frame(wrap)
        row.pack(fill='x', pady=2)
        tk.Label(row, text='Папка RNS:').pack(side='left')
        tk.Entry(row, textvariable=self.target_rns_dir, width=55).pack(side='left', fill='x', expand=True, padx=5)
        tk.Button(row, text='Обзор...', command=self.browse_target_dir).pack(side='left', padx=4)
        tk.Button(row, text='Выбрать RNS...', command=self.pick_existing_rns).pack(side='left', padx=4)
        row = tk.Frame(wrap)
        row.pack(fill='x', pady=2)
        tk.Label(row, text='Имя файла:').pack(side='left')
        tk.Entry(row, textvariable=self.target_rns_name, width=45).pack(side='left', padx=5)
        tk.Label(row, textvariable=self.rns_preview_var, fg=ui_style.C_SUCCESS).pack(side='left', padx=8)
        self.target_rns_name.trace_add('write', lambda *args: self._update_rns_preview())
        tk.Label(wrap, textvariable=self.sheet_size_info_var, anchor='w', font=ui_style.FONT_BOLD).pack(fill='x')
        row = tk.Frame(wrap)
        row.pack(fill='x', pady=3)
        tk.Radiobutton(row, text='Производственный RNS', variable=self.rns_mode_var, value='production',
                       command=self._update_rns_preview).pack(side='left')
        tk.Radiobutton(row, text='Черновик (не для производства)', variable=self.rns_mode_var, value='draft',
                       command=self._update_rns_preview).pack(side='left', padx=12)
        tk.Label(wrap, textvariable=self.template_info_var, anchor='w').pack(fill='x')
        tk.Button(wrap, text='Шаблон и параметры — Настройки',
                  command=lambda: self.notebook.select(self.tab_settings)).pack(anchor='w', pady=2)
        self.btn_generate = tk.Button(wrap, text='ПЕРЕЗАПИСАТЬ / СОХРАНИТЬ RNS', command=self.generate_rns,
                                      font=ui_style.FONT_H1, bg=ui_style.C_OK_BG)
        self.btn_generate.pack(fill='x', pady=4)


class _FirstTabDialog(tk.Toplevel):
    def __init__(self, owner):
        self._previous_grab = owner.grab_current()
        tk.Toplevel.__init__(self, owner)
        self.transient(owner)
        self.grab_set()
        self.protocol('WM_DELETE_WINDOW', self.destroy)

    def destroy(self):
        previous = self._previous_grab
        tk.Toplevel.destroy(self)
        if previous is not None:
            try:
                if previous.winfo_exists():
                    previous.grab_set()
            except (tk.TclError, RuntimeError):
                pass


class SymbolChoiceDialog(_FirstTabDialog):
    """Catalog first, exact full-path selection; content is never opened here."""
    def __init__(self, owner, item, rows, candidates, on_select):
        _FirstTabDialog.__init__(self, owner)
        self.owner, self.item, self.rows, self.on_select = owner, item, rows, on_select
        self.candidates = candidates
        self._row_map = {}
        self.title('Выбрать точный SYM: ' + (item.get('excel_name') or ''))
        self.geometry('1150x560')
        self.transient(owner)
        tk.Label(self, text='Сначала выберите файл из общего каталога по полному пути.', anchor='w').pack(fill='x', padx=8, pady=5)
        self.query = tk.StringVar(value='')
        row = tk.Frame(self)
        row.pack(fill='x', padx=8)
        tk.Label(row, text='Фильтр имени/пути:').pack(side='left')
        tk.Entry(row, textvariable=self.query).pack(side='left', fill='x', expand=True, padx=5)
        tk.Button(row, text='Показать подходящие', command=lambda: self._fill(True)).pack(side='left')
        tk.Button(row, text='Весь каталог', command=lambda: self._fill(False)).pack(side='left', padx=5)
        area = tk.Frame(self)
        area.pack(fill='both', expand=True, padx=8, pady=5)
        self.tree = ttk.Treeview(area, columns=('name', 'path', 'state'), show='headings', selectmode='browse')
        for key, label, width in (('name', 'Имя файла', 250), ('path', 'Полный путь', 620), ('state', 'Последняя проверка', 200)):
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width)
        vs = ttk.Scrollbar(area, orient='vertical', command=self.tree.yview)
        hs = ttk.Scrollbar(area, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vs.grid(row=0, column=1, sticky='ns')
        hs.grid(row=1, column=0, sticky='ew')
        area.rowconfigure(0, weight=1)
        area.columnconfigure(0, weight=1)
        self.info = tk.StringVar()
        tk.Label(self, textvariable=self.info, anchor='w').pack(fill='x', padx=8)
        bar = tk.Frame(self)
        bar.pack(fill='x', padx=8, pady=8)
        tk.Button(bar, text='Выбрать и проверить путь', command=self._accept).pack(side='left')
        tk.Button(bar, text='Файл вне базы...', command=self._browse).pack(side='left', padx=8)
        tk.Button(bar, text='Отмена', command=self.destroy).pack(side='right')
        self._filter_after = None
        self._suitable = bool(candidates)
        self.tree.bind('<Double-1>', self._double_click)
        self.query.trace_add('write', self._queue_filter)
        self._fill(self._suitable)

    def _queue_filter(self, *args):
        if self._filter_after is not None:
            self.after_cancel(self._filter_after)
        self._filter_after = self.after(180, lambda: self._fill(False))

    def _double_click(self, event):
        iid = self.tree.identify_row(event.y)
        if iid in self._row_map:
            self.tree.selection_set(iid)
            self._accept()
        return 'break'

    def _fill(self, suitable=False):
        if self._filter_after is not None:
            self.after_cancel(self._filter_after)
        self._filter_after = None
        self._suitable = suitable
        selected = self.tree.selection()
        preserve = self._row_map.get(selected[0]) if selected else None
        for row in self.tree.get_children():
            self.tree.delete(row)
        self._row_map = {}
        query = self.query.get().strip().casefold()
        candidate_map = {_path_key(row.get('path')): row for row in self.candidates}
        rows = self.candidates if suitable and self.candidates else self.rows
        matches = [row for row in rows if query in (_text(row.get('name') or row.get('stem') or row.get('file_name')) + ' ' + _text(row.get('path'))).casefold()]
        for number, row in enumerate(matches[:500]):
            path = row.get('path') or ''
            name = row.get('name') or row.get('stem') or ntpath.splitext(ntpath.basename(path))[0]
            check = candidate_map.get(_path_key(path))
            state = 'Доступен' if check and check.get('available') else 'Недоступен' if check else 'Будет проверен при выборе'
            iid = 'choice-%d' % number
            self._row_map[iid] = (path, name)
            self.tree.insert('', 'end', iid=iid, values=(name, path, state))
            if preserve and _path_key(preserve[0]) == _path_key(path):
                self.tree.selection_set(iid)
                self.tree.focus(iid)
        self.info.set('Показано %d из %d. Для большого каталога уточните фильтр.' % (min(500, len(matches)), len(matches)))

    def destroy(self):
        after = getattr(self, '_filter_after', None)
        if after is not None:
            self.after_cancel(after)
            self._filter_after = None
        _FirstTabDialog.destroy(self)

    def _accept(self):
        selected = self.tree.selection()
        if not selected or selected[0] not in self._row_map:
            return
        path, name = self._row_map[selected[0]]
        self.on_select(path, name)
        self.destroy()

    def _browse(self):
        path = filedialog.askopenfilename(title='Укажите SYM вне каталога', filetypes=[('SYM', '*.sym')], parent=self)
        if path:
            self.on_select(path, ntpath.splitext(ntpath.basename(path))[0])
            self.destroy()


class QuantityEditDialog(_FirstTabDialog):
    def __init__(self, owner, item, sources):
        _FirstTabDialog.__init__(self, owner)
        self.owner, self.sources = owner, sources
        self.title('Исправить количество: ' + (item.get('excel_name') or ''))
        self.geometry('900x430')
        self.transient(owner)
        tk.Label(self, text='Правка изменит только перечень в памяти. Исходный Excel не перезаписывается.', wraplength=850).pack(fill='x', padx=8, pady=6)
        self.tree = ttk.Treeview(self, columns=('row', 'col', 'raw', 'current', 'error'), show='headings', selectmode='browse')
        for key, label, width in (('row', 'Строка', 70), ('col', 'Колонка количества', 140), ('raw', 'Исходное значение', 170), ('current', 'Текущее', 120), ('error', 'Ошибка', 340)):
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width)
        self.tree.pack(fill='both', expand=True, padx=8)
        for number, source in enumerate(sources):
            self.tree.insert('', 'end', iid='qty-%d' % number, values=(
                source.get('row'), source.get('qty_col'), _text(source.get('qty_raw')),
                source.get('qty_value') or '', source.get('qty_error') or ''))
        self.tree.selection_set('qty-0')
        self.value = tk.StringVar(value=_text(sources[0].get('qty_value') or ''))
        row = tk.Frame(self)
        row.pack(fill='x', padx=8, pady=6)
        tk.Label(row, text='Новое положительное целое количество:').pack(side='left')
        tk.Entry(row, textvariable=self.value, width=20).pack(side='left', padx=8)
        self.tree.bind('<<TreeviewSelect>>', self._select)
        tk.Button(row, text='Применить к выбранной исходной строке', command=self._apply).pack(side='left')
        tk.Button(self, text='Закрыть', command=self.destroy).pack(anchor='e', padx=8, pady=6)

    def _index(self):
        selected = self.tree.selection()
        return int(selected[0].split('-')[-1]) if selected else None

    def _select(self, event=None):
        index = self._index()
        if index is not None:
            self.value.set(_text(self.sources[index].get('qty_value') or ''))

    def _apply(self):
        index = self._index()
        if index is None:
            return
        if self.owner._apply_first_tab_quantity(self.sources[index], self.value.get()):
            self.destroy()


class ProblemReviewDialog(_FirstTabDialog):
    def __init__(self, owner):
        _FirstTabDialog.__init__(self, owner)
        self.owner = owner
        self.title('Проблемы перечня: сначала количество, затем SYM')
        self.geometry('1100x550')
        self.transient(owner)
        self.grab_set()
        self.protocol('WM_DELETE_WINDOW', self._close)
        self._row_map = {}
        self.tree = ttk.Treeview(self, columns=('name', 'rows', 'qty', 'status', 'message'), show='headings', selectmode='browse')
        for key, label, width in (('name', 'Имя Excel', 240), ('rows', 'Строки', 100), ('qty', 'Кол-во', 85), ('status', 'Что исправить', 220), ('message', 'Подробности', 450)):
            self.tree.heading(key, text=label)
            self.tree.column(key, width=width)
        self.tree.pack(fill='both', expand=True, padx=8, pady=8)
        bar = tk.Frame(self)
        bar.pack(fill='x', padx=8, pady=6)
        tk.Button(bar, text='Исправить количество', command=self._quantity).pack(side='left')
        tk.Button(bar, text='Выбрать точный SYM', command=self._symbol).pack(side='left', padx=8)
        tk.Button(bar, text='Проверить заново', command=lambda: owner._begin_first_tab_check(silent=True)).pack(side='left')
        tk.Button(bar, text='Закрыть', command=self._close).pack(side='right')
        self.tree.bind('<Double-1>', lambda event: self._auto())
        self.refresh_items()

    def refresh_items(self):
        selected = self.tree.selection()
        preserve = selected[0] if selected else None
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        invalid = self.owner._first_tab_qty_errors()
        ids = {id(item) for item in invalid}
        remaining = [item for item in self.owner._first_tab_resolution_errors() if id(item) not in ids]
        self._row_map = {}
        for item in invalid + remaining:
            row_id = item['row_id']
            self._row_map[row_id] = item
            rows = ', '.join(_text(source.get('row')) for source in _source_rows(item))
            error = item.get('qty_error') or (item.get('resolution_result') or {}).get('message') or ''
            state = 'Ошибка количества' if id(item) in ids else item.get('status') or 'Не проверено'
            self.tree.insert('', 'end', iid=row_id, values=(item['excel_name'], rows, item.get('qty') or '', state, error))
        if preserve in self._row_map:
            self.tree.selection_set(preserve)

    def _item(self):
        selected = self.tree.selection()
        return self._row_map.get(selected[0]) if selected else None

    def _quantity(self):
        item = self._item()
        if item is not None:
            self.owner.edit_first_tab_quantity(item)

    def _symbol(self):
        item = self._item()
        if item is not None:
            self.owner.choose_first_tab_symbol(item)

    def _auto(self):
        item = self._item()
        if item is not None:
            self._quantity() if not item.get('qty_valid') else self._symbol()

    def _close(self):
        if self.owner._first_tab_check_running:
            if not messagebox.askyesno(
                    'Проверка ещё выполняется',
                    'Выбранный файл может быть ещё не подтверждён. Отменить текущую проверку и закрыть обзор?', parent=self):
                return
            self.owner._cancel_first_tab_check()
        self.owner._first_tab_review_dialog = None
        self.destroy()
