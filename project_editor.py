"""Separate project editor: typing changes only a draft, Apply commits once."""
import copy
import ntpath
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import file_index
import project_model
import ui_style
from first_tab_workflow import SymbolChoiceDialog
from project_edits import ProjectEditDraft
from tree_sync import sync_tree


class ProjectEditDialog(tk.Toplevel):
    def __init__(self, owner, item=None, key=None, focus='sym', problems_only=False):
        self._previous_grab = owner.grab_current()
        tk.Toplevel.__init__(self, owner)
        self.owner = owner
        self.epoch = (owner._first_tab_dataset_generation, owner._project_data_revision)
        self.draft = ProjectEditDraft(owner.grouped_parts, owner.excel_meta, owner.project_name.get())
        self._selected = None
        self._form_snapshot = None
        self._syncing = False
        self._tree_cache = {}
        self._group_rows = {}
        self._filter_after = None
        self._catalog_rows = None
        self._committed = False
        self._path_confirm_intent = False
        self._name_source_intent = None
        self.title('Изменения перечня — применяются одной кнопкой')
        self.geometry('1360x740')
        self.minsize(1000, 580)
        self.transient(owner)
        self.grab_set()
        self.protocol('WM_DELETE_WINDOW', self.destroy)
        tk.Label(self, text='Меняйте SYM, количество, примечания, группы и имена RNS здесь. '
                           'Основная таблица и файлы не меняются до «Применить все изменения».',
                 anchor='w', justify='left', wraplength=1280).pack(fill='x', padx=10, pady=8)
        bar = tk.Frame(self)
        bar.pack(fill='x', padx=10)
        self.filter_var = tk.StringVar(master=self, value='')
        self.problems_var = tk.BooleanVar(master=self, value=problems_only)
        tk.Label(bar, text='Поиск:').pack(side='left')
        tk.Entry(bar, textvariable=self.filter_var).pack(side='left', fill='x', expand=True, padx=6)
        tk.Checkbutton(bar, text='Только проблемы', variable=self.problems_var,
                       command=self.refresh_items).pack(side='left')
        self.filter_var.trace_add('write', self._filter_changed)
        split = tk.PanedWindow(self, orient='horizontal', sashwidth=6)
        split.pack(fill='both', expand=True, padx=10, pady=6)
        left, self.form = tk.Frame(split), tk.Frame(split, padx=8)
        split.add(left, minsize=540, stretch='always')
        split.add(self.form, minsize=350, width=415)
        self.tree = ttk.Treeview(left, columns=('rns', 'name', 'qty', 'sym', 'state'),
                                 show='tree headings', selectmode='extended')
        self.tree.heading('#0', text='Лист / группа')
        self.tree.column('#0', width=190, stretch=False)
        for col, title, width in (('rns', 'RNS', 220), ('name', 'Исходный LR', 205),
                                  ('qty', 'Количество', 85), ('sym', 'Выбранный SYM / путь', 300),
                                  ('state', 'Состояние', 180)):
            self.tree.heading(col, text=title)
            self.tree.column(col, width=width, stretch=False)
        self.tree.tag_configure('problem', background='#DC2626', foreground='white')
        self.tree.tag_configure('available', background='#E8F5E9', foreground='#14532D')
        self.tree.tag_configure('changed', background='#FFF3CD', foreground='#713F12')
        self.tree.tag_configure('group', background='#E8EFF7')
        vs = ttk.Scrollbar(left, orient='vertical', command=self.tree.yview)
        hs = ttk.Scrollbar(left, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vs.grid(row=0, column=1, sticky='ns')
        hs.grid(row=1, column=0, sticky='ew')
        left.rowconfigure(0, weight=1)
        left.columnconfigure(0, weight=1)
        self.tree.bind('<<TreeviewSelect>>', self._select)
        self.selection_title = tk.StringVar(master=self, value='Выберите позицию или лист слева')
        tk.Label(self.form, textvariable=self.selection_title, font=ui_style.FONT_TITLE,
                 anchor='w', justify='left', wraplength=390).pack(fill='x', pady=(0, 8))
        self.position_form = tk.Frame(self.form)
        self.qty_var = tk.StringVar(master=self)
        self.path_var = tk.StringVar(master=self)
        self.note_var = tk.StringVar(master=self)
        self.target_var = tk.StringVar(master=self)
        self.qty_entry = self._field(self.position_form, 'Количество (положительное целое):', self.qty_var)
        self.path_entry = self._field(self.position_form, 'Точный полный путь SYM:', self.path_var)
        row = tk.Frame(self.position_form)
        row.pack(fill='x', pady=(0, 6))
        tk.Button(row, text='Из каталога...', command=self._choose_symbol).pack(side='left')
        tk.Button(row, text='Обзор файла...', command=self._browse_symbol).pack(side='left', padx=5)
        self._field(self.position_form, 'Примечание (не является ошибкой):', self.note_var)
        tk.Label(self.position_form, text='Целевая группа:', anchor='w').pack(fill='x')
        self.target_combo = ttk.Combobox(self.position_form, textvariable=self.target_var,
                                         values=list(self.draft.groups), state='readonly')
        self.target_combo.pack(fill='x', pady=(2, 6))
        tk.Button(self.position_form, text='Перенести выделенные позиции в эту группу',
                  command=self._move_selected).pack(fill='x', pady=3)
        repeats = tk.Frame(self.position_form)
        repeats.pack(fill='x', pady=5)
        tk.Button(repeats, text='Оставить повторы отдельно', command=lambda: self._duplicates('keep')).pack(fill='x')
        tk.Button(repeats, text='Объединить повторы', command=lambda: self._duplicates('merge')).pack(fill='x', pady=3)
        self.group_form = tk.Frame(self.form)
        self.name_var = tk.StringVar(master=self)
        self.x_var, self.y_var = tk.StringVar(master=self), tk.StringVar(master=self)
        self.tti_var, self.film_var = tk.BooleanVar(master=self), tk.BooleanVar(master=self)
        self.name_entry = self._field(self.group_form, 'Имя RNS (без пути):', self.name_var)
        self._field(self.group_form, 'X листа, мм:', self.x_var)
        self._field(self.group_form, 'Y листа, мм:', self.y_var)
        tk.Checkbutton(self.group_form, text='С ТТИ', variable=self.tti_var).pack(anchor='w')
        tk.Checkbutton(self.group_form, text='С плёнкой при раскрое', variable=self.film_var).pack(anchor='w')
        tk.Button(self.group_form, text='Вернуть предлагаемое имя RNS', command=self._default_name).pack(fill='x', pady=6)
        tk.Button(self.form, text='Внести правки в список изменений', command=self._stage).pack(fill='x', pady=8)
        tk.Button(self.form, text='Добавить подгруппу / другой формат...', command=self._subgroup).pack(fill='x')
        tk.Label(self.form, text='При выборе другой строки введённые правки остаются в этом окне. '
                                'Проверка выбранных SYM выполняется после общего применения. '
                                'Никакие папки здесь не создаются.',
                 justify='left', anchor='w', wraplength=390, fg=ui_style.C_MUTED).pack(fill='x', pady=12)
        bottom = tk.Frame(self)
        bottom.pack(fill='x', padx=10, pady=(2, 10))
        self.summary_var = tk.StringVar(master=self, value='Изменений пока нет')
        tk.Label(bottom, textvariable=self.summary_var, anchor='w').pack(side='left', fill='x', expand=True)
        self.apply_btn = tk.Button(bottom, text='ПРИМЕНИТЬ ВСЕ ИЗМЕНЕНИЯ', bg=ui_style.C_SUCCESS,
                                   fg='white', font=ui_style.FONT_BOLD, command=self._apply)
        self.apply_btn.pack(side='right')
        tk.Button(bottom, text='Отмена — ничего не применять', command=self.destroy).pack(side='right', padx=8)
        self.refresh_items()
        initial = item.get('row_id') if item else ('edit-group:' + self.draft.meta['group_info'][key]['group_id'] if key in self.draft.groups else None)
        if not initial or not self.tree.exists(initial):
            initial = next((row for row in self.draft.items() if self.tree.exists(row)),
                           next(iter(self.tree.get_children()), None))
        if initial:
            self.tree.selection_set(initial)
            self.tree.focus(initial)
            self.tree.see(initial)
            self._select()
        entry = self.qty_entry if focus == 'qty' else self.name_entry if focus == 'rns' else self.path_entry
        self._focus_after = self.after_idle(entry.focus_set)

    def _field(self, parent, title, var):
        tk.Label(parent, text=title, anchor='w').pack(fill='x')
        entry = tk.Entry(parent, textvariable=var)
        entry.pack(fill='x', pady=(2, 6))
        return entry

    def _filter_changed(self, *args):
        if self._filter_after is not None:
            self.after_cancel(self._filter_after)
        self._filter_after = self.after(180, self.refresh_items)

    def refresh_items(self):
        if self._filter_after is not None:
            self.after_cancel(self._filter_after)
        self._filter_after = None
        changes, groups = self.draft.changes()
        terms = self.filter_var.get().casefold().split()
        rows, self._group_rows = [], {}
        for key, items in self.draft.groups.items():
            info, name = self.draft.meta['group_info'][key], self.draft.meta['rns_names'][key]
            errors = project_model.group_issues(items, info)
            iid = 'edit-group:' + info['group_id']
            self._group_rows[iid] = key
            children = []
            for item in items:
                path = item.get('confirmed_path') or item.get('project_path') or item.get('server_path') or ''
                text = ' '.join(str(value or '') for value in (item['excel_name'], path, item.get('note'), key, name)).casefold()
                problem = self.owner._first_tab_item_problem(item)
                changed = item['row_id'] in changes
                if any(term not in text for term in terms) or (self.problems_var.get() and not problem and not changed):
                    continue
                tag = 'changed' if changed else 'problem' if problem else 'available'
                children.append((item['row_id'], iid, '', ('', item['excel_name'], item.get('qty'), path,
                                   'В списке изменений' if changed else item.get('status')), (tag,), False))
            if not children and (terms or self.problems_var.get()) and key not in groups and not errors:
                continue
            state = '; '.join(errors[:2]) if errors else ('Изменён' if key in groups else 'Готов')
            rows.append((iid, '', project_model.group_caption(info), (name, '', '', '', state),
                         ('problem' if errors and not children else 'group',), True))
            rows.extend(children)
        self._syncing = True
        try:
            sync_tree(self.tree, rows, self._tree_cache)
        finally:
            self._syncing = False
        self.target_combo.configure(values=list(self.draft.groups))
        self.summary_var.set('Изменено позиций: %d | затронуто групп: %d. Основная таблица пока не изменена.' % (len(changes), len(groups)))

    def _values(self):
        if self._selected and self._selected[0] == 'position':
            return tuple(var.get() for var in (self.qty_var, self.path_var, self.note_var, self.target_var))
        return tuple(var.get() for var in (self.name_var, self.x_var, self.y_var, self.tti_var, self.film_var))

    def _save_form(self, move_target=True):
        if not self._selected:
            return True
        path_intent = getattr(self, '_path_confirm_intent', False)
        name_intent = getattr(self, '_name_source_intent', None)
        if self._values() == self._form_snapshot and not path_intent and not name_intent:
            return True
        kind, key = self._selected
        try:
            if kind == 'position':
                self.draft.set_position(key, self.qty_var.get(), self.path_var.get(), self.note_var.get(),
                                        self.target_var.get() if move_target else None, confirm_path=path_intent)
            else:
                source = name_intent[0] if name_intent and name_intent[1] == self.name_var.get() else None
                # Name-only edits must not turn parser fallback sizes into facts.
                if self._values()[1:] != self._form_snapshot[1:]:
                    self.draft.set_group(key, self.name_var.get(), self.x_var.get(), self.y_var.get(),
                                         self.tti_var.get(), self.film_var.get(), name_source=source)
                elif self.name_var.get() != self.draft.meta['rns_names'][key] or source is not None:
                    self.draft.rename(key, self.name_var.get(), source or 'manual')
            self._path_confirm_intent = False
            self._name_source_intent = None
            self._form_snapshot = self._values()
            return True
        except ValueError as error:
            messagebox.showwarning('Правки не внесены', str(error), parent=self)
            return False

    def _select(self, event=None):
        if self._syncing:
            return
        selected = self.tree.selection()
        if not selected:
            return
        iid = selected[0]
        new = ('group', self._group_rows[iid]) if iid in self._group_rows else ('position', iid)
        if new == self._selected:
            return
        if not self._save_form():
            if self._selected:
                old = self._selected[1] if self._selected[0] == 'position' else 'edit-group:' + self.draft.meta['group_info'][self._selected[1]]['group_id']
                if self.tree.exists(old):
                    self._syncing = True
                    self.tree.selection_set(old)
                    self._syncing = False
            return
        self._selected = new
        self._path_confirm_intent = False
        self._name_source_intent = None
        self.position_form.pack_forget()
        self.group_form.pack_forget()
        kind, key = new
        if kind == 'position':
            item = self.draft.position(key)
            self.selection_title.set(item['excel_name'])
            self.qty_var.set(item.get('qty') or '')
            self.path_var.set(item.get('confirmed_path') or item.get('project_path') or item.get('server_path') or '')
            self.note_var.set(item.get('note') or '')
            self.target_var.set(item['group_key'])
            self.position_form.pack(fill='x', after=self.form.winfo_children()[0])
        else:
            info = self.draft.meta['group_info'][key]
            self.selection_title.set(project_model.group_caption(info))
            self.name_var.set(self.draft.meta['rns_names'][key])
            known_size = project_model.rns_sheet_dimensions(info)
            self.x_var.set(known_size[0] if known_size else '')
            self.y_var.set(known_size[1] if known_size else '')
            self.tti_var.set(bool(info.get('tti')))
            self.film_var.set(bool(info.get('film')))
            self.group_form.pack(fill='x', after=self.form.winfo_children()[0])
        self._form_snapshot = self._values()
        self.refresh_items()

    def _stage(self):
        if self._selected and self._selected[0] == 'group' and self._name_source_intent is None:
            self._name_source_intent = ('manual', self.name_var.get())
        if self._save_form():
            self.refresh_items()

    def _choose_symbol(self):
        if not self._selected or self._selected[0] != 'position':
            return
        item = self.draft.position(self._selected[1])
        candidates = (item.get('resolution_result') or {}).get('candidates') or []
        if self._catalog_rows is None:
            self._catalog_rows = file_index.catalog_rows(self.owner.global_file_index)
        rows = list(self._catalog_rows)
        seen = {ntpath.normcase(ntpath.normpath(row.get('path') or '')) for row in rows}
        for candidate in candidates:
            path = candidate.get('path') or ''
            if path and ntpath.normcase(ntpath.normpath(path)) not in seen:
                rows.append(candidate)
        SymbolChoiceDialog(self, item, rows, candidates, lambda path, name: self._pick_symbol(path))

    def _pick_symbol(self, path):
        self.path_var.set(path)
        self._path_confirm_intent = True
        self.summary_var.set('Точный путь выбран в окне правок. Он будет проверен после общего применения.')

    def _reveal(self, iid):
        if not self.tree.exists(iid):
            self.filter_var.set('')
            self.refresh_items()
        if self.tree.exists(iid):
            self.tree.selection_set(iid)
            self.tree.focus(iid)
            self.tree.see(iid)
            self._select()

    def _browse_symbol(self):
        path = filedialog.askopenfilename(title='Выберите точный SYM', filetypes=[('SYM', '*.sym')], parent=self)
        if path:
            self._pick_symbol(path)

    def _move_selected(self):
        mapping = self.draft.items()
        selected = [iid for iid in self.tree.selection() if iid in mapping]
        if not selected:
            return
        try:
            # Validate every selected material before even saving the first form.
            trial_groups, trial_meta = copy.deepcopy((self.draft.groups, self.draft.meta))
            project_model.move_positions(trial_groups, trial_meta, selected, self.target_var.get())
            if not self._save_form(move_target=False):
                return
            self.draft.move(selected, self.target_var.get())
            self.refresh_items()
        except ValueError as error:
            messagebox.showwarning('Перенос', str(error), parent=self)

    def _duplicates(self, action):
        if not self._selected or self._selected[0] != 'position' or not self._save_form():
            return
        try:
            chosen = self.draft.decide_duplicates(self._selected[1], action)
            self._selected = None
            self._form_snapshot = None
            self.refresh_items()
            self._reveal(chosen[0]['row_id'])
            if action == 'merge':
                self.path_entry.focus_set()
                self.summary_var.set('Позиции объединены только в окне правок. Выберите общий точный SYM, затем примените все изменения.')
        except ValueError as error:
            messagebox.showwarning('Повторы', str(error), parent=self)

    def _default_name(self):
        if not self._selected or self._selected[0] != 'group':
            return
        key = self._selected[1]
        info = dict(self.draft.meta['group_info'][key])
        if self.x_var.get().strip() or self.y_var.get().strip():
            try:
                x = project_model.positive_number(self.x_var.get())
                y = project_model.positive_number(self.y_var.get())
            except ValueError as error:
                messagebox.showwarning('Формат листа', str(error), parent=self)
                return
            info.update(sheet_x=x, sheet_y=y, sheet_size_found=True, sheet_size_status='found')
        info.update(tti=self.tti_var.get(), film=self.film_var.get())
        name = project_model.default_rns_name(self.draft.project_name, info)
        occupied = {ntpath.normcase(value) for other, value in self.draft.meta['rns_names'].items() if other != key}
        index, wanted = 2, name
        while ntpath.normcase(name) in occupied:
            name = ntpath.splitext(wanted)[0] + '-%d.rns' % index
            index += 1
        self.name_var.set(name)
        self._name_source_intent = ('auto', name)

    def _subgroup(self):
        if not self._selected or not self._save_form():
            return
        kind, key = self._selected
        source = key if kind == 'group' else self.draft.position(key)['group_key']
        info = self.draft.meta['group_info'][source]
        window = tk.Toplevel(self)
        window.title('Добавить формат в список изменений')
        window.transient(self)
        window.grab_set()
        x, y = tk.StringVar(master=window, value=info.get('sheet_x')), tk.StringVar(master=window, value=info.get('sheet_y'))
        tti, film = tk.BooleanVar(master=window, value=info.get('tti')), tk.BooleanVar(master=window, value=info.get('film'))
        for title, var in (('X листа, мм:', x), ('Y листа, мм:', y)):
            self._field(window, title, var)
        tk.Checkbutton(window, text='С ТТИ', variable=tti).pack(anchor='w')
        tk.Checkbutton(window, text='С плёнкой', variable=film).pack(anchor='w')
        def close():
            window.destroy()
            if self.winfo_exists():
                self.grab_set()
        def add():
            try:
                target = self.draft.subgroup(source, x.get(), y.get(), tti.get(), film.get())
                close()
                self.refresh_items()
                self._reveal('edit-group:' + self.draft.meta['group_info'][target]['group_id'])
            except ValueError as error:
                messagebox.showwarning('Подгруппа', str(error), parent=window)
        tk.Button(window, text='Добавить только в список изменений', command=add).pack(padx=10, pady=10)
        window.protocol('WM_DELETE_WINDOW', close)

    def _apply(self):
        if not self._save_form():
            return
        try:
            self.draft.validate()
        except ValueError as error:
            messagebox.showwarning('Изменения не применены', str(error), parent=self)
            return
        if self.owner._apply_project_draft(self.draft, self.epoch):
            self._committed = True
            self.destroy()

    def destroy(self):
        focus_after = getattr(self, '_focus_after', None)
        if focus_after is not None:
            self.after_cancel(focus_after)
            self._focus_after = None
        if self._filter_after is not None:
            self.after_cancel(self._filter_after)
            self._filter_after = None
        if getattr(self.owner, '_project_edit_dialog', None) is self:
            self.owner._project_edit_dialog = None
        previous = self._previous_grab
        tk.Toplevel.destroy(self)
        if previous is not None:
            try:
                if previous.winfo_exists():
                    previous.grab_set()
            except (tk.TclError, RuntimeError):
                pass
        if getattr(self.owner, '_project_recheck_pending', False) and not getattr(self.owner, '_catalog_closed', False):
            self.owner._project_recheck_pending = False
            self.owner.after_idle(self.owner._begin_first_tab_check)
        if not getattr(self.owner, '_catalog_closed', False):
            self.owner._schedule_project_save()
