import os
import ui_style
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import file_index
import sym_links
import sym_names

VISIBLE = [
    ('code', 'Код', 140),
    ('file_name', 'Имя файла', 240),
    ('path', 'Полный путь', 460),
    ('correct_name', 'Запомненное имя', 220),
    ('trust', 'Источник имени', 110),
]

ROW_PREFIX = 'r'


def row_iid(rec, index):
    return '%s%d' % (ROW_PREFIX, index)


def _path_key(path):
    return os.path.normcase(os.path.abspath(path)) if path else ''


def _manual_variants(entry):
    if not isinstance(entry, dict):
        return []
    raw = entry.get('variants')
    raw = raw if isinstance(raw, list) else [entry]
    output, seen = [], set()
    for variant in raw:
        if not isinstance(variant, dict) or variant.get('source') != 'manual' or variant.get('confirmed') is False:
            continue
        path = variant.get('server_path') or ''
        if not isinstance(path, str) or not path or os.path.splitext(path)[1].lower() != '.sym' or _path_key(path) in seen:
            continue
        seen.add(_path_key(path))
        output.append(dict(variant))
    return output


def catalog_state(rows, links=None, availability=None):
    """Pure catalog decoration; availability comes only from an explicit check."""
    by_path = {}
    for key, entry in (links or {}).items():
        variants = _manual_variants(entry)
        for variant in variants:
            by_path.setdefault(_path_key(variant['server_path']), []).append(
                (key, entry.get('excel_name') or key, len(variants)))
    table = []
    for source in rows:
        record = dict(source)
        pairs = by_path.get(_path_key(record.get('path')), [])
        state = (availability or {}).get(_path_key(record.get('path')), {})
        record['memory_pairs'] = [pair[0] for pair in pairs]
        record['excel_names'] = list(dict.fromkeys(pair[1] for pair in pairs))
        conflict = any(pair[2] > 1 for pair in pairs)
        record['has_conflict'] = conflict or state.get('available') is False
        if state.get('available') is False:
            label = 'Недоступен (проверено явно)'
        elif conflict:
            label = 'Несколько подтверждённых вариантов'
        elif pairs:
            label = 'Подтверждено' if state.get('available') else 'Подтверждено; путь ещё не проверен'
        else:
            label = 'Не подтверждено вручную'
        record['catalog_state'] = label
        table.append(record)
    return table


def check_catalog_path(path, probe=None):
    """Check exactly the user-selected path's metadata, never contents or folders."""
    from sym_resolution import resolve_symbol
    return resolve_symbol('', {}, preferred_path=path, probe=probe if probe is not None else os.stat, cache={})


class SymPanel(ttk.Frame):

    def __init__(self, master, cfg, catalog_getter=None, refresh_catalog=None,
                 folder_var=None, catalog_status_var=None, auto_update_var=None,
                 pending_getter=None, metadata_probe=None):
        ttk.Frame.__init__(self, master)
        self.cfg = cfg
        self._catalog_getter = (catalog_getter if catalog_getter is not None
                                else file_index.load_index)
        self._refresh_catalog_cb = refresh_catalog
        self.folder_var = (folder_var if folder_var is not None
                           else tk.StringVar(value=cfg.get('search_drive', '')))
        self._owns_catalog_status_var = catalog_status_var is None
        self.catalog_status_var = (catalog_status_var if catalog_status_var is not None
                                   else tk.StringVar(value='Единый каталог SYM'))
        self.auto_update_var = (auto_update_var if auto_update_var is not None
                               else tk.BooleanVar(value=cfg.get('sym_auto_update', True)))
        self.status_var = tk.StringVar(value='Память хранит только ручные подтверждения LR + извещение → точный SYM.')
        self._pending_getter = pending_getter
        self._probe_path = metadata_probe
        self._links_snapshot = {}
        self._availability = {}
        self._selection_paths = []
        self._sort_reverse = False
        self.filter_var = tk.StringVar(value='')
        self.only_conflicts_var = tk.BooleanVar(value=False)
        self.table = []
        self.issues = []
        self.build_widgets()
        self.filter_var.trace_add('write', lambda *args: self.fill_tree())
        self.refresh_catalog_view()

    def build_widgets(self):
        ui_style.heading(self, "Единый каталог SYM",
                         "Накопительный список файлов: общая база, память имён и связь с Excel.")
        top = tk.LabelFrame(self, text="1.  Общая папка для пополнения каталога",
                             font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=8, pady=8)
        top.pack(fill="x", padx=8, pady=(8, 4))

        row = tk.Frame(top)
        row.pack(fill="x")
        tk.Entry(row, textvariable=self.folder_var).pack(side="left", fill="x", expand=True)
        tk.Button(row, text="Обзор...", command=self.browse_folder).pack(side="left", padx=4)
        self.scan_btn = tk.Button(row, text="Добавить новые файлы", bg=ui_style.C_SUCCESS, fg="white",
                                  command=self.scan_folder)
        self.scan_btn.pack(side="left", padx=4)
        tk.Button(row, text="Обновить память имён", bg=ui_style.C_BG_ALT,
                  command=self.refresh_memory).pack(side="left", padx=4)
        tk.Button(row, text="Сохранить в Excel", bg=ui_style.C_BG_ALT,
                  command=self.export_table).pack(side="left", padx=4)
        tk.Button(row, text="Проверить список кодов...", bg=ui_style.C_PRIMARY, fg="white",
                  command=self.check_code_list).pack(side="left", padx=4)
        tk.Button(row, text="Связать с Excel", bg=ui_style.C_ACCENT, fg="white",
                  command=self.open_link_dialog).pack(side="left", padx=4)

        tk.Checkbutton(top, text="Автоматически добавлять новые файлы",
                       variable=self.auto_update_var).pack(anchor="w", pady=(5, 0))
        tk.Label(top, textvariable=self.catalog_status_var, anchor="w",
                 font=ui_style.FONT_BOLD, fg=ui_style.C_PRIMARY).pack(fill="x", pady=(5, 0))
        tk.Label(top, textvariable=self.status_var, anchor="w",
                 fg=ui_style.C_MUTED).pack(fill="x", pady=(3, 0))
        filters = tk.Frame(top)
        filters.pack(fill='x', pady=(5, 0))
        tk.Label(filters, text='Поиск: код / имя / путь / статус / извещение').pack(side='left')
        tk.Entry(filters, textvariable=self.filter_var, width=42).pack(side='left', padx=6, fill='x', expand=True)
        tk.Checkbutton(filters, text='Только конфликты', variable=self.only_conflicts_var,
                       command=self.fill_tree).pack(side='left')

        mid = tk.Frame(self, bg=ui_style.C_BG)
        mid.pack(fill="both", expand=True, padx=8, pady=4)

        left = tk.LabelFrame(mid, text="2.  Все файлы общего каталога",
                             font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=4, pady=6)
        left.pack(side="left", fill="both", expand=True)

        columns = [c[0] for c in VISIBLE]
        self.tree = ttk.Treeview(left, columns=columns, show="headings", height=18)
        for key, title, width in VISIBLE:
            self.tree.heading(key, text=title, command=lambda column=key: self.sort_catalog(column))
            self.tree.column(key, width=width, anchor="w")
        self.tree.tag_configure("bad", background="#FEE2E2")
        self.tree.tag_configure("mem", background="#DCFCE7")

        vsb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(left, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        left.rowconfigure(0, weight=1)
        left.columnconfigure(0, weight=1)
        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        right = tk.LabelFrame(mid, text="3.  Правильное имя и память",
                             font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=6, pady=6)
        right.pack(side="left", fill="y", padx=(6, 0))

        tk.Label(right, text="Код имени файла:").pack(anchor="w")
        self.cur_code_var = tk.StringVar(value="-")
        tk.Label(right, textvariable=self.cur_code_var, font=ui_style.FONT_TITLE,
                 fg=ui_style.TAG_ERROR).pack(anchor="w", pady=(0, 6))

        tk.Label(right, text="Как называется правильно:").pack(anchor="w")
        self.name_var = tk.StringVar()
        tk.Entry(right, textvariable=self.name_var, width=34).pack(anchor="w", pady=(0, 6))

        tk.Label(right, text="Примечание:").pack(anchor="w")
        self.note_var = tk.StringVar()
        tk.Entry(right, textvariable=self.note_var, width=34).pack(anchor="w", pady=(0, 6))

        tk.Label(right, text='LR из Excel (+ извещение):').pack(anchor='w')
        self.excel_name_var = tk.StringVar(value='')
        tk.Entry(right, textvariable=self.excel_name_var, width=34).pack(anchor='w', pady=(0, 5))
        self.current_state_var = tk.StringVar(value='Выберите файл')
        tk.Label(right, textvariable=self.current_state_var, wraplength=255,
                 fg=ui_style.C_MUTED).pack(anchor='w', pady=(0, 5))
        tk.Button(right, text='Подтвердить LR → выбранный SYM', bg=ui_style.C_SUCCESS, fg='white',
                  command=self.confirm_current).pack(fill='x', pady=2)
        tk.Button(right, text='Проверить выбранный путь', command=self.check_current).pack(fill='x', pady=2)
        tk.Button(right, text='Открыть папку выбранного файла', command=self.open_current_folder).pack(fill='x', pady=2)
        tk.Button(right, text="Запомнить описание имени", bg=ui_style.C_BG_ALT,
                  command=self.save_name).pack(fill="x", pady=2)
        tk.Button(right, text="Забыть описание / алиас / связь LR", bg=ui_style.C_BG_ALT,
                  command=self.forget_current).pack(fill="x", pady=2)
        tk.Button(right, text="Найти по коду...", bg=ui_style.C_BG_ALT,
                  command=self.find_by_code).pack(fill="x", pady=2)

        tk.Label(right, text="Сохранённых имён:", font=ui_style.FONT_BOLD).pack(anchor="w", pady=(10, 0))
        self.mem_count_var = tk.StringVar(value="0")
        tk.Label(right, textvariable=self.mem_count_var, fg=ui_style.C_SUCCESS).pack(anchor="w")

        bottom = tk.LabelFrame(self, text="Конфликты — только требующие решения",
                             font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=6, pady=4)
        bottom.pack(fill="x", padx=8, pady=(4, 8))
        self.conflict_summary_var = tk.StringVar(value='')
        tk.Label(bottom, textvariable=self.conflict_summary_var, anchor='w',
                 fg=ui_style.C_MUTED).pack(fill='x')
        self.issue_tree = ttk.Treeview(bottom, columns=("kind", "code", "text", "fix"),
                                       show="headings", height=3)
        for key, title, width in (("kind", "Что не так", 190), ("code", "Код", 150),
                                  ("text", "Описание", 430), ("fix", "Похоже на", 160)):
            self.issue_tree.heading(key, text=title)
            self.issue_tree.column(key, width=width, anchor="w")
        ivsb = ttk.Scrollbar(bottom, orient="vertical", command=self.issue_tree.yview)
        self.issue_tree.configure(yscrollcommand=ivsb.set)
        self.issue_tree.pack(side="left", fill="both", expand=True)
        ivsb.pack(side="right", fill="y")
        self.issue_tree.bind("<Double-1>", self.on_issue_click)

    def browse_folder(self):
        path = filedialog.askdirectory(title="Общая папка с SYM-файлами",
                                       initialdir=self.folder_var.get() or None)
        if path:
            self.folder_var.set(path)
            self.cfg['search_drive'] = path

    def scan_folder(self):
        # The owning app controls the shared scan, stop button and progress.
        if self._refresh_catalog_cb is not None:
            return self._refresh_catalog_cb()
        # Standalone use only reloads the same saved index, never SYM contents.
        return self.refresh_catalog_view()

    def _selected_paths(self):
        paths = []
        for iid in self.tree.selection():
            rec = self.record_by_iid(iid)
            if rec and rec.get('path'):
                paths.append(rec['path'])
        return paths

    def refresh_catalog_view(self):
        """Rebuild the flat view from the shared index without reading any SYM."""
        selected_paths = self._selected_paths()
        try:
            rows = file_index.catalog_rows(self._catalog_getter() or {})
            links = sym_links.load_links()
            table = catalog_state(sym_names.build_table(rows), links, self._availability)
            issues = sym_names.audit(table, links=links, availability=self._availability)
        except Exception as e:
            self.status_var.set("Не удалось показать каталог: %s" % e)
            messagebox.showerror("Каталог SYM", str(e))
            return False
        self.table = table
        self._links_snapshot = links
        self.issues = issues
        self.fill_tree(selected_paths)
        self.fill_issues()
        self.update_mem_count()
        if self._owns_catalog_status_var:
            self.catalog_status_var.set("Файлов в едином каталоге: %d | замечаний: %d" % (
                len(self.table), len(self.issues)))
        return True

    def sort_catalog(self, column):
        selected = self._selected_paths()
        self._sort_reverse = not self._sort_reverse
        self.table.sort(key=lambda record: str(record.get(column) or '').casefold(), reverse=self._sort_reverse)
        self.fill_tree(selected)

    def fill_tree(self, selected_paths=None):
        if selected_paths is None:
            selected_paths = self._selected_paths() or self._selection_paths
        if selected_paths:
            self._selection_paths = list(selected_paths)
        selected = {_path_key(path) for path in selected_paths}
        for item in self.tree.get_children():
            self.tree.delete(item)
        bad_codes, bad_paths, bad_pairs, bad_memory_keys = set(), set(), set(), set()
        for issue in self.issues:
            if issue.get('severity', 'warning') == 'info':
                continue
            if issue.get('path'):
                bad_paths.add(_path_key(issue['path']))
            elif issue.get('memory_key'):
                bad_memory_keys.add(issue['memory_key'])
            elif issue.get('notice'):
                bad_pairs.add((issue.get('code'), issue['notice']))
            else:
                bad_codes.add(issue.get('code'))
        terms = self.filter_var.get().casefold().split()
        restored = []
        for index, rec in enumerate(self.table):
            searchable = ' '.join(str(rec.get(key) or '') for key in
                                  ('code', 'notice', 'file_name', 'path', 'correct_name', 'trust', 'catalog_state'))
            searchable += ' ' + ' '.join(rec.get('excel_names') or [])
            if any(term not in searchable.casefold() for term in terms):
                continue
            is_bad = (bool(rec.get('has_conflict')) or rec['code'] in bad_codes
                      or _path_key(rec.get('path')) in bad_paths
                      or (rec['code'], rec.get('notice', '')) in bad_pairs
                      or rec.get('memory_key') in bad_memory_keys
                      or bool(bad_memory_keys.intersection(rec.get('memory_pairs') or [])))
            if self.only_conflicts_var.get() and not is_bad:
                continue
            values = [rec.get(key, '') if rec.get(key) is not None else ''
                      for key, title, width in VISIBLE]
            tags = ()
            if is_bad:
                tags = ("bad",)
            elif rec.get('correct_name') or rec.get('memory_pairs'):
                tags = ("mem",)
            iid = row_iid(rec, index)
            self.tree.insert("", "end", iid=iid, values=values, tags=tags)
            if _path_key(rec.get('path')) in selected:
                restored.append(iid)
        if restored:
            self.tree.selection_set(restored)
            self.tree.focus(restored[0])
            self.tree.see(restored[0])
            self.on_select()
        elif selected_paths:
            self.cur_code_var.set('-')
            self.name_var.set('')
            self.note_var.set('')
            self.current_state_var.set('Выбор скрыт фильтром или отсутствует в каталоге')

    def fill_issues(self):
        for item in self.issue_tree.get_children():
            self.issue_tree.delete(item)
        warnings = 0
        for idx, issue in enumerate(self.issues):
            if issue.get('severity', 'warning') == 'info':
                continue
            warnings += 1
            code = issue['code'] + (' (' + issue['notice'] + ')' if issue.get('notice') else '')
            self.issue_tree.insert('', 'end', iid=str(idx), values=(
                issue['kind'], code, issue['text'], ', '.join(issue['suggestions']) or '-'))
        repeats = sum(issue['kind'] == 'дубликат' for issue in self.issues)
        confirmed = sum(bool(record.get('memory_pairs')) for record in self.table)
        self.conflict_summary_var.set('Конфликтов: %d | файлов с ручной связью: %d | без подтверждения: %d | повторов кода: %d (не ошибка)' % (
            warnings, confirmed, len(self.table) - confirmed, repeats))

    def record_by_iid(self, iid):
        try:
            index = int(str(iid)[len(ROW_PREFIX):])
        except Exception:
            return None
        if 0 <= index < len(self.table):
            return self.table[index]
        return None

    def iid_by_code(self, code):
        for index, rec in enumerate(self.table):
            if rec['code'] == code:
                return row_iid(rec, index)
        return None

    def current_record(self):
        sel = self.tree.selection()
        if not sel:
            return None
        return self.record_by_iid(sel[0])

    def on_select(self, event=None):
        rec = self.current_record()
        if not rec:
            return
        self.cur_code_var.set(rec['code'])
        self.name_var.set(rec.get('correct_name') or rec.get('stem') or '')
        entry = sym_names.get_entry(rec.get('memory_key') or rec['code']) or {}
        self.note_var.set(entry.get('note', ''))
        names = rec.get('excel_names') or []
        self.excel_name_var.set(names[0] if len(names) == 1 else (rec.get('stem') or '') if not names else '')
        self.current_state_var.set(rec.get('catalog_state') or 'Не проверено')
        self._selection_paths = [rec['path']] if rec.get('path') else []

    def check_current(self):
        rec = self.current_record()
        if not rec or not rec.get('path') or len(self.tree.selection()) != 1:
            messagebox.showinfo('Путь', 'Выберите ровно один файл каталога для проверки точного пути.')
            return False
        result = check_catalog_path(rec['path'], self._probe_path)
        candidate = next((item for item in result['candidates'] if _path_key(item['path']) == _path_key(rec['path'])), {})
        self._availability[_path_key(rec['path'])] = {
            'available': result['status'] == 'available', 'error': candidate.get('error') or result['message']}
        self.refresh_catalog_view()
        self.status_var.set(result['label'] + ': ' + rec['path'])
        if result['status'] != 'available':
            messagebox.showwarning('Выбранный путь недоступен', result['message'])
            return False
        return True

    def confirm_current(self):
        rec = self.current_record()
        original = self.excel_name_var.get().strip()
        if not rec or not original or len(self.tree.selection()) != 1:
            messagebox.showwarning('Подтверждение', 'Выберите ровно один SYM и укажите точный LR из Excel с извещением.')
            return False
        # Keep the edited LR: refresh after metadata checking must not replace it.
        if not self.check_current():
            return False
        saved = sym_links.remember(original, rec.get('stem') or rec['code'],
                                   server_path=rec['path'], source=sym_links.SOURCE_MANUAL)
        if not saved or _path_key(saved.get('server_path')) != _path_key(rec['path']):
            messagebox.showerror('Память не сохранена', 'Ручная связь не записана. Прежняя память сохранена.')
            return False
        self.refresh_catalog_view()
        self.status_var.set('Подтверждено: %s → %s%s' % (
            original, rec['path'], ' (несколько вариантов; для строки нужен точный выбор)' if saved.get('ambiguous') else ''))
        return True

    def open_current_folder(self):
        rec = self.current_record()
        if not rec or not rec.get('path'):
            return False
        try:
            os.startfile(os.path.dirname(rec['path']))
            return True
        except Exception as error:
            messagebox.showerror('Папка', 'Не удалось открыть папку: %s' % error)
            return False

    def save_name(self):
        rec = self.current_record()
        if not rec:
            messagebox.showinfo("Имя", "Сначала выберите деталь в таблице.")
            return
        name = self.name_var.get().strip()
        if not name:
            messagebox.showwarning("Имя", "Введите правильное имя.")
            return
        key = rec.get('memory_key') or rec['code']
        sym_names.remember_name(key, name, source=sym_names.TRUST_MANUAL,
                                note=self.note_var.get().strip())
        stored = sym_names.get_entry(key) or {}
        if stored.get('correct_name') != name:
            messagebox.showerror('Имя не сохранено', 'Описание не записано в постоянную память.')
            return False
        self.refresh_memory()
        self.status_var.set('Запомнено описание: %s → %s (не подтверждение пути)' % (key, name))
        return True

    def save_alias(self):
        rec = self.current_record()
        if not rec:
            messagebox.showinfo("Код", "Сначала выберите деталь в таблице.")
            return
        answer = self.name_var.get().strip()
        if not answer:
            messagebox.showwarning("Код", "Укажите правильный код в поле имени.")
            return
        right = sym_names.canon_code(answer)
        if right == rec['code']:
            messagebox.showinfo("Код", "Код совпадает, заменять не нужно.")
            return
        if right not in [r['code'] for r in self.table]:
            proceed = messagebox.askyesno(
                "Код", "Кода %s нет в общем каталоге. Всё равно запомнить?" % right)
            if not proceed:
                return
        if rec.get('notice'):
            messagebox.showwarning('Извещение', 'LR с извещением связывайте с точным SYM, не с общим алиасом кода.')
            return False
        if not sym_names.remember_alias(rec['code'], right):
            messagebox.showerror('Алиас не сохранён', 'Не удалось записать алиас.')
            return False
        saved = sym_names.remember_name(rec['code'], right, source=sym_names.TRUST_MANUAL,
                                        note=self.note_var.get().strip() or 'ошибочный код файла')
        if not saved:
            messagebox.showerror('Имя не сохранено', 'Алиас записан, но описание имени не сохранено.')
            return False
        messagebox.showinfo('Код', 'Запомнено описание алиаса, не подтверждение SYM-пути.')
        self.refresh_memory()
        return True

    def forget_current(self):
        rec = self.current_record()
        if not rec or len(self.tree.selection()) != 1:
            messagebox.showwarning('Память', 'Выберите ровно один файл и точный LR с извещением.')
            return False
        original = self.excel_name_var.get().strip()
        if not original and len(rec.get('excel_names') or []) > 1:
            messagebox.showwarning('Память', 'Укажите конкретный LR + извещение: у файла несколько связей.')
            return False
        original = original or rec.get('stem') or rec['code']
        if not messagebox.askyesno('Забыть память', 'Удалить описание, алиас и ВСЕ подтверждённые варианты только для %s? Файлы SYM не изменяются.' % original):
            return False
        forget_all = getattr(sym_names, 'forget_record', None)
        if callable(forget_all):
            saved = forget_all(original)
        else:
            # Compatibility with embedders exposing the old, separate API.
            saved = sym_names.forget_name(original) is not False
            saved = sym_names.forget_alias(original) is not False and saved
            if sym_links.lookup(original):
                saved = bool(sym_links.forget(original)) and saved
        if not saved:
            messagebox.showerror('Память не удалена', 'Ошибка сохранения: прежняя память сохранена.')
            return False
        self.refresh_memory()
        self.status_var.set('Забыты описание / алиас / связи: ' + original)
        return True

    def refresh_memory(self):
        return self.refresh_catalog_view()

    def update_mem_count(self):
        self.mem_count_var.set(str(len(sym_names.load_entries())))

    def on_issue_click(self, event=None):
        sel = self.issue_tree.selection()
        if not sel:
            return
        try:
            issue = self.issues[int(sel[0])]
        except Exception:
            return
        if issue.get('memory_key'):
            entry = self._links_snapshot.get(issue['memory_key']) or {}
            original = entry.get('excel_name') or issue['code'] + (' (' + issue['notice'] + ')' if issue.get('notice') else '')
            return self.open_link_dialog([original])
        matches = [index for index, record in enumerate(self.table)
                   if (_path_key(record.get('path')) == _path_key(issue.get('path')) if issue.get('path') else record['code'] == issue['code'])]
        if len(matches) != 1:
            self.only_conflicts_var.set(True)
            self.fill_tree()
            self.status_var.set('Несколько путей: выберите точный файл, автоматического первого выбора нет.')
            return None
        iid = row_iid(self.table[matches[0]], matches[0])
        self.filter_var.set('')
        self.only_conflicts_var.set(False)
        self.fill_tree()
        self.tree.selection_set(iid)
        self.tree.see(iid)
        self.on_select()

    def find_by_code(self):
        from tkinter import simpledialog
        query = simpledialog.askstring("Найти", "Введите код из заказа или файла:", parent=self)
        if not query:
            return
        found = sym_names.find_code(query, self.table)
        if not found:
            messagebox.showinfo("Найти", "Код %s не найден даже приблизительно." % query)
            return
        # A code may occur in different folders or revisions. Preserve the exact
        # record returned by the notice-aware search, never select the first code.
        found_path = _path_key(found.get('path'))
        matches = [(index, record) for index, record in enumerate(self.table)
                   if record is found or (found_path and _path_key(record.get('path')) == found_path)]
        if len(matches) != 1:
            messagebox.showwarning('Найти', 'Не удалось однозначно выбрать найденный файл. Выберите точный путь в каталоге.')
            return False
        index, record = matches[0]
        self.only_conflicts_var.set(False)
        self.filter_var.set('')
        self.fill_tree()
        iid = row_iid(record, index)
        self.tree.selection_set(iid)
        self.tree.focus(iid)
        self.tree.see(iid)
        self.on_select()
        self.status_var.set("Найдено: %s -> %s" % (
            query, record.get('correct_name') or record.get('stem') or record['code']))
        return True

    def export_table(self):
        if not self.table:
            messagebox.showinfo("Excel", "Общий каталог SYM пуст. Добавьте файлы в базу.")
            return
        path = filedialog.asksaveasfilename(
            title="Сохранить базу SYM", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="База SYM.xlsx")
        if not path:
            return
        try:
            self._write_xlsx(path)
        except Exception as e:
            messagebox.showerror("Excel", "Не удалось сохранить: %s" % e)
            return
        messagebox.showinfo("Excel", "Сохранено:\n%s" % path)

    def check_code_list(self):
        from tkinter import simpledialog
        if not self.table:
            messagebox.showinfo("Проверка", "Общий каталог SYM пуст. Добавьте файлы в базу.")
            return
        text = simpledialog.askstring(
            "Проверка списка",
            "Вставьте коды (по одному в строке) — например из заказа или из ненайденные.txt:",
            parent=self)
        if not text:
            return
        lines = [ln.strip() for ln in text.replace("\r", "\n").split("\n") if ln.strip()]
        report = []
        ok = 0
        typo = 0
        missing = 0
        for line in lines:
            info = sym_names.explain_missing(line, self.table)
            if info['kind'] == 'найден':
                ok += 1
                continue
            if info['details']:
                typo += 1
                report.append("ПОХОЖЕ | %s | %s | %s" % (
                    line, info['reason'],
                    '; '.join(d['code'] for d in info['details'][:3])))
            else:
                missing += 1
                report.append("НЕТ    | %s | похожих кодов нет" % line)
        summary = "Всего: %d | на месте: %d | с опечаткой: %d | отсутствуют: %d" % (
            len(lines), ok, typo, missing)
        folder = os.path.dirname(sym_names.NAMES_FILE) or '.'
        path = os.path.join(folder, 'проверка_кодов.txt')
        try:
            with open(path, 'w', encoding='utf-8') as f:
                f.write(summary + "\n\n")
                for row in report:
                    f.write(row + "\n")
        except Exception as e:
            messagebox.showerror("Проверка", "Не удалось записать отчёт: %s" % e)
            return
        messagebox.showinfo("Проверка", "%s\n\nОтчет: %s" % (summary, path))

    def _write_xlsx(self, path):
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "SYM"
        headers = [title for key, title, width in VISIBLE]
        ws.append(headers)
        for rec in self.table:
            ws.append([rec.get(key, '') if rec.get(key) is not None else ''
                       for key, title, width in VISIBLE])
        ws2 = wb.create_sheet("Замечания")
        ws2.append(["Что не так", "Код", "Описание", "Похоже на"])
        for issue in self.issues:
            ws2.append([issue['kind'], issue['code'], issue['text'],
                        ', '.join(issue['suggestions'])])
        wb.save(path)

    def open_link_dialog(self, pending=None):
        if not self.refresh_catalog_view():
            return None
        if pending is None:
            if callable(self._pending_getter):
                try:
                    pending = self._pending_getter() or []
                except Exception as error:
                    messagebox.showerror('Перечень Excel', 'Не удалось получить актуальный перечень: %s' % error)
                    return None
            else:
                pending = getattr(self, 'pending_links', None) or []
        return LinkDialog(self, self.table, pending)


class LinkDialog(tk.Toplevel):

    def __init__(self, owner, table, pending):
        tk.Toplevel.__init__(self, owner)
        self.title("Связать названия из Excel с файлами на сервере")
        self.geometry("1280x620")
        self.owner = owner
        self.table = table
        self.pending = list(pending)
        self.server_names = [r.get('stem') or '' for r in table if r.get('stem')]
        self.links = sym_links.load_links()
        self.build()

    def build(self):
        tk.Label(self, text="Слева — как названо в Excel. Справа — выберите реальное имя файла на сервере.",
                 anchor="w", font=ui_style.FONT_BOLD).pack(fill="x", padx=10, pady=(8, 2))

        self.info_var = tk.StringVar(value=self._info_text())
        tk.Label(self, textvariable=self.info_var, anchor="w", fg=ui_style.C_PRIMARY).pack(fill="x", padx=10)

        mid = tk.Frame(self)
        mid.pack(fill="both", expand=True, padx=10, pady=6)

        left = tk.LabelFrame(mid, text="Названия из Excel",
                           font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=4, pady=4)
        left.pack(side="left", fill="both", expand=True)
        self.pending_tree = ttk.Treeview(left, columns=("excel", "state", "server"),
                                         show="headings", height=18)
        for key, title, width in (("excel", "Имя в Excel", 230), ("state", "Связь", 110),
                                  ("server", "Имя на сервере", 230)):
            self.pending_tree.heading(key, text=title)
            self.pending_tree.column(key, width=width, anchor="w")
        self.pending_tree.tag_configure("none", background="#FEE2E2")
        self.pending_tree.tag_configure("ok", background="#DCFCE7")
        psb = ttk.Scrollbar(left, orient="vertical", command=self.pending_tree.yview)
        self.pending_tree.configure(yscrollcommand=psb.set)
        self.pending_tree.pack(side="left", fill="both", expand=True)
        psb.pack(side="right", fill="y")
        self.pending_tree.bind("<<TreeviewSelect>>", self.on_pick_excel)

        right = tk.LabelFrame(mid, text="Файлы на сервере",
                           font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=4, pady=4)
        right.pack(side="left", fill="both", expand=True, padx=(6, 0))
        self.server_tree = ttk.Treeview(right, columns=("name", "path"),
                                        show="headings", height=18)
        for key, title, width in (("name", "Имя файла", 260),
                                  ("path", "Полный путь", 380)):
            self.server_tree.heading(key, text=title)
            self.server_tree.column(key, width=width, anchor="w")
        ssb = ttk.Scrollbar(right, orient="vertical", command=self.server_tree.yview)
        shsb = ttk.Scrollbar(right, orient="horizontal", command=self.server_tree.xview)
        self.server_tree.configure(yscrollcommand=ssb.set, xscrollcommand=shsb.set)
        shsb.pack(side="bottom", fill="x")
        ssb.pack(side="right", fill="y")
        self.server_tree.pack(side="left", fill="both", expand=True)
        self.server_tree.bind("<Double-1>", self.on_pick_server)

        bottom = tk.Frame(self)
        bottom.pack(fill="x", padx=10, pady=(0, 10))
        tk.Label(bottom, text="Поиск:").pack(side="left")
        self.filter_var = tk.StringVar()
        self.filter_var.trace_add('write', lambda *a: self.fill_server_tree())
        tk.Entry(bottom, textvariable=self.filter_var, width=34).pack(side="left", padx=4)
        tk.Button(bottom, text="Связать двойным кликом по файлу справа",
                  state="disabled").pack(side="left", padx=6)
        tk.Button(bottom, text='Забыть выбранный вариант', command=lambda: self.forget(variant_only=True)).pack(side='right', padx=4)
        tk.Button(bottom, text='Забыть все связи этого LR', command=self.forget).pack(side='right', padx=4)
        tk.Button(bottom, text="Закрыть", command=self.destroy).pack(side="right", padx=4)

        self.fill_pending_tree()
        self.fill_server_tree()

    def _lookup(self, name):
        make_key = getattr(sym_links, 'make_key', None)
        if callable(make_key):
            variants_lookup = getattr(sym_links, 'lookup_variants', None)
            entry = self.links.get(make_key(name))
            if callable(variants_lookup):
                variants = variants_lookup(name, links=self.links)
                if variants:
                    return {'variants': variants, 'source': 'manual'}
            return entry
        return self.links.get(name)

    def _info_text(self):
        unresolved = sum(len(_manual_variants(self._lookup(name))) != 1 for name in self.pending)
        return 'Пар в памяти: %d | без единственного подтверждения в перечне: %d. Несколько вариантов требуют выбора строки.' % (
            len(self.links), unresolved)

    def fill_pending_tree(self):
        for item in self.pending_tree.get_children():
            self.pending_tree.delete(item)
        for idx, name in enumerate(self.pending):
            variants = _manual_variants(self._lookup(name))
            if len(variants) == 1:
                server, state, tag = variants[0].get('server_name', ''), 'ПОДТВЕРЖДЕНО', 'ok'
            elif len(variants) > 1:
                server = '; '.join(variant.get('server_name', '') for variant in variants)
                state, tag = 'НЕСКОЛЬКО ВАРИАНТОВ', 'none'
            else:
                server, state, tag = '', 'НЕТ ПОДТВЕРЖДЕНИЯ', 'none'
            self.pending_tree.insert('', 'end', iid=str(idx), values=(name, state, server), tags=(tag,))
        self.info_var.set(self._info_text())

    def fill_server_tree(self):
        query = (self.filter_var.get() or '').strip().lower()
        for item in self.server_tree.get_children():
            self.server_tree.delete(item)
        for idx, rec in enumerate(self.table):
            stem = rec.get('stem') or ''
            searchable = ' '.join(str(rec.get(key) or '') for key in
                                  ('stem', 'file_name', 'path', 'code', 'notice', 'catalog_state')).casefold()
            if query and query not in searchable:
                continue
            self.server_tree.insert("", "end", iid='s%d' % idx,
                                    values=(stem, rec.get('path', '')))

    def current_excel_name(self):
        sel = self.pending_tree.selection()
        if not sel:
            return None
        try:
            return self.pending[int(sel[0])]
        except Exception:
            return None

    def on_pick_excel(self, event=None):
        name = self.current_excel_name()
        if not name:
            return
        self.filter_var.set('')
        self.server_tree.selection_set(())
        variants = _manual_variants(self._lookup(name))
        if len(variants) != 1:
            self.info_var.set(self._info_text())
            return
        # Select by exact path, never by the first identical filename.
        path = variants[0]['server_path']
        for iid in self.server_tree.get_children():
            values = self.server_tree.item(iid, 'values')
            if len(values) > 1 and _path_key(values[1]) == _path_key(path):
                self.server_tree.selection_set(iid)
                self.server_tree.see(iid)
                break

    def best_guess(self, excel_name):
        codes = [r.get('stem', '') for r in self.table]
        found = sym_names.find_code(excel_name, self.table)
        if found:
            return found.get('stem')
        guess = sym_names.suggest(excel_name, codes, limit=1)
        return guess[0][1] if guess else None

    def on_pick_server(self, event=None):
        name = self.current_excel_name()
        pending_selection = self.pending_tree.selection()
        selected = self.server_tree.selection()
        if not name or len(pending_selection) != 1 or len(selected) != 1:
            return False
        index = int(pending_selection[0])
        values = self.server_tree.item(selected[0], 'values')
        if len(values) < 2:
            return False
        server_name, path = values[0], values[1]
        result = check_catalog_path(path, getattr(self.owner, '_probe_path', None))
        if result['status'] != 'available':
            messagebox.showwarning('Связь не подтверждена', result['message'])
            return False
        saved = sym_links.remember(name, server_name, server_path=path, source=sym_links.SOURCE_MANUAL)
        if not saved or _path_key(saved.get('server_path')) != _path_key(path):
            messagebox.showerror('Память не сохранена', 'Связь не записана; прежняя память сохранена.')
            return False
        self.links = sym_links.load_links()
        self.fill_pending_tree()
        self.owner.refresh_memory()
        if index is not None:
            self.pending_tree.selection_set(str(index))
            next_index = index + 1
            while next_index < len(self.pending) and len(_manual_variants(self._lookup(self.pending[next_index]))) == 1:
                next_index += 1
            if next_index < len(self.pending):
                self.pending_tree.selection_set(str(next_index))
                self.pending_tree.see(str(next_index))
                self.on_pick_excel()
        return True

    def forget(self, variant_only=False):
        name = self.current_excel_name()
        if not name or len(self.pending_tree.selection()) != 1:
            messagebox.showwarning('Забыть связь', 'Выберите ровно один LR с извещением слева.')
            return False
        path = ''
        if variant_only:
            selected = self.server_tree.selection()
            if len(selected) != 1:
                messagebox.showwarning('Забыть вариант', 'Выберите точный путь справа.')
                return False
            values = self.server_tree.item(selected[0], 'values')
            path = values[1] if len(values) > 1 else ''
        if not messagebox.askyesno('Забыть связь', 'Удалить %s для %s? Файлы SYM и описания имён не изменяются.' % (
                'выбранный путь' if variant_only else 'все варианты связи', name)):
            return False
        saved = sym_links.forget(name, server_path=path) if variant_only else sym_links.forget(name)
        if not saved:
            messagebox.showerror('Связь не удалена', 'Запись отсутствует либо не удалось сохранить удаление.')
            return False
        self.links = sym_links.load_links()
        self.fill_pending_tree()
        self.owner.refresh_memory()
        return True
