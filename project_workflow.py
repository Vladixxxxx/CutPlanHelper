"""Full-project first tab; Tk state is owned by the main thread only."""
import copy
import hashlib
import logging
import ntpath
import os
import re
import shutil
import threading
import uuid
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

import excel_parser
import file_index
import lr_duplicates
import project_excel
import project_model
import project_paths
import quantity_validation
import rns_generator
import rns_logic
import rns_release
import sym_links
import sym_parser
import sym_resolution
import ui_style
from rns_name_editor import RnsNameCell
from tree_sync import sync_tree
from ui_safe import ui_call

ARROWS = {1: '←', 2: '↑', 3: '← ↑', 5: '← →', 6: '↑ ↓', 7: '← ↑ → ↓', 8: '○'}


def _num(value):
    try:
        return format(float(value), '.2f').rstrip('0').rstrip('.')
    except (ValueError, TypeError):
        return '—'


def _fingerprint(path):
    digest = hashlib.sha256()
    with open(path, 'rb') as source:
        for chunk in iter(lambda: source.read(1024 * 1024), b''):
            digest.update(chunk)
    return digest.hexdigest()


class ProjectWorkflow:
    def _init_first_tab_state(self):
        super(ProjectWorkflow, self)._init_first_tab_state()
        self._project_workflow = True
        self.project_edit_var = tk.BooleanVar(value=False)
        self.project_root_info = tk.StringVar(value='Папка проекта ещё не выбрана')
        self.project_save_info = tk.StringVar(value='Рабочий Excel сохраняется автоматически после загрузки и применения правок.')
        self._project_save_after = None
        self._project_source_fingerprint = ''
        self._project_saved_signature = None
        self._project_saved_path = ''
        self._project_batch_running = False
        self._project_batch_stop = threading.Event()
        self._project_group_iids = {}
        self._project_rns_cells = {}
        self._project_name_layout_after = None
        self.project_legend_var = tk.StringVar(value='')
        self.project_name_hint_var = tk.StringVar(value='Выберите лист: справа появится легенда его имени.')
        self._project_drag = None
        self._project_loading = False
        self._project_dirty = False
        self._project_data_revision = 0
        self._project_default_base = os.path.abspath(self.cfg['base_copy_dir'])
        self._project_committed_root = (project_paths.saved_project_root(self.cfg, self.search_drive.get().strip())
                                        or os.path.abspath(os.path.join(self._project_default_base, self.cfg['project_name'])))
        self._project_batch_messages = []
        self._project_tree_cache = {}
        self._project_attribute_cache = {}
        self._project_check_previous = {}
        self._project_active_check_rows = set()
        self._project_edit_dialog = None
        self._project_recheck_pending = False

    def _ensure_first_tab_ids(self):
        used = set()
        for item in self._first_tab_items():
            if not item.get('row_id') or item['row_id'] in used:
                item['row_id'] = 'p-' + uuid.uuid4().hex
            used.add(item['row_id'])
            item.setdefault('excel_name', item.get('part_name') or '')
        self._first_tab_table_map = {item['row_id']: item for item in self._first_tab_items()}

    def _project_root(self):
        root = getattr(self, '_project_committed_root', '')
        if not root:
            root = os.path.join(self.base_copy_dir.get().strip(), self.project_name.get().strip())
        return project_paths.validate_root(root, self.search_drive.get().strip())

    def _project_storage_root(self):
        """Every project output shares the committed root, even before mkdir."""
        return self._project_root()

    def _project_context(self):
        try:
            root = getattr(self, '_project_storage_root', self._project_root)()
        except ValueError:
            root = ''
        context = project_model.project_snapshot(root, self.fixed_excel_path, self.last_excel_path,
                                                  self._first_tab_input_launch or '', self.grouped_parts, self.excel_meta)
        context['data_revision'] = self._project_data_revision
        signature = getattr(self, '_project_saved_signature', None)
        saved_path = getattr(self, '_project_saved_path', '')
        if (not saved_path or not self.fixed_excel_path or
                ntpath.normcase(os.path.abspath(saved_path)) != ntpath.normcase(os.path.abspath(self.fixed_excel_path))):
            signature = None
        context['fixed_excel_signature'] = copy.deepcopy(signature)
        context['project_dirty'] = bool(self._project_dirty)
        # Compatibility aliases are derived from the same last-known state.
        context['fixed_excel_fingerprint'] = (signature or {}).get('sha256', '')
        context['unsaved_changes'] = context['project_dirty']
        return context

    def _clear_project_check_result(self):
        self.last_check_result = None
        self._active_check_request = None
        reset = getattr(self, '_reset_check_result', None)
        if reset is not None:
            reset('Перечень/папка проекта изменились; выполните сверку повторно.')
        button = getattr(self, 'btn_run_check', None)
        if button is not None:
            button.config(text='ВЫПОЛНИТЬ ПРОВЕРКУ', state='normal')

    def _notify_project_context(self):
        if getattr(self, '_project_loading', False):
            return
        try:
            root = getattr(self, '_project_storage_root', self._project_root)()
            self.project_root_info.set('Проект: ' + root)
            if self.check_folder.get() != root:
                self.check_folder.set(root)
            # The launch folder owns RNS, working Excel and verification alike.
            if self.target_rns_dir.get().strip() != root:
                self.target_rns_dir.set(root)
        except ValueError as error:
            self.project_root_info.set(str(error))
            return
        panel = getattr(self, 'pdf_panel', None)
        if panel is not None:
            panel.set_project_context(self._project_context())

    def create_main_tab(self, parent):
        ui_style.heading(parent, 'Перечень и раскрой — весь проект',
                          'Excel из любой папки → zapusk № запуска → проверка → рабочий Excel и RNS в одной папке.')
        top = tk.Frame(parent)
        top.pack(fill='x', padx=8, pady=4)
        tk.Button(top, text='ЗАГРУЗИТЬ EXCEL', command=self.load_from_excel,
                  bg=ui_style.C_PRIMARY, fg='white').pack(side='left')
        tk.Button(top, text='Открыть проект...', command=self.open_project_folder).pack(side='left', padx=4)
        tk.Button(top, text='Очистить перечень', command=self.clear_all_data).pack(side='left', padx=4)
        tk.Label(top, textvariable=self.total_parts_var, font=ui_style.FONT_BOLD).pack(side='left', padx=12)
        tk.Label(parent, textvariable=self.first_tab_file_var, anchor='w').pack(fill='x', padx=8)
        tk.Label(parent, textvariable=self.project_root_info, anchor='w').pack(fill='x', padx=8)
        split = tk.PanedWindow(parent, orient='horizontal', sashwidth=6)
        split.pack(fill='both', expand=True, padx=8, pady=6)
        left, sidebar = tk.Frame(split), tk.Frame(split, padx=6)
        split.add(left, minsize=750, stretch='always')
        split.add(sidebar, minsize=310, width=350)
        footer = tk.Frame(sidebar)
        footer.pack(side='bottom', fill='x')
        scroll_shell = tk.Frame(sidebar)
        scroll_shell.pack(fill='both', expand=True)
        right = ui_style.scroll_area(scroll_shell)
        options = tk.Frame(left)
        options.pack(fill='x')
        tk.Checkbutton(options, text='Только проблемные', variable=self.only_problems_var,
                       command=self.refresh_tree).pack(side='left')
        self.btn_edit = tk.Button(options, text='Редактировать в отдельном окне...',
                                  command=self.open_project_editor, bg=ui_style.C_PRIMARY, fg='white')
        self.btn_edit.pack(side='left', padx=8)
        tk.Button(options, text='Развернуть всё', command=lambda: self._expand_project(True)).pack(side='right')
        tk.Button(options, text='Свернуть', command=lambda: self._expand_project(False)).pack(side='right', padx=4)
        area = tk.Frame(left)
        area.pack(fill='both', expand=True, pady=4)
        columns = ('rns_name', 'num', 'excel_name', 'server_name', 'qty', 'dimensions', 'area', 'priority', 'orient', 'status', 'note')
        self.tree = ttk.Treeview(area, columns=columns, show='tree headings', selectmode='extended', height=15)
        self.tree.heading('#0', text='Лист / RNS-подгруппа')
        self.tree.column('#0', width=350, minwidth=230, stretch=False)
        for name, title, width in (('rns_name', 'Имя RNS', 310), ('num', '№', 45),
                                   ('excel_name', 'Исходный LR', 220), ('server_name', 'Фактический LR / SYM', 250),
                                   ('qty', 'Кол-во', 70), ('dimensions', 'X × Y, мм', 130), ('area', 'Площадь, мм²', 120),
                                   ('priority', 'Приоритет', 75), ('orient', 'Ориентация', 110),
                                   ('status', 'Статус', 190), ('note', 'Замечания / строки', 290)):
            self.tree.heading(name, text=title)
            self.tree.column(name, width=width, minwidth=width, stretch=False)
        for tag, background, foreground in (('available', '#E8F5E9', '#14532D'),
                                            ('problem', '#DC2626', 'white'), ('group', '#E8EFF7', '#1F2937'),
                                            ('checking', '#DBEAFE', '#1E3A8A')):
            self.tree.tag_configure(tag, background=background, foreground=foreground)
        vertical = ttk.Scrollbar(area, orient='vertical', command=self.tree.yview)
        horizontal = ttk.Scrollbar(area, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal.grid(row=1, column=0, sticky='ew')
        area.rowconfigure(0, weight=1)
        area.columnconfigure(0, weight=1)
        self.tree.bind('<<TreeviewSelect>>', self._project_tree_select)
        self.tree.bind('<Double-1>', self.manual_select_item)
        self.tree.bind('<Button-3>', self._project_context_menu)
        actions = tk.Frame(left)
        actions.pack(fill='x', pady=4)
        self.btn_search = tk.Button(actions, text='ПРОВЕРИТЬ SYM', command=self.start_search)
        self.btn_search.pack(side='left')
        self.btn_link_sym = tk.Button(actions, text='Исправить проблемы в окне...', command=self.open_link_dialog)
        self.btn_link_sym.pack(side='left', padx=4)
        # Manual retry remains available alongside debounced automatic workbook saving.
        self.btn_fix_excel = tk.Button(actions, text='Сохранить Excel сейчас', command=self.make_fixed_excel)
        self.btn_fix_excel.pack(side='left', padx=4)
        self.move_btn = tk.Button(actions, text='Перенести LR в окне...', command=self.move_selected_positions)
        self.move_btn.pack(side='left', padx=4)
        tk.Label(left, textvariable=self.first_tab_summary_var, anchor='w', wraplength=930).pack(fill='x')
        tk.Label(left, textvariable=self.project_save_info, anchor='w', wraplength=930).pack(fill='x', pady=3)
        tk.Label(right, text='Лист и имя RNS', font=ui_style.FONT_TITLE).pack(anchor='w')
        tk.Label(right, textvariable=self.project_name_hint_var, anchor='w', justify='left',
                 wraplength=325).pack(fill='x', pady=(4, 8))
        self._project_legend_slot = tk.Frame(right)
        self._project_legend_slot.pack(fill='x')
        self._project_name_legend = tk.LabelFrame(self._project_legend_slot, text='Легенда имени',
                                                 font=ui_style.FONT_TITLE, padx=8, pady=6)
        tk.Label(self._project_name_legend, textvariable=self.project_legend_var,
                 anchor='w', justify='left', wraplength=305).pack(fill='x')
        self.reset_rns_name_btn = tk.Button(self._project_name_legend, text='Изменить имя RNS в окне...',
                                            command=lambda: self.open_project_editor(key=self.current_group.get(), focus='rns'))
        self.reset_rns_name_btn.pack(fill='x', pady=(6, 0))
        self.subgroup_btn = tk.Button(right, text='Подгруппа / формат в окне...', command=self.create_project_subgroup)
        self.subgroup_btn.pack(fill='x', pady=5)
        tk.Checkbutton(right, text='Дополнительная папка SYM', variable=self.extra_sym_options_var,
                       command=self._toggle_project_extra).pack(anchor='w')
        self._project_extra = tk.Frame(right)
        tk.Entry(self._project_extra, textvariable=self.local_sym_dir).pack(fill='x')
        tk.Button(self._project_extra, text='Выбрать папку', command=self.browse_local_sym_dir).pack(fill='x')
        tk.Label(right, text='Папка запуска (RNS и исправленный Excel):', anchor='w').pack(fill='x', pady=(6, 0))
        tk.Entry(right, textvariable=self.target_rns_dir, state='readonly').pack(fill='x')
        tk.Button(right, text='Открыть другой проект...', command=self.open_project_folder).pack(fill='x', pady=3)
        tk.Label(right, text='Папка zapusk создаётся по номеру из Excel. Без копий SYM и проверки толщины SYM.',
                 anchor='w', justify='left', wraplength=325, fg=ui_style.C_MUTED).pack(fill='x')
        tk.Label(right, textvariable=self.template_info_var, wraplength=325, anchor='w').pack(fill='x', pady=6)
        tk.Button(right, text='Шаблон и настройки', command=lambda: self.notebook.select(self.tab_settings)).pack(fill='x')
        self.check_sym_materials_btn = tk.Checkbutton(
            right, text='Проверять совпадение материалов SYM', variable=self.check_sym_materials_var,
            anchor='w', justify='left', wraplength=325)
        self.check_sym_materials_btn.pack(fill='x', pady=(4, 0))
        mode = tk.Frame(footer)
        mode.pack(fill='x', pady=5)
        tk.Radiobutton(mode, text='Производственный', variable=self.rns_mode_var, value='production').pack(anchor='w')
        tk.Radiobutton(mode, text='Черновики', variable=self.rns_mode_var, value='draft').pack(anchor='w')
        self.btn_generate = tk.Button(footer, text='СОЗДАТЬ ВСЕ ГОТОВЫЕ RNS', command=self._project_generate_all,
                                      bg=ui_style.C_SUCCESS, fg='white', font=ui_style.FONT_BOLD)
        self.btn_generate.pack(fill='x', pady=5)
        self.batch_cancel_btn = tk.Button(footer, text='Отменить оставшиеся RNS', command=self.cancel_project_release, state='disabled')
        self.batch_cancel_btn.pack(fill='x')
        self._project_actions()

    def _toggle_project_extra(self):
        if self.extra_sym_options_var.get():
            self._project_extra.pack(fill='x')
        else:
            self._project_extra.pack_forget()

    def _project_actions(self):
        busy = self._first_tab_check_running or self._project_batch_running
        for name in ('check_sym_materials_btn', 'settings_check_sym_materials_btn'):
            if hasattr(self, name):
                getattr(self, name).configure(state='disabled' if busy else 'normal')
        state = 'normal' if self.grouped_parts and not busy else 'disabled'
        for name in ('btn_search', 'btn_link_sym', 'btn_generate', 'btn_fix_excel'):
            if hasattr(self, name):
                getattr(self, name).configure(state=state)
        editing = 'normal' if self.grouped_parts and not self._project_batch_running else 'disabled'
        for name in ('btn_edit', 'move_btn', 'subgroup_btn'):
            if hasattr(self, name):
                getattr(self, name).configure(state=editing)
        if hasattr(self, 'batch_cancel_btn'):
            self.batch_cancel_btn.configure(state='normal' if self._project_batch_running else 'disabled')
        for cell in self._project_rns_cells.values():
            cell.configure(state='readonly' if self._project_batch_running else 'normal')
        if hasattr(self, 'reset_rns_name_btn'):
            self.reset_rns_name_btn.configure(state='normal' if self.current_group.get() in self.grouped_parts
                                              and not self._project_batch_running else 'disabled')

    def _first_tab_actions(self):
        if getattr(self, '_project_workflow', False):
            return self._project_actions()
        return super(ProjectWorkflow, self)._first_tab_actions()

    def _expand_project(self, opened):
        for iid in self.tree.get_children():
            self.tree.item(iid, open=opened)

    def _first_tab_item_problem(self, item):
        return (super(ProjectWorkflow, self)._first_tab_item_problem(item)
                or item.get('duplicate_decision') == 'pending' or bool(item.get('attributes_error')))

    def refresh_tree(self):
        self._ensure_first_tab_ids()
        cache = getattr(self, '_project_tree_cache', None)
        if cache is None:
            self._project_tree_cache = cache = {}
        self._project_group_iids = {}
        total, number, ready, rows = 0, 0, 0, []
        for order, (key, items) in enumerate(self.grouped_parts.items(), 1):
            info = self.excel_meta['group_info'][key]
            errors = project_model.group_issues(items, info)
            ready += int(not errors)
            visible = {item['row_id'] for item in items
                       if not self.only_problems_var.get() or self._first_tab_item_problem(item)}
            quantity = sum(int(item['qty']) for item in items if item.get('qty_valid'))
            total += quantity
            iid = 'group:' + info['group_id']
            self._project_group_iids[iid] = key
            if self.only_problems_var.get() and not visible and not errors:
                number += len(items)
                continue
            name = self.excel_meta['rns_names'].get(key, '')
            summary = 'готов' if not errors else ('пусто' if not items else 'проблем: %d' % len(errors))
            rows.append((iid, '', '%d. Лист %s' % (order, info.get('material_text')),
                         (name, '', '', '', quantity, '', '', '', '', summary, '; '.join(errors[:3])),
                         ('problem' if errors and not visible else 'group',), True))
            for item in items:
                number += 1
                if item['row_id'] not in visible:
                    continue
                attrs = item.get('attributes') or {}
                try:
                    code = int(float(attrs.get('orient')))
                    orientation = '%s (%d)' % (ARROWS.get(code, '?'), code)
                except (ValueError, TypeError):
                    orientation = '—'
                dimensions = '%s × %s' % (_num(attrs.get('box_x')), _num(attrs.get('box_y')))
                source_rows = ', '.join(str(source.get('row')) for source in item.get('lr_sources') or [])
                note = item.get('note') or ''
                for detail in (item.get('qty_error'), item.get('attributes_error'),
                               ('исходные строки: ' + source_rows) if source_rows else ''):
                    if detail:
                        note += ('; ' if note else '') + detail
                result = item.get('resolution_result') or {}
                if item.get('resolution_state') not in ('available', 'checking') and result.get('message'):
                    note += ('; ' if note else '') + result['message']
                status = 'Ошибка количества' if not item.get('qty_valid') else item.get('status') or 'Не проверено'
                if item.get('duplicate_decision') == 'pending':
                    status = 'Выберите действие для повторов'
                elif item.get('attributes_error'):
                    status = 'Ошибка атрибутов SYM'
                checking = item.get('resolution_state') == 'checking'
                tag = 'checking' if checking else 'problem' if self._first_tab_item_problem(item) else 'available'
                rows.append((item['row_id'], iid, '', ('', number, item.get('excel_name'),
                             item.get('server_name') or item.get('confirmed_name') or '', item.get('qty'), dimensions,
                             _num(rns_logic.selected_area(attrs)), attrs.get('priority', '—'), orientation, status, note),
                             (tag,), False))
        sync_tree(self.tree, rows, cache)
        self.total_parts_var.set('Групп: %d | Позиций: %d | Штук: %d | Готовых групп: %d' %
                                 (len(self.grouped_parts), len(self._first_tab_items()), total, ready))
        self._refresh_project_names()
        self._project_actions()

    def _refresh_project_names(self):
        # No Entry overlays in the read-only main table. Existing embedder cells
        # can still synchronize, but new edits belong to ProjectEditDialog.
        for key in list(self._project_rns_cells):
            if key not in self.grouped_parts:
                self._project_rns_cells.pop(key).destroy()
            else:
                self._project_rns_cells[key].sync(self.excel_meta['rns_names'].get(key, ''))
        self._update_project_name_legend()

    def _schedule_project_name_layout(self, event=None):
        if getattr(self, '_catalog_closed', False) or self._project_name_layout_after is not None:
            return
        self._project_name_layout_after = self.after_idle(self._layout_project_name_cells)

    def _layout_project_name_cells(self):
        self._project_name_layout_after = None
        width, height = self.tree.winfo_width(), self.tree.winfo_height()
        for key, cell in self._project_rns_cells.items():
            info = self.excel_meta['group_info'].get(key, {})
            iid = 'group:' + info.get('group_id', '')
            bounds = self.tree.bbox(iid, 'rns_name') if self.tree.exists(iid) else ()
            if not bounds:
                cell.place_forget()
                continue
            x, y, w, h = bounds
            left, right = max(1, x + 2), min(width - 1, x + w - 2)
            shown_height = min(h - 4, height - y - 3)
            if right - left < 60 or shown_height < 12:
                cell.place_forget()
            else:
                cell.place(x=left, y=y + 2, width=right - left, height=shown_height)
                cell.lift()

    def _project_update_group_dropdown(self):
        # Selection comes from the one project table, not a second name list.
        if self.current_group.get() not in self.grouped_parts:
            self.current_group.set(next(iter(self.grouped_parts), ''))
        self._project_on_group_select()

    def _project_on_group_select(self):
        key = self.current_group.get()
        if key not in self.grouped_parts:
            self.target_rns_name.set('')
            self.group_full_var.set('')
            self._update_project_name_legend()
            return
        info = self.excel_meta['group_info'][key]
        self.group_full_var.set(key)
        name = self.excel_meta['rns_names'].get(key, '')
        if self.target_rns_name.get() != name:
            self.target_rns_name.set(name)
        folder = info.get('folder_code') or str(info.get('thick'))
        if self.subfolder_name.get() != folder:
            self.subfolder_name.set(folder)
        self.sheet_size_info_var.set(self._sheet_size_caption(info))
        self._update_project_name_legend()

    def _project_select_name_group(self, key):
        if key not in self.grouped_parts:
            return
        self.current_group.set(key)
        self._project_on_group_select()
        iid = 'group:' + self.excel_meta['group_info'][key]['group_id']
        if self.tree.exists(iid):
            self.tree.selection_set(iid)
            self.tree.focus(iid)

    def _project_tree_select(self, event=None):
        selection = self.tree.selection()
        if not selection:
            return
        iid = selection[0]
        key = self._project_group_iids.get(iid)
        if key is None and iid in self._first_tab_table_map:
            key = self._first_tab_table_map[iid]['group_key']
        if key:
            self.current_group.set(key)
            self._project_on_group_select()

    def _update_project_name_legend(self):
        if not hasattr(self, '_project_name_legend'):
            return
        key = self.current_group.get()
        if key not in self.grouped_parts:
            self._project_name_legend.pack_forget()
            self.project_legend_var.set('')
            self.project_name_hint_var.set('Выберите лист: справа появится легенда его имени.')
            return
        info = self.excel_meta['group_info'][key]
        families = {'fe37': 'чёрная сталь', 'n304': 'нержавейка 304', 'n316': 'нержавейка 316',
                    'n321': 'нержавейка 321', 'zerk': 'зеркальная нержавейка',
                    'al': 'алюминий', 'zn': 'оцинковка', 'sn': 'лужёный лист', 'cu': 'медь'}
        dimensions = project_model.rns_sheet_dimensions(info)
        if dimensions is None:
            size = 'Не определён — выпуск RNS заблокирован.'
        elif dimensions == (2500, 1250):
            size = '1250x2500 — стандарт, в имя не добавляется.'
        else:
            size = project_model.size_text(*dimensions) + ' — перед толщиной в имени.'
        suffix = project_model.RNS_MATERIAL_SUFFIXES.get(info.get('family'), '')
        code = project_model.rns_material_code(info)
        lines = ['Материал: ' + (info.get('material_text') or families.get(info.get('family'), 'не определён')),
                 'Толщина: %s мм' % info.get('thick', '—'),
                 'Код %s: %s%s' % (code, families.get(info.get('family'), 'материал'),
                                   ' (суффикс %s)' % suffix if suffix else ''),
                 'Размер: ' + size,
                 'Плёнка при раскрое: ' + ('есть' if info.get('film') else 'нет'),
                 'ТТИ: %s; обозначение в имя не добавляется.' % ('есть' if info.get('tti') else 'нет'),
                 'nofoil: добавлен по признаку ТТИ.' if info.get('tti') else 'foil/nofoil автоматически не добавляются.',
                 '', 'Предлагаемое имя:', project_model.default_rns_name(self.project_name.get(), info)]
        cell = self._project_rns_cells.get(key)
        if cell is not None and cell.pending:
            lines.extend(['', 'Ручная правка ещё не сохранена. Enter — сохранить; Esc — отменить.'])
        elif self.excel_meta['rns_names'].get(key) != project_model.default_rns_name(self.project_name.get(), info):
            lines.extend(['', 'Используется сохранённое имя из поля таблицы, а не предлагаемое.'])
        self.project_legend_var.set('\n'.join(lines))
        self.project_name_hint_var.set('Двойной щелчок по листу или детали открывает отдельное окно. Правки загружаются одной кнопкой.')
        self._project_name_legend.pack(fill='x', pady=(0, 6))

    def apply_project_rns_name(self, event=None, key=None, value=None, notify=True, show_error=True, source='manual'):
        key = self.current_group.get() if key is None else key
        if key not in self.grouped_parts:
            return True
        if self._project_batch_running:
            return False
        cell = self._project_rns_cells.get(key)
        if value is None:
            value = cell.value.get() if cell is not None else self.target_rns_name.get()
        try:
            name = project_model.validate_rns_name(value)
            for other, existing in self.excel_meta['rns_names'].items():
                if other != key and ntpath.normcase(existing) == ntpath.normcase(name):
                    raise ValueError('Это имя уже назначено другой RNS-подгруппе.')
        except ValueError as error:
            if cell is not None:
                cell.mark_error()
            self.project_save_info.set('Имя RNS НЕ сохранено: ' + str(error))
            if show_error:
                messagebox.showwarning('Имя RNS', str(error), parent=self)
            return False
        name_states = self.excel_meta.setdefault('rns_name_state', {})
        state = project_model.make_rns_name_state(name, source)
        changed = self.excel_meta['rns_names'].get(key) != name or name_states.get(key) != state
        self.excel_meta['rns_names'][key] = name
        name_states[key] = state
        if cell is not None:
            cell.set_saved_name(name)
        if key == self.current_group.get():
            self.target_rns_name.set(name)
        if changed:
            if notify:
                self._project_data_changed(recheck=False)
            else:
                self._project_data_revision += 1
                self._project_dirty = True
        self._update_project_name_legend()
        return True

    def _flush_project_rns_names(self, show_error=False):
        revision = self._project_data_revision
        valid = True
        for key, cell in list(self._project_rns_cells.items()):
            if cell.pending and not self.apply_project_rns_name(key=key, notify=False, show_error=show_error):
                valid = False
                break
        if revision != self._project_data_revision:
            self.refresh_tree()
            self._notify_project_context()
        return valid

    def reset_project_rns_name(self):
        key = self.current_group.get()
        if key not in self.grouped_parts or self._project_batch_running:
            return
        wanted = project_model.default_rns_name(self.project_name.get(), self.excel_meta['group_info'][key])
        occupied = {ntpath.normcase(name) for other, name in self.excel_meta['rns_names'].items() if other != key}
        name, index = wanted, 2
        while ntpath.normcase(name) in occupied:
            name = ntpath.splitext(wanted)[0] + '-%d.rns' % index
            index += 1
        self.apply_project_rns_name(key=key, value=name, source='auto')

    def _project_choose_excel(self, path):
        root = self._project_root()
        return self._load_project_file(path, root_override=root)

    def _project_choose_root(self, folder):
        if not folder:
            return False
        if self._project_batch_running:
            messagebox.showwarning('Проект', 'Сначала завершите или отмените выпуск RNS.', parent=self)
            return False
        if not self._flush_project_rns_names(show_error=True):
            return False
        # Excel branches own dirty/discard handling in _load_project_file; a
        # same-folder reopen must be able to discard a conflicting disk version.
        try:
            from pdf_report import normalize_project_root
            root = project_paths.validate_root(normalize_project_root(folder), self.search_drive.get().strip())
            if not os.path.isdir(root):
                raise ValueError('Папка проекта не найдена: ' + root)
            name = os.path.basename(root)
            working = project_excel.fixed_path(root)
            if os.path.isfile(working):
                return self._load_project_file(working, root_override=root)
            candidates = sorted((os.path.join(root, filename) for filename in os.listdir(root)
                                 if filename.casefold().endswith('.xlsx') and not filename.startswith(('~$', '.'))
                                 and not filename.casefold().replace('ё', 'е').startswith('отчет')
                                 and os.path.isfile(os.path.join(root, filename))), key=str.casefold)
        except (OSError, ValueError) as error:
            messagebox.showwarning('Проект', str(error), parent=self)
            return False
        corrected = [path for path in candidates if 'исправлен' in os.path.basename(path).casefold()]
        candidates = corrected or candidates
        if len(candidates) == 1:
            return self._load_project_file(candidates[0], root_override=root)
        if len(candidates) > 1:
            path = filedialog.askopenfilename(title='Выберите точный перечень этого проекта', initialdir=root,
                                              filetypes=[('Excel', '*.xlsx')], parent=self)
            if not path:
                return False
            selected = ntpath.normcase(os.path.realpath(path))
            parent = ntpath.normcase(os.path.realpath(root)).rstrip('\\') + '\\'
            if not selected.startswith(parent):
                messagebox.showwarning('Проект', 'Выберите перечень внутри указанной папки проекта.', parent=self)
                return False
            return self._load_project_file(path, root_override=root)
        # Old archives can contain finished RNS/DRG/NC/PDF without an Excel.
        # Open their folder for viewing, but never invent quantities from files
        # (an archive can also contain programs from a different launch).
        if self._project_dirty and not self._project_save_now(silent=False):
            return False
        self._cancel_first_tab_check()
        if self._project_save_after is not None:
            self.after_cancel(self._project_save_after)
            self._project_save_after = None
        self._first_tab_dataset_generation += 1
        self._project_data_revision += 1
        self._project_loading = True
        try:
            self.grouped_parts, self.excel_meta = {}, {'group_info': {}, 'rns_names': {}}
            self._project_committed_root = root
            self.last_excel_path = self.fixed_excel_path = ''
            self._project_source_fingerprint = ''
            self._project_saved_signature = None
            self._project_saved_path = ''
            self._project_save_error = ''
            self._project_dirty = False
            match = re.fullmatch(r'zapusk\s+([0-9]+)', name, re.I)
            self._first_tab_input_launch = match.group(1) if match else ''
            self.cfg['last_project_excel'] = ''
            self.project_name.set(name)
            self.check_folder.set(root)
            self.target_rns_dir.set(root)
            self.current_group.set('')
            self._clear_project_check_result()
            self.only_problems_var.set(False)
            self.first_tab_file_var.set('Проект открыт: перечень Excel отсутствует; доступен просмотр готовых карт.')
            self.first_tab_launch_var.set('Запуск: ' + (self._first_tab_input_launch or 'не определён'))
            self.first_tab_summary_var.set('Папка проекта открыта без перечня Excel. Количества из RNS/DRG не восстанавливаются.')
            self.project_save_info.set('Для сверки и нового выпуска RNS выберите перечень этого проекта. Файлы не изменены.')
            self.group_full_var.set('')
            self._project_update_group_dropdown()
            self.refresh_tree()
        finally:
            self._project_loading = False
        self._notify_project_context()
        persist = getattr(self, '_persist', None)
        if callable(persist):
            persist()
        return True

    def load_from_excel(self):
        path = filedialog.askopenfilename(title='Исходный или рабочий Excel', filetypes=[('Excel', '*.xlsx')], parent=self)
        if path:
            self._load_project_file(path)

    def open_project_folder(self):
        initial = self.base_copy_dir.get().strip()
        folder = filedialog.askdirectory(title='Открыть папку проекта zapusk XXX',
                                         initialdir=initial, parent=self)
        return self._project_choose_root(folder) if folder else False

    def _load_project_file(self, path, root_override=None):
        if self._project_batch_running:
            messagebox.showwarning('Проект', 'Дождитесь выпуска или отмените оставшиеся RNS.', parent=self)
            return False
        if not self._flush_project_rns_names(show_error=True):
            return False
        if self.grouped_parts and self._project_dirty:
            working = getattr(self, 'fixed_excel_path', '')
            same_working = bool(working and ntpath.normcase(os.path.abspath(path)) == ntpath.normcase(os.path.abspath(working)))
            if same_working:
                if not messagebox.askyesno('Переоткрыть рабочий Excel',
                                           'Отменить несохранённые изменения в программе и прочитать выбранный рабочий Excel с диска?',
                                           parent=self):
                    return False
            elif not self._project_save_now(silent=False):
                return False
        try:
            groups, _count, launch, meta = excel_parser.parse_excel(path, preserve_positions=True)
            parent = os.path.dirname(os.path.abspath(path))
            normalized = bool(meta.get('normalized'))
            source = meta.get('source_file') or ('' if normalized else path)
            if (normalized and source and ntpath.normcase(os.path.abspath(source)) ==
                    ntpath.normcase(os.path.abspath(path))):
                source = ''  # a working workbook is not its own original input
            fingerprint = meta.get('source_fingerprint') or meta.get('working_fingerprint') or _fingerprint(path)
            if root_override:
                root = os.path.abspath(root_override)
            elif normalized:
                                 
                # A working workbook belongs to its selected folder, also after restart/moving.
                root = parent
            else:
                base = project_paths.validate_base(self.base_copy_dir.get(), self.search_drive.get().strip())
                root = project_paths.launch_root(base, launch)
            root = project_paths.validate_root(root, self.search_drive.get().strip())
            candidate = (os.path.abspath(path) if normalized and ntpath.normcase(root) == ntpath.normcase(parent)
                         else project_excel.fixed_path(root))
            if source and ntpath.normcase(os.path.abspath(source)) == ntpath.normcase(candidate):
                candidate = os.path.join(root, 'Перечень_исправленный_программа.xlsx')
            selected_working = meta.get('working_file') or ''
            same_working = bool(selected_working and ntpath.normcase(os.path.abspath(selected_working)) ==
                                ntpath.normcase(candidate))
            if os.path.isfile(candidate) and not same_working:
                saved = project_excel.read_project_excel(candidate)
                if (not normalized and saved is not None and
                        saved[3].get('source_fingerprint') == fingerprint):
                    groups, _count, launch, meta = saved
                else:
                    raise ValueError('В папке запуска уже есть другой рабочий Excel. '
                                     'Откройте этот проект явно; существующий файл не перезаписан: ' + candidate)
            project_model.ensure_project_groups(groups, meta)
            project_model.ensure_rns_names(groups, meta, os.path.basename(root))
            clean_working = bool(normalized and same_working and not meta.get('rns_name_migrations'))
        except Exception as error:
            logging.exception('Загрузка проекта')
            messagebox.showerror('Загрузка проекта', str(error), parent=self)
            return False
        self._cancel_first_tab_check()
        self._first_tab_dataset_generation += 1
        self._project_data_revision += 1
        self._first_tab_row_counter = 0
        self._project_loading = True
        try:
            self.grouped_parts, self.excel_meta = groups, meta
            self._project_committed_root = root
            self.last_excel_path, self._project_source_fingerprint = source, fingerprint
            self._first_tab_input_launch = launch
            self.project_name.set(os.path.basename(root))
            self.check_folder.set(root)
            self.target_rns_dir.set(root)
            self.fixed_excel_path = candidate
            saved_path = meta.get('working_file') or ''
            same_target = bool(saved_path and ntpath.normcase(os.path.abspath(saved_path)) ==
                               ntpath.normcase(candidate))
            self._project_saved_signature = copy.deepcopy(meta.get('working_signature')) if same_target else None
            self._project_saved_path = saved_path if same_target else ''
            self._project_save_error = ''
            self._project_dirty = not clean_working
            self.cfg['last_project_excel'] = candidate
            self.first_tab_file_var.set(('Рабочий Excel: ' + os.path.abspath(path)) if normalized
                                       else ('Исходный Excel: ' + source))
            self.first_tab_launch_var.set('Запуск: ' + str(launch or 'не определён'))
            self.only_problems_var.set(False)
            self._clear_project_check_result()
            self.current_group.set(next(iter(groups), ''))
            self._ensure_first_tab_ids()
            project_model.duplicate_batches(groups)
            self._project_update_group_dropdown()
            self.refresh_tree()
        finally:
            self._project_loading = False
        if clean_working:
            # Merely viewing an archive must not write it, contact an old SYM
            # server, or mark a readable/locked workbook as an unsaved draft.
            self.first_tab_summary_var.set('Сохранённый перечень открыт. SYM проверяется отдельно по кнопке или перед выпуском RNS.')
            self.project_save_info.set('Проект открыт из выбранной папки. Файлы не изменены; SYM проверяется по кнопке или перед выпуском RNS.')
            self._notify_project_context()
        else:
            self.project_save_info.set('Перечень загружен. Рабочий Excel сохраняется автоматически; исходник не изменится.')
            # Saving creates the new launch folder before the PDF worker scans
            # it. Its successful commit also publishes the shared context.
            if not self._project_save_now(silent=True):
                self._notify_project_context()
            self._begin_first_tab_check()
        self._schedule_project_save()
        persist = getattr(self, '_persist', None)
        if callable(persist):
            persist()
        if project_model.duplicate_batches(groups):
            self.after(50, self.review_lr_duplicates)
        return True

    def clear_all_data(self):
        if self._project_batch_running:
            return
        if self.grouped_parts and not messagebox.askyesno('Очистить', 'Очистить только перечень в памяти? Сохранённые файлы и общая память останутся.', parent=self):
            return
        if self._project_dirty and not self._project_save_now(silent=False):
            return
        self._cancel_first_tab_check()
        if self._project_save_after is not None:
            self.after_cancel(self._project_save_after)
            self._project_save_after = None
        self.grouped_parts, self.excel_meta = {}, {}
        self.last_excel_path = self.fixed_excel_path = ''
        self._project_saved_signature = None
        self._project_saved_path = ''
        self._project_dirty = False
        self._clear_project_check_result()
        self._first_tab_dataset_generation += 1
        self._project_data_revision += 1
        self.current_group.set('')
        self.group_full_var.set('')
        self.first_tab_file_var.set('Excel: не загружен')
        self.refresh_tree()
        self._notify_project_context()

    def _project_rules_cfg(self):
        cfg = copy.deepcopy(self.cfg)
        variable = getattr(self, 'check_sym_materials_var', None)
        cfg['check_sym_materials'] = variable.get() if variable is not None else cfg.get('check_sym_materials', False)
        return cfg

    def _cancel_first_tab_check(self):
        previous = getattr(self, '_project_check_previous', {})
        super(ProjectWorkflow, self)._cancel_first_tab_check()
        mapping = getattr(self, '_first_tab_table_map', {})
        for row_id, facts in previous.items():
            item = mapping.get(row_id)
            if item is not None and item.get('resolution_state') == 'checking':
                item.update(facts)
        self._project_check_previous = {}
        self._project_active_check_rows = set()

    def _begin_first_tab_check(self, on_done=None, silent=True, row_ids=None):
        dialog = getattr(self, '_project_edit_dialog', None)
        if dialog is not None and row_ids is None:
            self._project_recheck_pending = True
            return False
        self._cancel_first_tab_check()
        self._ensure_first_tab_ids()
        dataset, check = self._first_tab_dataset_generation, self._first_tab_check_generation
        self._first_tab_check_event = event = threading.Event()
        selected = None if row_ids is None else set(row_ids)
        rows = []
        try:
            cfg = self._project_rules_cfg()
            for key, items in self.grouped_parts.items():
                for item in items:
                    if selected is not None and item['row_id'] not in selected:
                        continue
                    rows.append({'row_id': item['row_id'], 'excel_name': item.get('lookup_name') or item['excel_name'],
                                 'preferred_path': item.get('confirmed_path') or item.get('project_path') or '',
                                 'preferred_name': item.get('confirmed_name') or item.get('server_name') or '',
                                 'common_needed': bool(item.get('requires_common_symbol') and not item.get('confirmed_path')),
                                 'group': key, 'info': copy.deepcopy(self.excel_meta['group_info'][key])})
            if any(not row['preferred_path'] for row in rows):
                index, local, links = copy.deepcopy(self.global_file_index), copy.deepcopy(self.local_sym_index), copy.deepcopy(sym_links.load_links())
                attribute_cache = copy.deepcopy(getattr(self, '_project_attribute_cache', {}))
            else:
                index, local, links = {}, {}, {}
                saved_cache = getattr(self, '_project_attribute_cache', {})
                wanted = {(ntpath.normcase(ntpath.normpath(row['preferred_path'])),
                           tuple(sorted(rns_release._defaults(row['info']).items()))) for row in rows}
                attribute_cache = {key: copy.deepcopy(saved_cache[key]) for key in wanted if key in saved_cache}
        except Exception as error:
            self.first_tab_summary_var.set('Не удалось начать проверку: ' + str(error))
            self._project_actions()
            return False
        if not rows:
            self._project_actions()
            if on_done is not None:
                on_done()
            return check
        self._project_active_check_rows = {row['row_id'] for row in rows}
        self._project_check_previous = {}
        for row in rows:
            item = self._first_tab_table_map[row['row_id']]
            self._project_check_previous[row['row_id']] = {
                'resolution_state': item.get('resolution_state'), 'status': item.get('status')}
            item.update(resolution_state='checking', status='Проверяется выбранный SYM')
        self._first_tab_check_running = True
        self._project_actions()
        self.first_tab_summary_var.set('Проверка SYM: %d позиций; неизменённые габариты берутся из кэша.' % len(rows))
        self.refresh_tree()
        threading.Thread(target=self._project_check_worker,
                         args=(dataset, check, event, rows, index, local, links, cfg, on_done, attribute_cache), daemon=True).start()
        return check

    def _project_check_worker(self, dataset, check, event, rows, index, local, links, cfg, on_done, attribute_cache=None):
        results, cache = [], {}
        attr_cache = dict(attribute_cache or {})
        try:
            for row in rows:
                if event.is_set():
                    return
                if row['preferred_path']:
                    result = sym_resolution.resolve_exact_path(row['preferred_path'], cache=cache)
                else:
                    result = sym_resolution.resolve_symbol(row['excel_name'], index, local_index=local, links=links,
                                                          preferred_name=row['preferred_name'], cache=cache)
                attrs, attr_error, stamp = {}, '', None
                if row['common_needed']:
                    result = dict(result, status='ambiguous', label='Выберите общий SYM', path='',
                                  message='Общий SYM после объединения выбирается вручную.')
                if result['status'] == 'available':
                    path = result['path']
                    defaults = rns_release._defaults(row['info'])
                    key = (ntpath.normcase(ntpath.normpath(path)), tuple(sorted(defaults.items())))
                    try:
                        before = rns_release.file_stamp(path)
                        saved = attr_cache.get(key)
                        if saved and saved[0] == before:
                            parsed = dict(saved[1])
                        else:
                            parsed = sym_parser.parse_sym_attributes(path, defaults)
                            if parsed.get('_error') or rns_logic.geometry_from_attributes(parsed) is None:
                                raise ValueError(parsed.get('_error') or parsed.get('_geometry_error') or 'Не прочитаны положительные габариты SYM.')
                        attrs = rns_logic.apply(path, cfg, dict(parsed))
                        after = rns_release.file_stamp(path)
                        if before != after:
                            raise ValueError('SYM изменился во время чтения; повторите проверку.')
                        stamp = after
                        attr_cache[key] = (stamp, dict(parsed))
                    except Exception as error:
                        attrs, attr_error, stamp = {}, str(error), None
                        attr_cache.pop(key, None)
                results.append((row, result, dict(attrs), attr_error, stamp))
            by_group = {}
            for position, (row, result, attrs, error, stamp) in enumerate(results):
                if result['status'] == 'available' and not error:
                    by_group.setdefault(row['group'], []).append(position)
            if cfg.get('priority_mode') == 'group_relative':
                for positions in by_group.values():
                    ranked = rns_logic.assign_group_priorities([results[position][2] for position in positions], cfg)
                    for position, attrs in zip(positions, ranked):
                        row, result, _old, error, stamp = results[position]
                        results[position] = (row, result, attrs, error, stamp)
            if not event.is_set():
                ui_call(self, self._project_check_done, dataset, check, results, '', on_done, attr_cache)
        except Exception as error:
            if not event.is_set():
                ui_call(self, self._project_check_done, dataset, check, results, str(error), on_done, attr_cache)

    def _recalculate_project_priorities(self, groups=None):
        cfg = self._project_rules_cfg()
        if cfg.get('priority_mode') != 'group_relative':
            return
        for key in self.grouped_parts if groups is None else groups:
            items = [item for item in self.grouped_parts.get(key, ())
                     if item.get('resolution_state') == 'available' and item.get('attributes') and not item.get('attributes_error')]
            if not items:
                continue
            try:
                ranked = rns_logic.assign_group_priorities([item['attributes'] for item in items], cfg)
                for item, attrs in zip(items, ranked):
                    item['attributes'] = attrs
            except ValueError as error:
                for item in items:
                    item['attributes_error'] = str(error)

    def _project_check_done(self, dataset, check, results, error, on_done, attribute_cache=None):
        if not self._first_tab_current(dataset, check) or self._first_tab_check_event.is_set():
            return
        self._first_tab_check_running = False
        self._project_data_revision += 1
        self._project_dirty = True
        completed, groups, manual = set(), set(), []
        for row, result, attrs, attr_error, stamp in results:
            item = self._first_tab_table_map.get(row['row_id'])
            if item is not None:
                completed.add(row['row_id'])
                groups.add(item['group_key'])
                self._apply_first_tab_result(item, result)
                item['attributes'], item['attributes_error'], item['attributes_stamp'] = attrs, attr_error, stamp
                item.pop('attributes_stale', None)
                if item.get('_manual_link_pending') and result['status'] == 'available' and not attr_error:
                    manual.append(item)
        for row_id in getattr(self, '_project_active_check_rows', set()).difference(completed):
            item = self._first_tab_table_map.get(row_id)
            if item is not None:
                self._apply_first_tab_result(item, {'status': 'unavailable', 'path': '',
                    'message': 'Проверка не завершена: ' + (error or 'повторите проверку выбранного SYM.')})
                item.update(attributes={}, attributes_error=error or 'Проверка SYM не завершена.', attributes_stamp=None)
                groups.add(item['group_key'])
        self._project_active_check_rows = set()
        self._project_check_previous = {}
        if attribute_cache is not None:
            if not hasattr(self, '_project_attribute_cache'):
                self._project_attribute_cache = {}
            self._project_attribute_cache.update(attribute_cache)
        self._recalculate_project_priorities(groups)
        if manual:
            self._persist_project_symbols(manual)
        self.refresh_tree()
        self._update_link_status()
        if error:
            self.first_tab_summary_var.set('Проверка завершена с ошибкой: ' + error)
        if not getattr(self, '_project_save_error', ''):
            self.project_save_info.set('Перечень проверен. Рабочий Excel автоматически обновляется в папке запуска.')
        self._notify_project_context()
        self._schedule_project_save()
        if on_done is not None and not error:
            on_done()

    def open_project_editor(self, item=None, key=None, focus='sym', problems_only=False):
        if self._project_batch_running or not self.grouped_parts:
            return None
        current = getattr(self, '_project_edit_dialog', None)
        if current is not None and current.winfo_exists():
            current.lift()
            return current
        if item is not None and not any(item is row for row in self._first_tab_items()):
            return None
        if self._first_tab_check_running:
            self._cancel_first_tab_check()
            self._project_recheck_pending = any(row.get('resolution_state') != 'available' or not row.get('attributes')
                                               for row in self._first_tab_items())
            self.refresh_tree()
        from project_editor import ProjectEditDialog
        dialog = ProjectEditDialog(self, item=item, key=key, focus=focus, problems_only=problems_only)
        self._project_edit_dialog = dialog
        return dialog

    def open_link_dialog(self):
        return self.open_project_editor(problems_only=True)

    def choose_first_tab_symbol(self, item):
        return self.open_project_editor(item=item, focus='sym')

    def edit_first_tab_quantity(self, item):
        return self.open_project_editor(item=item, focus='qty')

    def _apply_project_draft(self, draft, epoch):
        from project_edits import model_signature
        current = (self._first_tab_dataset_generation, self._project_data_revision)
        stale = (model_signature(self.grouped_parts, self.excel_meta) != draft.source_signature
                 or self.grouped_parts != draft.original_groups or self.excel_meta != draft.original_meta)
        if self._project_batch_running or self._first_tab_check_running or current != epoch or stale:
            messagebox.showwarning('Изменения не применены',
                'Перечень изменился после открытия окна. Правки не загружены; откройте окно заново.', parent=self)
            return False
        try:
            changed_rows, changed_groups = draft.validate()
        except ValueError as error:
            messagebox.showwarning('Изменения не применены', str(error), parent=self)
            return False
        checks = draft.check_rows()
        if getattr(self, '_project_recheck_pending', False):
            checks.update(row['row_id'] for row in draft.items().values()
                          if row.get('resolution_state') != 'available' or not row.get('attributes'))
        self._project_recheck_pending = False
        if not changed_rows and not changed_groups:
            if checks:
                self._begin_first_tab_check(row_ids=checks)
            return True
        self._cancel_first_tab_check()
        self.grouped_parts, self.excel_meta = draft.groups, draft.meta
        self._ensure_first_tab_ids()
        if self.current_group.get() not in self.grouped_parts:
            self.current_group.set(next(iter(self.grouped_parts), ''))
        self._project_on_group_select()
        self._project_data_changed(recheck=bool(checks), row_ids=checks, groups=changed_groups)
        return True

    def _confirm_first_tab_symbol(self, item, path, name):
        if self._project_batch_running or not any(item is row for row in self._first_tab_items()):
            return None
        from project_edits import symbol_path
        try:
            path = symbol_path(path)
            if not path:
                raise ValueError('Не выбран точный SYM.')
        except ValueError as error:
            messagebox.showwarning('Выбор SYM', str(error), parent=self)
            return None
        self._cancel_first_tab_check()
        item.update(confirmed_path=path, project_path=path,
                    confirmed_name=ntpath.splitext(ntpath.basename(path))[0],
                    server_path='', server_name='', found_path=None, resolution_state='pending',
                    resolution_result={}, status='Путь выбран; ожидает проверки',
                    attributes={}, attributes_error='', attributes_stamp=None,
                    attributes_stale=True, _manual_link_pending=True)
        item.pop('lookup_name', None)
        self._project_data_changed(recheck=True, row_ids={item['row_id']}, groups={item['group_key']})

    def _first_tab_manual_done(self, dataset, check, row_id, path, name, result):
        # Compatibility for an already queued metadata-only callback: still require
        # fresh geometry for just this row, never reuse the previous SYM's facts.
        if self._project_batch_running or not self._first_tab_current(dataset, check):
            return
        item = self._first_tab_table_map.get(row_id)
        if item is None:
            return
        if result.get('status') == 'available':
            self._confirm_first_tab_symbol(item, path, name)
        else:
            self._first_tab_check_running = False
            self._apply_first_tab_result(item, result)
            item.update(attributes={}, attributes_error='', attributes_stamp=None)
            self.refresh_tree()
            self._update_link_status()

    def _persist_project_symbols(self, items):
        confirmations, seen = [], set()
        for item in items:
            originals = {source.get('name') for source in item.get('lr_sources') or [] if source.get('name')}
            originals.add(item['excel_name'])
            for original in originals:
                signature = (sym_links.make_key(original), ntpath.normcase(ntpath.normpath(item['confirmed_path'])))
                if signature not in seen:
                    seen.add(signature)
                    confirmations.append((original, item['confirmed_name'], item['confirmed_path']))
        failures = []
        try:
            saved = sym_links.remember_many(confirmations)
            if not saved or len(saved) != len(confirmations):
                failures.append('Точные связи не записаны в постоянную память.')
        except Exception as error:
            failures.append('Ошибка сохранения связей: ' + str(error))
        # Keep different paths of an identical name, including within this batch.
        additions = {}
        for item in items:
            additions.setdefault(file_index.index_key(item['confirmed_name']), []).append(item['confirmed_path'])
        merged = file_index.merge_index(self.global_file_index, additions)
        if merged != self.global_file_index:
            if file_index.save_index(merged):
                self.global_file_index = merged
            else:
                failures.append('Выбранные пути не добавлены в сохранённый каталог.')
        for item in items:
            item['link_persisted'] = not failures
            if not failures:
                item.pop('_manual_link_pending', None)
        panel = getattr(self, 'sym_panel', None)
        if panel is not None:
            panel._memory_dirty = True
        if failures:
            messagebox.showwarning('Выбор действует в текущем перечне', '\n'.join(failures), parent=self)

    def manual_select_item(self, event=None):
        iid = self.tree.identify_row(event.y) if event is not None else next(iter(self.tree.selection()), '')
        if iid in self._project_group_iids:
            key = self._project_group_iids[iid]
            self._project_select_name_group(key)
            self.open_project_editor(key=key, focus='rns')
            return
        item = self._first_tab_table_map.get(iid)
        if item is None or self._project_batch_running:
            return
        if event is not None and self.tree.identify_column(event.x) == '#5':
            self.edit_first_tab_quantity(item)
        else:
            self.choose_first_tab_symbol(item)

    def _project_context_menu(self, event):
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        if iid not in self.tree.selection():
            self.tree.selection_set(iid)
        menu = tk.Menu(self, tearoff=False)
        item = self._first_tab_table_map.get(iid)
        if item:
            action_state = 'disabled' if self._project_batch_running else 'normal'
            menu.add_command(label='Выбрать точный SYM...', command=lambda: self.choose_first_tab_symbol(item), state=action_state)
            menu.add_command(label='Изменить количество...', command=lambda: self.edit_first_tab_quantity(item), state=action_state)
            menu.add_command(label='Повторы: оставить или объединить...', command=lambda: self.review_lr_duplicates(item['group_key']), state=action_state)
            menu.add_separator()
            menu.add_command(label='Перенести в группу...', command=self.move_selected_positions,
                             state='normal' if not self._project_batch_running else 'disabled')
        else:
            key = self._project_group_iids.get(iid)
            if key:
                self.current_group.set(key)
                menu.add_command(label='Другая подгруппа / формат...', command=self.create_project_subgroup,
                                 state='normal' if not self._project_batch_running else 'disabled')
        menu.tk_popup(event.x_root, event.y_root)

    def _selected_project_positions(self):
        return [iid for iid in self.tree.selection() if iid in self._first_tab_table_map]

    def _project_require_edit(self):
        if not self.project_edit_var.get() or self._project_batch_running or self._first_tab_check_running:
            messagebox.showwarning('Редактирование', 'Включите режим редактирования и дождитесь текущей проверки/выпуска.', parent=self)
            return False
        return True

    def move_selected_positions(self):
        selected = self._selected_project_positions()
        if not selected or self._project_batch_running:
            return
        dialog = self.open_project_editor(item=self._first_tab_table_map[selected[0]])
        if dialog is not None:
            visible = [iid for iid in selected if dialog.tree.exists(iid)]
            if visible:
                dialog.tree.selection_set(visible)

    def _move_project_rows(self, rows, target):
        if not self._project_require_edit():
            return False
        try:
            project_model.move_positions(self.grouped_parts, self.excel_meta, rows, target)
            for group, _code, members in project_model.duplicate_batches(self.grouped_parts):
                if group == target and any(item['row_id'] in rows for item in members):
                    for item in members:
                        item['duplicate_decision'] = 'pending'
            self.current_group.set(target)
            self._project_data_changed()
            return True
        except ValueError as error:
            messagebox.showwarning('Перенос', str(error), parent=self)
            return False

    def _project_drag_start(self, event):
        self._project_drag = (event.x, event.y, None)

    def _project_drag_motion(self, event):
        if self._project_drag and self.project_edit_var.get() and not self._first_tab_check_running:
            x, y, rows = self._project_drag
            if abs(event.x - x) + abs(event.y - y) > 12:
                self._project_drag = (x, y, rows or self._selected_project_positions())

    def _project_drag_end(self, event):
        drag, self._project_drag = self._project_drag, None
        if not drag or not drag[2] or not self.project_edit_var.get() or self._project_batch_running:
            return
        iid = self.tree.identify_row(event.y)
        target = self._project_group_iids.get(iid)
        if target is None and iid in self._first_tab_table_map:
            target = self._first_tab_table_map[iid]['group_key']
        if target:
            self._move_project_rows(drag[2], target)

    def create_project_subgroup(self):
        key = self.current_group.get()
        if key not in self.grouped_parts or self._project_batch_running:
            return
        dialog = self.open_project_editor(key=key, focus='rns')
        if dialog is not None:
            dialog._subgroup()

    def review_lr_duplicates(self, only_group=None):
        if self._project_batch_running:
            return []
        batches = project_model.duplicate_batches(self.grouped_parts)
        pending = [(group, code, members) for group, code, members in batches
                   if (only_group is None or group == only_group)
                   and any(item.get('duplicate_decision') == 'pending' for item in members)]
        if pending:
            self.open_project_editor(item=pending[0][2][0], problems_only=True)
        return batches

    def _project_data_changed(self, recheck=True, row_ids=None, groups=None):
        self._project_data_revision += 1
        self._project_dirty = True
        self._ensure_first_tab_ids()
        self._recalculate_project_priorities(groups)
        self._update_link_status()
        self._notify_project_context()
        self._schedule_project_save()
        if recheck and self.grouped_parts:
            self._begin_first_tab_check(row_ids=row_ids)
        else:
            self.refresh_tree()

    def _schedule_project_save(self):
        # One save after a completed batch; never on editor keystrokes or while
        # SYM facts are still being checked. Closing the editor re-schedules it.
        if self._project_save_after is not None:
            self.after_cancel(self._project_save_after)
            self._project_save_after = None
        if (getattr(self, '_catalog_closed', False) or not self._project_dirty
                or not self.grouped_parts or self._project_loading
                or not (getattr(self, 'last_excel_path', '') or getattr(self, 'fixed_excel_path', ''))):
            return
        dialog = getattr(self, '_project_edit_dialog', None)
        if self._first_tab_check_running or (dialog is not None and dialog.winfo_exists()):
            return
        if not getattr(self, '_project_save_error', ''):
            self.project_save_info.set('Правки применены. Рабочий Excel будет автоматически сохранён; исходный файл не изменится.')
        self._project_save_after = self.after(500, self._project_auto_save)

    def _project_auto_save(self):
        self._project_save_after = None
        if getattr(self, '_catalog_closed', False) or not self._project_dirty:
            return
        dialog = getattr(self, '_project_edit_dialog', None)
        if (self._project_loading or self._first_tab_check_running
                or (dialog is not None and dialog.winfo_exists())):
            return
        if self.grouped_parts and (getattr(self, 'last_excel_path', '') or getattr(self, 'fixed_excel_path', '')):
            self._project_save_now(silent=True)

    def _project_save_now(self, silent=True):
        if self._project_save_after is not None:
            self.after_cancel(self._project_save_after)
            self._project_save_after = None
        if not self.grouped_parts or self._project_loading:
            return True
        if not self._flush_project_rns_names(show_error=not silent):
            return False
        try:
            root = getattr(self, '_project_storage_root', self._project_root)()
            if not self.fixed_excel_path or os.path.dirname(os.path.abspath(self.fixed_excel_path)) != root:
                self.fixed_excel_path = project_excel.fixed_path(root)
            expected = getattr(self, '_project_saved_signature', None)
            saved_path = getattr(self, '_project_saved_path', '')
            if (not saved_path or ntpath.normcase(os.path.abspath(saved_path)) !=
                    ntpath.normcase(os.path.abspath(self.fixed_excel_path))):
                expected = None
            if os.path.exists(self.fixed_excel_path):
                if not expected or project_excel.file_signature(self.fixed_excel_path) != expected:
                    raise ValueError('Рабочий Excel изменён вне программы или не был открыт в ней. '
                                     'Откройте рабочий Excel повторно перед сохранением; файл и .bak не изменены.')
            elif expected:
                raise ValueError('Открытый рабочий Excel был удалён/перемещён. Откройте проект повторно; файл и .bak не изменены.')
            project_paths.ensure_project_folder(root, self.search_drive.get().strip())
            project_model.ensure_rns_names(self.grouped_parts, self.excel_meta, self.project_name.get())
            result = project_excel.write_project_excel(self.fixed_excel_path, self.grouped_parts, self.excel_meta,
                                                       self._first_tab_input_launch or '', self.last_excel_path,
                                                       self._project_source_fingerprint, backup=self.create_backup_var.get(),
                                                       expected_signature=expected or {})
            signature = result.get('signature')
            self._project_saved_signature = dict(signature) if signature else None
            self._project_saved_path = self.fixed_excel_path
            self._project_dirty = False
            self._project_save_error = ''
            self.cfg['last_project_excel'] = self.fixed_excel_path
            self.project_save_info.set('Рабочий Excel: %s | заполнено позиций: %d' % (result['target'], result['rows']))
            self._notify_project_context()
            return True
        except Exception as error:
            self._project_dirty = True
            self._project_save_error = str(error)
            self.project_save_info.set('Excel НЕ сохранён: %s. Проверьте доступ к папке, закройте файл в Excel и повторите сохранение.' % error)
            if not silent:
                messagebox.showerror('Рабочий Excel', str(error), parent=self)
            return False

    def make_fixed_excel(self):
        if self._project_save_now(silent=False):
            self._notify_project_context()

    def _project_generate_all(self):
        if not self.grouped_parts or self._project_batch_running:
            return
        if not self._flush_project_rns_names(show_error=True):
            return
        try:
            names = {key: project_model.validate_rns_name(name) for key, name in self.excel_meta['rns_names'].items()}
            mode = self.rns_mode_var.get()
            effective_names = {key: rns_release.release_filename(name, mode) for key, name in names.items()
                               if self.grouped_parts.get(key)}
            if len({ntpath.normcase(name) for name in effective_names.values()}) != len(effective_names):
                raise ValueError('Разным непустым группам назначено одинаковое итоговое имя RNS в выбранном режиме выпуска.')
            root = self._project_root()
            folder_var = getattr(self, 'target_rns_dir', None)
            if folder_var is not None:
                folder_var.set(root)
            cfg = self._project_rules_cfg()
        except ValueError as error:
            self._project_batch_messages.append('RNS: ' + str(error))
            messagebox.showwarning('RNS', str(error), parent=self)
            return
        signature = (self._first_tab_dataset_generation, root, tuple(names.items()), self.rns_mode_var.get(), self.path_mode_var.get())
        def ready():
            try:
                current_root = self._project_root()
                if folder_var is not None and folder_var.get().strip() != current_root:
                    raise ValueError('Папка RNS изменилась во время проверки; повторите выпуск.')
                current = (self._first_tab_dataset_generation, current_root, tuple(self.excel_meta['rns_names'].items()), self.rns_mode_var.get(), self.path_mode_var.get())
            except ValueError as error:
                self._project_batch_messages.append('Папка выхода: ' + str(error))
                messagebox.showwarning('RNS', str(error), parent=self)
                return
            if current != signature:
                self._project_batch_messages.append('Проверка: перечень, папка выхода или имена изменились, выпуск отменён.')
                messagebox.showwarning('RNS', 'Перечень, папка выхода или имена изменились во время проверки. Повторите выпуск.', parent=self)
                return
            # The checked model must be durable in the SAME folder before any
            # production RNS is created or replaced. A locked/changed Excel stops
            # release instead of leaving a stale list beside new programs.
            if not self._project_save_now(silent=False):
                self._project_batch_messages.append('RNS: рабочий Excel не сохранён; выпуск отменён.')
                return
            try:
                rns_release.require_output_folder(root)
            except ValueError as error:
                messagebox.showwarning('RNS', str(error), parent=self)
                return
            self._project_batch_running = True
            self._project_batch_stop = threading.Event()
            self._project_actions()
            snapshot = copy.deepcopy((self.grouped_parts, self.excel_meta['group_info'], names))
            threading.Thread(target=self._project_batch_worker,
                             args=(signature, snapshot, cfg, self.file_content, self.template_enc,
                                   False, self._project_batch_stop), daemon=True).start()
        try:
            self._begin_first_tab_check(on_done=ready)
        except AttributeError as error:
            self._project_batch_running = False
            self._project_actions()
            messagebox.showerror('Выпуск RNS', 'Не удалось выполнить обязательную проверку перед выпуском: %s' % error, parent=self)
        except Exception as error:
            self._project_batch_running = False
            self._project_actions()
            self.first_tab_summary_var.set('Выпуск RNS не начат: %s' % error)
            messagebox.showerror('Выпуск RNS', 'Выпуск не начат: %s' % error, parent=self)

    def _project_batch_worker(self, signature, snapshot, cfg, template, template_enc, backup, stop):
        generation, root, _names, mode, path_mode = signature
        groups, infos, names = snapshot
        written, skipped = [], []
        # The legacy backup argument is intentionally ignored: a release writes only RNS.
        try:
            root = rns_release.require_output_folder(root)
            effective = [rns_release.release_filename(project_model.validate_rns_name(names[key]), mode)
                         for key, items in groups.items() if items]
            if len({ntpath.normcase(name) for name in effective}) != len(effective):
                raise ValueError('Коллизия итоговых имён RNS в выбранном режиме; ни один файл не записан.')
        except ValueError as error:
            skipped = [{'group': key, 'reason': str(error)} for key, items in groups.items() if items]
            ui_call(self, self._project_batch_done, generation, written, skipped, stop.is_set())
            return
        for number, (key, items) in enumerate(groups.items(), 1):
            if stop.is_set() or generation != self._first_tab_dataset_generation or getattr(self, '_catalog_closed', False):
                break
            try:
                if not items:
                    raise ValueError('Пустая группа; существующий RNS не изменён.')
                info = infos[key]
                plan = rns_release.prepare_release(items, mode, info, path_mode, root, cfg,
                                                  sym_parser.parse_sym_attributes, rns_logic.apply)
                if plan['blocked']:
                    raise ValueError('; '.join(issue['reason'] for issue in plan['blocked']))
                filename = rns_release.release_filename(names[key], mode)
                target = os.path.abspath(os.path.join(root, filename))
                if os.path.dirname(target) != root:
                    raise ValueError('RNS должен находиться в выбранной папке выхода.')
                content, encoding = rns_generator.read_rns(target) if os.path.isfile(target) else (template, template_enc)
                if not content:
                    raise ValueError('Выберите шаблон RNS в настройках.')
                materials = {part['material'] for part in plan['parts']}
                if cfg.get('check_sym_materials', False) and len(materials) != 1:
                    raise ValueError('Различаются технологические материалы SYM; разнесите позиции в отдельные RNS-подгруппы.')
                # Optional equality checking never alters individual materials.
                sheet_material = plan['parts'][0]['material']
                updated = rns_generator.replace_parts(content, rns_generator.build_parts_xml(plan['parts']))
                updated = rns_generator.update_sheet_dimensions(updated, info['sheet_x'], info['sheet_y'])
                updated = rns_generator.update_project_metadata(updated, ntpath.splitext(filename)[0], root,
                                                                sheet_material, info['thick'])
                updated.encode(encoding)
                rns_release.validate_release_sources(plan)
                if stop.is_set() or generation != self._first_tab_dataset_generation or getattr(self, '_catalog_closed', False):
                    break
                rns_release.require_output_folder(root)
                rns_release.validate_release_sources(plan)
                if stop.is_set() or generation != self._first_tab_dataset_generation or getattr(self, '_catalog_closed', False):
                    break
                rns_generator.write_rns(target, updated, encoding)
                written.append({'group': key, 'file': target, 'qty': plan['output_qty'],
                                'skipped': plan['skipped']})
            except Exception as error:
                skipped.append({'group': key, 'reason': str(error)})
            ui_call(self, self.first_tab_summary_var.set, 'Выпуск RNS: %d из %d | записано %d | не готово %d' %
                    (number, len(groups), len(written), len(skipped)))
        ui_call(self, self._project_batch_done, generation, written, skipped, stop.is_set())

    def _project_batch_done(self, generation, written, skipped, cancelled):
        self._project_batch_running = False
        self._project_actions()
        if generation != self._first_tab_dataset_generation or getattr(self, '_catalog_closed', False):
            return
        omissions = [(item['group'], issue) for item in written for issue in item.get('skipped', [])]
        self.first_tab_summary_var.set('RNS: записано/перезаписано %d | не готово %d | пропущено позиций %d%s' %
                                       (len(written), len(skipped), len(omissions), ' | отменено' if cancelled else ''))
        lines = ['Записано/перезаписано: %d' % len(written), 'Не готово: %d' % len(skipped)]
        lines.extend('%s: %s' % (self.excel_meta['rns_names'].get(item['group'], item['group']), item['reason']) for item in skipped[:15])
        if omissions:
            lines.append('Пропущено позиций в черновиках: %d (отдельные отчёты не создаются).' % len(omissions))
            lines.extend('%s — %s: %s' % (self.excel_meta['rns_names'].get(group, group), issue['name'], issue['reason'])
                         for group, issue in omissions[:15])
        messagebox.showinfo('Итог выпуска RNS', '\n'.join(lines), parent=self)

    def cancel_project_release(self):
        self._project_batch_stop.set()

    def _project_preview_rules(self):
        import project_settings
        errors = project_settings.validate_settings(self)
        if errors:
            messagebox.showwarning('Предпросмотр', '\n'.join(errors), parent=self)
            return
        sample = copy.deepcopy(self.cfg)
        sample.update(orientation_mode=self.orientation_mode_var.get(),
                      priority_mode=self.priority_mode_var.get(),
                      priority_distribution=project_settings.priority_distribution(self),
                      orient_enabled=self.orient_enabled_var.get(), prio_enabled=self.prio_enabled_var.get(),
                      orient_rules=self._orient_rules(), prio_rules=self._prio_rules())
        sample['stretch_ratio'] = float(str(self.stretch_ratio_var.get()).replace(',', '.'))
        records = []
        for key, items in self.grouped_parts.items():
            for item in items:
                record = copy.deepcopy(item.get('attributes') or {})
                record.update(group=key, excel_name=item.get('excel_name', ''))
                records.append(record)
        rows = []
        for record in rns_logic.build_preview(sample, records, max_rows=len(records)):
            key = record['group']
            name = self.excel_meta['rns_names'].get(key, key)
            if record.get('error'):
                rows.append((name, '—', record['error'], record.get('excel_name', '')))
                continue
            code = record.get('orient') if sample['orient_enabled'] else record.get('sym_orient') or 7
            priority = record.get('priority') if sample['prio_enabled'] else 5
            try:
                code = int(float(code))
                result = '%s (%d) / %s' % (ARROWS.get(code, '?'), code, priority if priority is not None else '—')
            except (ValueError, TypeError):
                result = '— / %s' % (priority if priority is not None else '—')
            rows.append((name, '%s x %s' % (_num(record.get('box_x')), _num(record.get('box_y'))),
                         result, record.get('excel_name', '')))
        window = tk.Toplevel(self)
        window.title('Предпросмотр ориентации и приоритета')
        window.geometry('820x460')
        window.transient(self)
        tree = ttk.Treeview(window, columns=('rns', 'size', 'result', 'part'), show='headings')
        for name, title, width in (('rns', 'RNS', 250), ('size', 'X × Y', 120),
                                   ('result', 'Ориентация / приоритет', 170), ('part', 'LR', 250)):
            tree.heading(name, text=title)
            tree.column(name, width=width)
        for row in rows:
            tree.insert('', 'end', values=row)
        tree.pack(fill='both', expand=True)
        tk.Label(window, text='Приоритет 1 — максимальная площадь подгруппы, 9 — минимальная. '
                              'Ориентация по исходным осям SYM; исходный Orient=1 не меняется.',
                 justify='left', wraplength=780).pack(fill='x', padx=8, pady=6)

    def _project_can_close(self):
        if self._project_batch_running:
            if not messagebox.askyesno('Выпуск RNS', 'Отменить оставшиеся группы и закрыть программу? Уже записанные RNS останутся.', parent=self):
                return False
            self._project_batch_stop.set()
        if (self._project_dirty and self.grouped_parts
                and (getattr(self, 'last_excel_path', '') or getattr(self, 'fixed_excel_path', ''))
                and not self._project_save_now(silent=True)):
            return messagebox.askyesno('Рабочий Excel',
                'Рабочий Excel не удалось автоматически сохранить. Закрыть без последних изменений?', parent=self)
        return True
