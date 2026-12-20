import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import glob
import io
import logging
import ntpath
import os
import tempfile
import shutil
import threading

import config_store
import excel_parser
import file_index
import naming
import nc_organizer
import rns_generator
import rns_logic
import ui_style
import sym_links
import sym_names
import sym_parser
import verify
import excel_fix
from ui_safe import ui_call
from pdf_panel import PdfPanel
from sym_panel import SymPanel
from first_tab_workflow import FirstTabWorkflow
from project_workflow import ProjectWorkflow
from report_table import ReportTable
from pdf_report import REPORT_HEADERS, build_project_report
import rns_release


def _check_context_key(context):
    def path_key(value):
        return ntpath.normcase(ntpath.normpath(os.path.abspath(os.fspath(value)))) if value else ''
    return (path_key(context.get('root')), path_key(context.get('fixed_excel')), context.get('data_revision'))


class RadanApp(ProjectWorkflow, FirstTabWorkflow, tk.Tk):
    def __init__(self):
        super(RadanApp, self).__init__()
        self.title("Раскрой Хелпер 3.0")
        self.geometry("1400x1000")
        self.minsize(1200, 800)
        ui_style.make_root(self)
        self.configure(padx=10, pady=8)

        logging.info("--- ПРОГРАММА ЗАПУЩЕНА ---")
        self.cfg = config_store.load_config()
        # An unreadable settings file is reported before anything can overwrite it.
        self._config_error = config_store.read_config_file()[1]
        self.grouped_parts = {}
        self.file_content = ""
        self.template_enc = 'utf-8'
        self.template_path = ""
        self.global_file_index = file_index.load_index()
        self._index_failures = 0
        self._index_failed_roots = set()
        self.last_check_result = None
        self.index_scanning = False
        self.index_stop = threading.Event()
        self._index_automatic = False
        self._index_scan_root = ''
        self._catalog_after_id = None
        self._catalog_closed = False
        self._catalog_rescan_requested = False

        self.total_parts_var = tk.StringVar(value="Всего деталей в проекте: 0")
        self.group_count_var = tk.StringVar(value="Деталей в группе: 0")
        self.current_group = tk.StringVar()
        self.group_full_var = tk.StringVar(value="")
        self.index_status_var = tk.StringVar(value="В общей базе SYM: %d файлов" % file_index.count_files(self.global_file_index))
        self.last_excel_path = ''
        self.fixed_excel_path = ''
        self.excel_meta = {}

        self.search_drive = tk.StringVar(value=self.cfg['search_drive'])
        self.sym_auto_update_var = tk.BooleanVar(value=self.cfg.get('sym_auto_update', True))
        self.base_copy_dir = tk.StringVar(value=self.cfg['base_copy_dir'])
        self.project_name = tk.StringVar(value=self.cfg['project_name'])
        self.subfolder_name = tk.StringVar(value=self.cfg['subfolder_name'])
        self.target_rns_dir = tk.StringVar(value=self.cfg['target_rns_dir'])
        self.target_rns_name = tk.StringVar(value=self.cfg['target_rns_name'])
        self.create_backup_var = tk.BooleanVar(value=False)
        self.path_mode_var = tk.StringVar(value='server')
        self.check_sym_materials_var = tk.BooleanVar(value=self.cfg.get('check_sym_materials', False))

        default_check_folder = self.cfg.get('check_folder', '')
        if not default_check_folder:
            default_check_folder = os.path.join(self.cfg['base_copy_dir'], self.cfg['project_name'])

        self.check_folder = tk.StringVar(value=default_check_folder)
        self.check_info_var = tk.StringVar(value="Проверка еще не выполнялась.")
        self.check_summary_var = tk.StringVar(value="")
        self.nc_info_var = tk.StringVar(value="NC еще не раскладывались.")
        self.link_status_var = tk.StringVar(value="")
        self.rns_preview_var = tk.StringVar(value="")
        self.sheet_size_info_var = tk.StringVar(value="Размер листа для RNS: не определён")
        self.template_info_var = tk.StringVar(value="")
        self.local_sym_dir = tk.StringVar(value=self.cfg.get("local_sym_dir", ""))
        self.local_sym_info = tk.StringVar(value="")
        self.local_conflicts = []
        self.prio_enabled_var = tk.BooleanVar(value=self.cfg.get("prio_enabled", True))
        self.orient_enabled_var = tk.BooleanVar(value=self.cfg.get("orient_enabled", True))
        self.prio_reverse_var = tk.BooleanVar(value=self.cfg.get("prio_reverse", False))
        self.rules_check_var = tk.StringVar(value="")
        self._saved_orient_rules = list(self.cfg.get("orient_rules") or rns_logic.DEFAULT_ORIENT_RULES)
        self._saved_prio_rules = list(self.cfg.get("prio_rules") or rns_logic.DEFAULT_PRIO_RULES)
        self.skip_al_var = tk.BooleanVar(value=self.cfg.get("skip_aluminium", True))
        self.local_sym_index = {}
        self.last_excel_path = ''
        self.excel_meta = {}

        self._init_first_tab_state()
        from ui_safe import bind_window, drain_pending
        # PDF workers may finish while the remaining tabs are being built.
        # Queue their results now, but deliver only after every widget exists.
        bind_window(self)
        self.create_widgets()
        drain_pending(self)
        self._ui_drain_id = None
        self._schedule_ui_drain()
        try:
            ui_style.apply_theme(self, self.cfg.get('theme', 'light') or 'light',
                                 self.cfg.get('accent_color') or ui_style.C_PRIMARY)
        except Exception as e:
            logging.warning("Тема при старте не применена: %s", e)
        self._attach_autosave()
        self.scan_template_presets()
        self.rescan_local_sym()
        self._update_template_info()
        self._update_rns_preview()
        self.protocol("WM_DELETE_WINDOW", self.on_closing)
        self._schedule_catalog_refresh(delay=1000)
        if self._config_error:
            self.after(600, self._report_config_error)

    def _report_config_error(self):
        if not self._config_error:
            return
        messagebox.showwarning(
            'Настройки', 'Файл настроек повреждён или недоступен:\n%s\n\n%s\n\n'
            'Настройки по умолчанию загружены только в память и не будут записаны поверх повреждённого файла. '
            'Проверьте config.json и config.json.bak, восстановите валидную копию и перезапустите программу.'
            % (config_store.CONFIG_FILE, self._config_error), parent=self)

    def _theme_key(self):
        try:
            i = self.theme_combo.current()
            if i >= 0:
                return self._theme_names[i]
        except Exception:
            pass
        return 'light'

    def _apply_theme_now(self):
        key = self._theme_key()
        accent = (self.accent_var.get() or '').strip()
        ui_style.apply_theme(self, key, accent)
        return key

    def _on_theme_pick(self):
        try:
            self._apply_theme_now()
        except Exception as e:
            logging.warning("Тема не применена: %s", e)

    def _pick_accent(self):
        from tkinter import colorchooser
        cur = (self.accent_var.get() or ui_style.C_PRIMARY).strip()
        try:
            rgb, hx = colorchooser.askcolor(color=cur, title="Выберите цвет акцента")
        except Exception:
            return
        if not hx:
            return
        self.accent_var.set(hx)
        try:
            self.accent_btn.configure(bg=hx)
            self.accent_label.configure(text=hx)
        except Exception:
            pass
        try:
            idx = self._theme_names.index('custom')
            self.theme_combo.current(idx)
            self._apply_theme_now()
        except Exception:
            pass

    def _persist(self):
        # Never replace unreadable settings (or their last valid backup) with defaults.
        if getattr(self, '_config_error', '') or getattr(self, '_project_loading', False):
            return False
        _stored, error = config_store.read_config_file()
        if error:
            self._config_error = error
            return False
        candidate = dict(self.cfg)
        candidate.update({
            'search_drive': self.search_drive.get(), 'base_copy_dir': self.base_copy_dir.get(),
            'sym_last_dir': self.search_drive.get(),
            'sym_auto_update': self.sym_auto_update_var.get(),
            'project_name': self.project_name.get(), 'subfolder_name': self.subfolder_name.get(),
            'target_rns_dir': self.target_rns_dir.get(), 'target_rns_name': self.target_rns_name.get(),
            'create_backup': False, 'path_mode': 'server',
            'check_sym_materials': self.check_sym_materials_var.get(),
            'last_template': self.template_path, 'check_folder': self.check_folder.get(),
            'local_sym_dir': self.local_sym_dir.get(),
            'skip_aluminium': self.skip_al_var.get(),
        })
        if getattr(self, '_project_workflow', False):
            # The base folder applies to FUTURE launches, independently of the
            # committed current project. Never replace a valid visible selection
            # with the previous cached base when another setting autosaves.
            root = getattr(self, '_project_committed_root', '')
            import project_paths
            try:
                base = project_paths.validate_base(self.base_copy_dir.get(), self.search_drive.get().strip())
            except ValueError:
                # A partially typed/invalid path is a draft, not a default path.
                base = self.cfg['base_copy_dir']
            candidate['base_copy_dir'] = base
            if root:
                candidate.update(project_name=os.path.basename(root), target_rns_dir=root,
                                 check_folder=root)
        else:
            candidate.update(prio_enabled=self.prio_enabled_var.get(),
                             orient_enabled=self.orient_enabled_var.get(),
                             prio_reverse=self.prio_reverse_var.get(),
                             orient_rules=self._orient_rules(), prio_rules=self._prio_rules(),
                             theme=self._theme_key(), accent_color=self.accent_var.get())
        if not config_store.save_config(candidate):
            return False
        self.cfg.update(candidate)
        if getattr(self, '_project_workflow', False):
            self._project_default_base = os.path.abspath(candidate['base_copy_dir'])
        return True

    def _num(self, var, default):
        try:
            return float(str(var.get()).replace(",", ".").strip())
        except (ValueError, TypeError, AttributeError):
            return default

    def _schedule_ui_drain(self):
        from ui_safe import drain_pending
        self._ui_drain_id = None
        if getattr(self, '_catalog_closed', False):
            return
        try:
            drain_pending(self)
        except Exception as error:
            logging.error('Очередь интерфейса: %s', error)
        self._ui_drain_id = self.after(120, self._schedule_ui_drain)

    def _attach_autosave(self):
        for var in (self.search_drive, self.base_copy_dir, self.project_name, self.subfolder_name,
                    self.target_rns_dir, self.target_rns_name, self.check_folder,
                    self.path_mode_var, self.create_backup_var, self.local_sym_dir,
                    self.check_sym_materials_var, self.sym_auto_update_var):
            var.trace_add("write", lambda *a: self._persist())
        self.search_drive.trace_add("write", self._on_catalog_folder_changed)
        self.sym_auto_update_var.trace_add("write", self._on_catalog_auto_changed)

    def on_closing(self):
        if getattr(self, '_project_workflow', False) and not self._project_can_close():
            return
        if getattr(self, '_project_save_after', None) is not None:
            self.after_cancel(self._project_save_after)
            self._project_save_after = None
        self._catalog_closed = True
        try:
            from ui_safe import _dispatcher
            _dispatcher.stop()
        except Exception:
            pass
        if getattr(self, '_ui_drain_id', None) is not None:
            self.after_cancel(self._ui_drain_id)
            self._ui_drain_id = None
        self._cancel_first_tab_check()
        self._cancel_catalog_timer()
        if self.index_scanning:
            self.index_stop.set()
        self._persist()
        logging.info("--- ПРОГРАММА ЗАКРЫТА ---")
        self.destroy()

    def _group_info(self, group):
        meta = getattr(self, 'excel_meta', {}) or {}
        stored = (meta.get('group_info') or {}).get(group)
        if isinstance(stored, dict):
            return dict(stored)
        material, _, tti = group.partition('|')
        tti_l = tti.strip().lower()
        is_tti = ('тти' in tti_l) and ('без' not in tti_l)

        if material.strip() in ('', 'Вставлено вручную'):
            info = naming.parse_material_row('', is_tti)
            sub = self.subfolder_name.get().strip()
            if sub:
                info['folder_code'] = sub
                info['rns_code'] = sub
        else:
            info = naming.parse_material_row(material, is_tti)
        return info

    def _rns_name_for_group(self, project, info):
        stem = "%s -%s" % (project, info['rns_code'])
        if info.get('sheet_size_found') and info.get('sheet_size_text'):
            stem += " -" + info['sheet_size_text']
        return stem + '.rns'

    def _sheet_size_caption(self, info):
        if info.get('sheet_size_found'):
            return "Размер листа для RNS: %s мм" % info['sheet_size_text'].replace('x', ' × ')
        if info.get('sheet_size_status') == 'ambiguous':
            return "Размер листа для RNS: в строке Excel указано несколько форматов"
        return "Размер листа для RNS: не найден в строке Excel"

    def _add_part(self, group_key, name, qty, note=""):
        items = self.grouped_parts.setdefault(group_key, [])
        for it in items:
            if it["part_name"] == name:
                try: it["qty"] = str(int(it["qty"]) + int(qty))
                except ValueError: pass
                it["note"] = naming.append_note(it.get("note", ""), naming.DUP_NOTE)
                if note: it["note"] = naming.append_note(it["note"], note)
                return
        items.append({"part_name": name, "qty": qty, "note": note, "status": "Ожидает проверки", "found_path": None})



    def show_local_conflicts(self):
        conflicts = getattr(self, "local_conflicts", [])
        if not conflicts:
            messagebox.showinfo("Конфликтов нет",
                                "Файлы на сервере и в доп. папке совпадают.")
            return
        win = tk.Toplevel(self)
        win.title("Конфликт имён: сервер и доп. папка")
        win.geometry("980x420")
        win.transient(self)

        tk.Label(win, text="Файл найден и на сервере, и в доп. папке. Выберите, какой брать.",
                 font=ui_style.FONT_TITLE, fg=ui_style.TAG_ERROR).pack(pady=6)

        cols = ("excel", "server", "local")
        tree = ttk.Treeview(win, columns=cols, show="headings", height=13)
        tree.heading("excel", text="Имя в Excel")
        tree.heading("server", text="Файл на сервере")
        tree.heading("local", text="Файл в доп. папке")
        tree.column("excel", width=240)
        tree.column("server", width=300)
        tree.column("local", width=300)
        for c in conflicts:
            tree.insert("", "end", values=(c["excel_name"], c["server"], c["local"]))
        tree.pack(fill="both", expand=True, padx=10, pady=4)
        tree.selection_set(tree.get_children())

        def choose(which):
            sel = tree.selection()
            if not sel:
                return
            idxs = [tree.index(i) for i in sel]
            for i in idxs:
                c = conflicts[i]
                value = c[which]
                item = c["item"]
                item["server_name"] = value
                item["part_name"] = value
                item["link_source"] = sym_links.SOURCE_LOCAL if which == "local" else sym_links.SOURCE_MANUAL
                item["status"] = "Выбран вручную"
                if which == "local":
                    item["server_path"] = c.get("local_path", "")
                    item["confirmed_path"] = item["server_path"]
                    item["confirmed_name"] = value
                    sym_links.remember(c["excel_name"], value, item["server_path"],
                                       sym_links.SOURCE_MANUAL)
                else:
                    item["server_path"] = c.get("server_path", "")
                    item["confirmed_path"] = item["server_path"]
                    item["confirmed_name"] = value
                    sym_links.remember(c["excel_name"], value, item["server_path"], sym_links.SOURCE_MANUAL)
            self.refresh_tree()
            self._update_link_status()
            win.destroy()

        bar = tk.Frame(win)
        bar.pack(fill="x", pady=8)
        tk.Button(bar, text="ВЗЯТЬ С СЕРВЕРА", bg=ui_style.C_PRIMARY, fg="white",
                  font=ui_style.FONT_BOLD, width=22,
                  command=lambda: choose("server")).pack(side="left", padx=10)
        tk.Button(bar, text="ВЗЯТЬ ИЗ ДОП. ПАПКИ", bg=ui_style.C_INFO, fg="white",
                  font=ui_style.FONT_BOLD, width=24,
                  command=lambda: choose("local")).pack(side="left", padx=6)
        tk.Button(bar, text="Закрыть", command=win.destroy).pack(side="right", padx=10)

    def _all_items(self):
        out = []
        for items in self.grouped_parts.values():
            out.extend(items)
        return out




    def get_full_dest_path(self):
        return os.path.join(self.base_copy_dir.get().strip(), self.project_name.get().strip(), self.subfolder_name.get().strip())

    def _widen_combobox_dropdown(self, cb, chars):
        try:
            pw = cb.tk.call('ttk::combobox::PopdownWindow', cb)
            cb.tk.call(str(pw) + '.f.l', 'configure', '-width', chars)
        except Exception:
            pass

    def create_widgets(self):
        self.notebook = ttk.Notebook(self)
        self.tab_main = ttk.Frame(self.notebook)
        self.tab_check = ttk.Frame(self.notebook)
        self.tab_pdf = ttk.Frame(self.notebook)
        self.tab_sym = ttk.Frame(self.notebook)
        self.tab_settings = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_main, text="Перечень и раскрой")
        self.notebook.add(self.tab_check, text="Сверка количества")
        self.notebook.add(self.tab_pdf, text="Карты раскроя (PDF)")
        self.notebook.add(self.tab_sym, text="База SYM")
        self.notebook.add(self.tab_settings, text="Настройки")
        self.notebook.pack(fill="both", expand=True)

        self.create_main_tab(self.tab_main)
        self.create_check_tab(self.tab_check)
        self.pdf_panel = PdfPanel(self.tab_pdf, self.cfg)
        self.pdf_panel.pack(fill="both", expand=True)
        self.pdf_panel._project_cb = self._project_dir_path
        self.pdf_panel._report_changed_cb = self._accept_pdf_report
        self.pdf_panel._project_folder_changed_cb = self._project_choose_root
        self.pdf_panel._project_excel_changed_cb = self._project_choose_excel
        self.sym_panel = SymPanel(
            self.tab_sym, self.cfg,
            catalog_getter=lambda: self.global_file_index,
            refresh_catalog=self.update_index,
            folder_var=self.search_drive,
            catalog_status_var=self.index_status_var,
            auto_update_var=self.sym_auto_update_var,
            pending_getter=self._pending_link_names)
        self.sym_panel.pack(fill="both", expand=True)
        self.btn_update_index = self.sym_panel.scan_btn
        self.create_settings_tab(self.tab_settings)
        ui_style.normalize_buttons(self)
        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)



    def _update_rns_preview(self):
        name = self.target_rns_name.get().strip()
        if name:
            name = rns_release.release_filename(name, self.rns_mode_var.get())
        folder = self.target_rns_dir.get().strip()
        if not name:
            self.rns_preview_var.set("")
            return
        if not name.lower().endswith('.rns'):
            name += '.rns'
        exists = folder and os.path.exists(os.path.join(folder, name))
        if exists:
            self.rns_preview_var.set("будет ПЕРЕЗАПИСАН: %s" % name)
        else:
            self.rns_preview_var.set("будет СОЗДАН: %s" % name)

    def _update_template_info(self):
        if not hasattr(self, 'template_info_var'):
            return
        name = os.path.basename(self.template_path) if self.template_path else ''
        self.template_info_var.set('Шаблон: %s | Symbol: точный исходный путь | только RNS' % (name or 'НЕ ВЫБРАН'))

    def create_settings_tab(self, parent):
        if getattr(self, '_project_workflow', False):
            import project_settings
            return project_settings.build_settings(self, parent)
        ui_style.heading(parent, "Настройки",
                         "Все параметры программы собраны по группам. Нажмите «Сохранить настройки» внизу.")
        canvas = tk.Canvas(parent, borderwidth=0)
        bar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        box = tk.Frame(canvas)
        box.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=box, anchor="nw")
        canvas.configure(yscrollcommand=bar.set)
        canvas.pack(side="left", fill="both", expand=True, padx=10, pady=8)
        bar.pack(side="right", fill="y")

        f_srv = tk.LabelFrame(box, text="1.  Единая база SYM",
                              font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        f_srv.pack(fill="x", pady=6)
        s1 = tk.Frame(f_srv)
        s1.pack(fill="x", pady=2)
        tk.Label(s1, text="Общая папка SYM:", width=26, anchor="w").pack(side="left")
        tk.Entry(s1, textvariable=self.search_drive, width=58).pack(side="left", padx=5)
        tk.Button(s1, text="Обзор...", command=self.browse_search_dir).pack(side="left", padx=4)
        ui_style.button(s1, "ОТКРЫТЬ БАЗУ SYM",
                        lambda: self.notebook.select(self.tab_sym), kind="primary").pack(side="left", padx=10)
        tk.Label(f_srv, textvariable=self.index_status_var, fg=ui_style.C_MUTED).pack(anchor="w", pady=(4, 0))
        tk.Label(f_srv, text="Одна накопительная база для поиска и вкладки SYM. Новые файлы добавляются без удаления старых записей.",
                 fg=ui_style.C_MUTED).pack(anchor="w")

        f_loc = tk.LabelFrame(box, text="2.  Дополнительная папка SYM (штучные запуски)",
                              font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        f_loc.pack(fill="x", pady=6)
        l1 = tk.Frame(f_loc)
        l1.pack(fill="x", pady=2)
        tk.Label(l1, text="Папка:", width=26, anchor="w").pack(side="left")
        tk.Entry(l1, textvariable=self.local_sym_dir, width=58).pack(side="left", padx=5)
        tk.Button(l1, text="Обзор...", command=self.browse_local_sym_dir).pack(side="left", padx=4)
        tk.Button(l1, text="Сбросить", command=self.clear_local_sym_dir).pack(side="left", padx=4)
        tk.Label(f_loc, textvariable=self.local_sym_info, fg=ui_style.C_INFO).pack(anchor="w", pady=(4, 0))
        tk.Label(f_loc, text="Если файл есть и на сервере, и здесь — программа спросит, какой брать.",
                 fg=ui_style.C_MUTED).pack(anchor="w")

        f_proj = tk.LabelFrame(box, text="3.  Папка проекта",
                               font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        f_proj.pack(fill="x", pady=6)
        p1 = tk.Frame(f_proj)
        p1.pack(fill="x", pady=2)
        tk.Label(p1, text="Базовый путь:", width=26, anchor="w").pack(side="left")
        tk.Entry(p1, textvariable=self.base_copy_dir, width=58).pack(side="left", padx=5)
        tk.Button(p1, text="Обзор...", command=self.browse_base_dir).pack(side="left", padx=4)
        p2 = tk.Frame(f_proj)
        p2.pack(fill="x", pady=2)
        tk.Label(p2, text="Проект / Подпапка:", width=26, anchor="w").pack(side="left")
        tk.Entry(p2, textvariable=self.project_name, width=24).pack(side="left", padx=5)
        tk.Entry(p2, textvariable=self.subfolder_name, width=18).pack(side="left", padx=5)
        tk.Label(f_proj, text="Папка проекта подставляется автоматически из запуска Excel.",
                 fg=ui_style.C_MUTED).pack(anchor="w")

        f_rns = tk.LabelFrame(box, text="4.  RNS: шаблон и запись",
                              font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        f_rns.pack(fill="x", pady=6)
        r1 = tk.Frame(f_rns)
        r1.pack(fill="x", pady=2)
        tk.Label(r1, text="Шаблон:", width=26, anchor="w").pack(side="left")
        self.preset_combo = ttk.Combobox(r1, state="readonly", width=40)
        self.preset_combo.pack(side="left", padx=5)
        self.preset_combo.bind("<<ComboboxSelected>>", self.on_preset_select)
        tk.Button(r1, text="Выбрать .rns...", command=self.load_template).pack(side="left", padx=4)
        r2 = tk.Frame(f_rns)
        r2.pack(fill="x", pady=2)
        tk.Label(r2, text="Путь в Symbol:", width=26, anchor="w").pack(side="left")
        ttk.Combobox(r2, textvariable=self.path_mode_var, state="readonly", width=12,
                     values=['server', 'local']).pack(side="left", padx=5)
        tk.Label(r2, text="server = путь на сервере, local = папка проекта",
                 fg=ui_style.C_MUTED).pack(side="left", padx=8)
        r3 = tk.Frame(f_rns)
        r3.pack(fill="x", pady=2)
        tk.Label(r3, text="Резервные копии:", width=26, anchor="w").pack(side="left")
        tk.Checkbutton(r3, text="Создавать .bak при перезаписи",
                       variable=self.create_backup_var).pack(side="left")

        f_calc = tk.LabelFrame(box, text="5.  Расчет приоритета и ориентации SYM",
                               font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        f_calc.pack(fill="x", pady=6)
        c0 = tk.Frame(f_calc)
        c0.pack(fill="x", pady=(0, 6))
        tk.Checkbutton(c0, text="Рассчитывать ориентацию", variable=self.orient_enabled_var).pack(side="left", padx=(0, 16))
        tk.Checkbutton(c0, text="Рассчитывать приоритет", variable=self.prio_enabled_var).pack(side="left")

        ui_style.label(f_calc, text="Ориентация: правила формы детали (первое подходящее правило выигрывает)",
                       bold=True, fg=ui_style.C_TEXT).pack(fill="x", pady=(4, 2))
        ui_style.label(f_calc, text="Деталь 200x30 и та же деталь 30x200 считается ОДНОЙ формой: длинная сторона 200, короткая 30. Значит правило сработает одинаково, и обе лягут длинной стороной вдоль оси X. Колонка «Форма»: long_x — длинная сторона по X, short_x — длинная по Y.",
                       muted=True).pack(fill="x", pady=(0, 3))
        self.orient_rules_tree = self._make_rules_table(
            f_calc, self.orient_rules_tree_cols(), self.orient_rules_tree_heads(),
            self.orient_rules_tree_widths(), height=6)
        ob = tk.Frame(f_calc)
        ob.pack(fill="x", pady=(4, 8))
        ui_style.button(ob, "Добавить", self.add_orient_rule, side="left")
        ui_style.button(ob, "Дублировать", self.dup_orient_rule, side="left", padx=4)
        ui_style.button(ob, "Удалить", self.del_orient_rule, side="left", padx=4)
        ui_style.button(ob, "Выше", self.up_orient_rule, side="left", padx=4)
        ui_style.button(ob, "Ниже", self.down_orient_rule, side="left", padx=4)
        ui_style.button(ob, "Вернуть стандартные", self.reset_orient_rules, kind="warning", side="left", padx=8)

        ui_style.label(f_calc, text="Приоритет: правила по площади детали",
                       bold=True, fg=ui_style.C_TEXT).pack(fill="x", pady=(6, 2))
        pr = tk.Frame(f_calc)
        pr.pack(fill="x", pady=(0, 3))
        tk.Label(pr, text="Направление:", anchor="w", bg=ui_style.C_BG).pack(side="left")
        tk.Radiobutton(pr, text="больше площадь - выше приоритет", variable=self.prio_reverse_var,
                       value=False).pack(side="left", padx=4)
        tk.Radiobutton(pr, text="больше площадь - ниже приоритет", variable=self.prio_reverse_var,
                       value=True).pack(side="left", padx=4)
        self.prio_rules_tree = self._make_rules_table(
            f_calc, self.prio_rules_tree_cols(), self.prio_rules_tree_heads(),
            self.prio_rules_tree_widths(), height=6)
        pb = tk.Frame(f_calc)
        pb.pack(fill="x", pady=(4, 6))
        ui_style.button(pb, "Добавить", self.add_prio_rule, side="left")
        ui_style.button(pb, "Дублировать", self.dup_prio_rule, side="left", padx=4)
        ui_style.button(pb, "Удалить", self.del_prio_rule, side="left", padx=4)
        ui_style.button(pb, "Выше", self.up_prio_rule, side="left", padx=4)
        ui_style.button(pb, "Ниже", self.down_prio_rule, side="left", padx=4)
        ui_style.button(pb, "Вернуть стандартные", self.reset_prio_rules, kind="warning", side="left", padx=8)

        ui_style.label(f_calc, text="Проверка по готовым RNS: нажмите, чтобы подобрать правила под ваши файлы.",
                       muted=True).pack(fill="x", pady=(4, 2))
        chk = tk.Frame(f_calc)
        chk.pack(fill="x", pady=(0, 2))
        ui_style.button(chk, "ПРОВЕРИТЬ НА ГОТОВЫХ RNS", self.check_rules_against_rns,
                        kind="info", side="left")
        ui_style.button(chk, "ПОДОБРАТЬ АВТОМАТИЧЕСКИ", self.autotune_rules,
                        kind="accent", side="left", padx=6)
        tk.Label(f_calc, textvariable=self.rules_check_var, anchor="w",
                 bg=ui_style.C_BG, fg=ui_style.C_PRIMARY,
                 font=ui_style.FONT_BOLD).pack(fill="x", pady=(4, 0))

        f_theme = tk.LabelFrame(box, text="7.  Оформление",
                                font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        f_theme.pack(fill="x", pady=6)

        t1 = tk.Frame(f_theme, bg=ui_style.C_BG)
        t1.pack(fill="x", pady=2)
        ui_style.label(t1, text="Тема:", bold=True).pack(side="left")
        self.theme_var = tk.StringVar(value=self.cfg.get('theme', 'light') or 'light')
        self.theme_combo = ttk.Combobox(t1, textvariable=self.theme_var, state="readonly",
                                        width=24, font=ui_style.FONT_BASE,
                                        values=[t[1] for t in ui_style.theme_list()])
        self.theme_combo.pack(side="left", padx=(8, 0))
        self._theme_names = [t[0] for t in ui_style.theme_list()]
        self._theme_titles = [t[1] for t in ui_style.theme_list()]
        cur = self.cfg.get('theme', 'light') or 'light'
        if cur in self._theme_names:
            self.theme_combo.current(self._theme_names.index(cur))
        self.theme_combo.bind("<<ComboboxSelected>>", lambda e: self._on_theme_pick())

        t2 = tk.Frame(f_theme, bg=ui_style.C_BG)
        t2.pack(fill="x", pady=(6, 2))
        ui_style.label(t2, text="Свой цвет акцента:", bold=True).pack(side="left")
        self.accent_var = tk.StringVar(value=self.cfg.get('accent_color', ui_style.C_PRIMARY) or ui_style.C_PRIMARY)
        self.accent_btn = tk.Button(t2, text="   ", width=4, command=self._pick_accent,
                                    bg=self.accent_var.get(), relief="flat", bd=1,
                                    font=ui_style.FONT_BOLD, cursor="hand2")
        self.accent_btn.pack(side="left", padx=(8, 6))
        self.accent_label = ui_style.label(t2, text=self.accent_var.get(), muted=True)
        self.accent_label.pack(side="left")
        ui_style.label(t2, text="(работает в теме «Своя»)", muted=True).pack(side="left", padx=(8, 0))

        ui_style.hint(f_theme,
                      "Тема меняет только цвета. Шрифты и размеры остаются прежними, "
                      "поэтому таблицы и блоки не сдвигаются.").pack(fill="x", pady=(6, 0))

        f_pdf = tk.LabelFrame(box, text="6.  Карты раскроя (PDF): шрифт, штамп, суффиксы",
                              font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        f_pdf.pack(fill="both", expand=True, pady=6)
        pdf_box = tk.Frame(f_pdf)
        pdf_box.pack(fill="both", expand=True)
        try:
            self.pdf_panel.build_settings(pdf_box)
        except Exception as e:
            logging.error("Настройки PDF не построены: %s", e)
            tk.Label(pdf_box, text="Настройки PDF недоступны: %s" % e,
                     fg=ui_style.TAG_ERROR, anchor="w").pack(fill="x")

        bottom = tk.Frame(box)
        bottom.pack(fill="x", pady=(10, 0))
        ui_style.button(bottom, "СОХРАНИТЬ НАСТРОЙКИ", self._save_settings_click, kind="primary", side="left")
        self._fill_rules_tree(self.orient_rules_tree, self._saved_orient_rules, "orient")
        self._fill_rules_tree(self.prio_rules_tree, self._saved_prio_rules, "prio")

        tk.Label(bottom, text="Настройки сохраняются в data\\config.json рядом с программой",
                 fg=ui_style.C_MUTED).pack(side="left", padx=12)

    def _make_rules_table(self, parent, cols, heads, widths, height=6):
        wrap = tk.Frame(parent, bg=ui_style.C_BG)
        wrap.pack(fill="x", pady=2)
        tv = ttk.Treeview(wrap, columns=cols, show="headings", height=height)
        for c, h, w in zip(cols, heads, widths):
            tv.heading(c, text=h)
            tv.column(c, width=w, anchor="center" if w < 120 else "w")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        tv.pack(side="left", fill="x", expand=True)
        tv.bind("<Double-1>", lambda e, t=tv: self._edit_rule_cell(t, e))
        tv.bind("<Delete>", lambda e, t=tv: self._delete_rule_row(t))
        return tv

    def orient_rules_tree_cols(self):
        return ("on", "align", "lmin", "lmax", "smin", "smax", "rmin", "rmax", "color", "val", "note")

    def orient_rules_tree_heads(self):
        return ("Вкл", "Форма", "Длина от", "Длина до", "Ширина от", "Ширина до",
                "Отнош. от", "Отнош. до", "Цвет", "Orient", "Коментарий")

    def orient_rules_tree_widths(self):
        return (40, 84, 66, 66, 70, 70, 72, 72, 66, 56, 190)

    def prio_rules_tree_cols(self):
        return ("on", "amin", "amax", "val")

    def prio_rules_tree_heads(self):
        return ("Вкл", "Площадь от, мм2", "Площадь до, мм2", "Приоритет")

    def prio_rules_tree_widths(self):
        return (50, 150, 150, 110)

    def _fill_rules_tree(self, tv, rules, kind):
        for i in tv.get_children():
            tv.delete(i)
        for rule in rules or []:
            tv.insert("", "end", values=self._rule_values(rule, kind))

    def _rule_values(self, rule, kind):
        on = "да" if rule.get("enabled", True) else "нет"
        if kind == "orient":
            align = str(rule.get("align") or "long_x")
            return (on, align, rule.get("long_min", 0), rule.get("long_max", 0),
                    rule.get("short_min", 0), rule.get("short_max", 0),
                    rule.get("ratio_min", 0), rule.get("ratio_max", 0),
                    rule.get("color", ""), rule.get("value", 7),
                    rule.get("note", ""))
        return (on, rule.get("area_min", 0), rule.get("area_max", 0), rule.get("value", 5))

    def _rules_from_tree(self, tv, kind):
        out = []
        for iid in tv.get_children():
            v = list(tv.item(iid, "values"))
            if kind == "orient":
                out.append({
                    "enabled": str(v[0]).strip().lower() in ("да", "1", "true", "yes"),
                    "align": str(v[1]).strip() or "long_x",
                    "long_min": self._to_num(v[2]), "long_max": self._to_num(v[3]),
                    "short_min": self._to_num(v[4]), "short_max": self._to_num(v[5]),
                    "ratio_min": self._to_num(v[6]), "ratio_max": self._to_num(v[7]),
                    "color": str(v[8]).strip(), "value": int(self._to_num(v[9], 7)),
                    "note": str(v[10]) if len(v) > 10 else "",
                })
            else:
                out.append({
                    "enabled": str(v[0]).strip().lower() in ("да", "1", "true", "yes"),
                    "area_min": self._to_num(v[1]), "area_max": self._to_num(v[2]),
                    "value": int(self._to_num(v[3], 5)),
                })
        return out

    def _validate_rules(self):
        errors = []
        orient = self._orient_rules()
        prio = self._prio_rules()
        if not orient:
            errors.append("Таблица ориентации пуста: добавьте хотя бы одно правило (обычно последнее — \"по умолчанию\").")
        if not prio:
            errors.append("Таблица приоритета пуста: добавьте хотя бы одно правило.")
        for idx, r in enumerate(orient, 1):
            pref = "Ориентация, правило %d" % idx
            val = r.get("value", 0)
            if not (1 <= val <= 8):
                errors.append("%s: код Orient должен быть от 1 до 8 (сейчас %s)." % (pref, val))
            align = str(r.get("align") or "").lower()
            if align not in ("long_x", "short_x"):
                errors.append("%s: форма должна быть long_x или short_x (сейчас \"%s\")." % (pref, align))
            if r.get("long_min", 0) < 0 or r.get("short_min", 0) < 0 or r.get("ratio_min", 0) < 0:
                errors.append("%s: значения \"от\" не могут быть отрицательными." % pref)
            if r.get("long_max", 0) > 0 and r.get("long_min", 0) > 0 and r["long_max"] < r["long_min"]:
                errors.append("%s: \"длина до\" меньше \"длина от\" — правило никогда не сработает." % pref)
            if r.get("short_max", 0) > 0 and r.get("short_min", 0) > 0 and r["short_max"] < r["short_min"]:
                errors.append("%s: \"ширина до\" меньше \"ширина от\" — правило никогда не сработает." % pref)
            if r.get("ratio_max", 0) > 0 and r.get("ratio_min", 0) > 0 and r["ratio_max"] < r["ratio_min"]:
                errors.append("%s: \"отношение до\" меньше \"отношение от\" — правило никогда не сработает." % pref)
        for idx, r in enumerate(prio, 1):
            pref = "Приоритет, правило %d" % idx
            val = r.get("value", 0)
            if not (1 <= val <= 9):
                errors.append("%s: приоритет должен быть от 1 до 9 (сейчас %s)." % (pref, val))
            if r.get("area_min", 0) < 0 or r.get("area_max", 0) < 0:
                errors.append("%s: площадь не может быть отрицательной." % pref)
            if r.get("area_max", 0) > 0 and r.get("area_min", 0) > 0 and r["area_max"] < r["area_min"]:
                errors.append("%s: \"площадь до\" меньше \"площадь от\" — правило никогда не сработает." % pref)
        if orient and not any(r.get("enabled") for r in orient):
            errors.append("Все правила ориентации выключены: будет использоваться значение по умолчанию.")
        if prio and not any(r.get("enabled") for r in prio):
            errors.append("Все правила приоритета выключены: будет использоваться значение по умолчанию.")
        return errors

    def _check_rules_or_warn(self):
        errors = self._validate_rules()
        if not errors:
            return True
        text = "Найдены проблемы в правилах:\n\n"
        text += "\n".join("  - " + e for e in errors[:12])
        if len(errors) > 12:
            text += "\n  ... и еще %d" % (len(errors) - 12)
        text += "\n\nСохранить настройки все равно?"
        return messagebox.askyesno("Проверка правил", text)

    def _to_num(self, val, default=0):
        try:
            text = str(val).replace(",", ".").strip()
            if not text:
                return default
            return float(text)
        except (ValueError, TypeError):
            return default

    def _orient_rules(self):
        return self._rules_from_tree(self.orient_rules_tree, "orient")

    def _prio_rules(self):
        return self._rules_from_tree(self.prio_rules_tree, "prio")


    def _edit_rule_cell(self, tv, event):
        iid = tv.identify_row(event.y)
        col = tv.identify_column(event.x)
        if not iid or not col:
            return
        idx = int(col.replace("#", "")) - 1
        values = list(tv.item(iid, "values"))
        if idx >= len(values):
            return
        x, y, w, h = tv.bbox(iid, col)
        current = str(values[idx])
        if idx == 0:
            values[idx] = "нет" if current.strip().lower() in ("да", "1") else "да"
            tv.item(iid, values=values)
            return
        editor = tk.Entry(tv, font=ui_style.FONT_BASE, justify="center")
        editor.place(x=x, y=y, width=w, height=h)
        editor.insert(0, current)
        editor.select_range(0, "end")
        editor.focus_set()

        def commit(e=None):
            values[idx] = editor.get()
            tv.item(iid, values=values)
            editor.destroy()

        def cancel(e=None):
            editor.destroy()

        editor.bind("<Return>", commit)
        editor.bind("<FocusOut>", commit)
        editor.bind("<Escape>", cancel)

    def _delete_rule_row(self, tv):
        for iid in tv.selection():
            tv.delete(iid)

    def _add_rule(self, tv, kind):
        values = self._rule_values(
            {"enabled": True, "value": 7, "align": "long_x"} if kind == "orient"
            else {"enabled": True, "value": 5}, kind)
        iid = tv.insert("", "end", values=values)
        tv.selection_set(iid)
        tv.see(iid)

    def _dup_rule(self, tv):
        for iid in tv.selection():
            vals = tv.item(iid, "values")
            new = tv.insert("", "end", values=vals)
            tv.selection_set(new)

    def _move_rule(self, tv, delta):
        sel = tv.selection()
        if not sel:
            return
        iid = sel[0]
        idx = tv.index(iid)
        new = idx + delta
        if 0 <= new < len(tv.get_children()):
            tv.move(iid, "", new)
            tv.selection_set(iid)

    def add_orient_rule(self):
        self._add_rule(self.orient_rules_tree, "orient")

    def dup_orient_rule(self):
        self._dup_rule(self.orient_rules_tree)

    def del_orient_rule(self):
        self._delete_rule_row(self.orient_rules_tree)

    def up_orient_rule(self):
        self._move_rule(self.orient_rules_tree, -1)

    def down_orient_rule(self):
        self._move_rule(self.orient_rules_tree, 1)

    def reset_orient_rules(self):
        if messagebox.askyesno("Правила", "Вернуть стандартные правила ориентации?"):
            self._fill_rules_tree(self.orient_rules_tree, rns_logic.DEFAULT_ORIENT_RULES, "orient")

    def add_prio_rule(self):
        self._add_rule(self.prio_rules_tree, "prio")

    def dup_prio_rule(self):
        self._dup_rule(self.prio_rules_tree)

    def del_prio_rule(self):
        self._delete_rule_row(self.prio_rules_tree)

    def up_prio_rule(self):
        self._move_rule(self.prio_rules_tree, -1)

    def down_prio_rule(self):
        self._move_rule(self.prio_rules_tree, 1)

    def reset_prio_rules(self):
        if messagebox.askyesno("Правила", "Вернуть стандартные правила приоритета?"):
            self._fill_rules_tree(self.prio_rules_tree, rns_logic.DEFAULT_PRIO_RULES, "prio")


    def check_rules_against_rns(self):
        self.rules_check_var.set("Проверка...")
        self.after(50, self._check_rules_worker)

    def _check_rules_worker(self):
        try:
            items = self._gather_rns_geometry()
        except Exception as e:
            logging.error("Ошибка проверки правил: %s", e)
            self.rules_check_var.set("Ошибка проверки: %s" % e)
            return
        if not items:
            self.rules_check_var.set("Готовые RNS не найдены. Укажите базовый путь в настройках.")
            return
        cfg = self._rules_cfg()
        ok_o, tot_o, ok_p, tot_p = rns_logic.score(cfg, items)
        total, missed = rns_logic.check_coverage(cfg, items)
        parts = ["Деталей: %d" % total]
        if tot_o:
            parts.append("ориентация: %d из %d (%d%%)" % (ok_o, tot_o, 100 * ok_o / tot_o))
        if missed:
            parts.append("вне правил приоритета: %d" % missed)
        self.rules_check_var.set("   |   ".join(parts))

    def _gather_rns_geometry(self):
        import html as _html
        import re as _re
        roots = []
        base = (self.base_copy_dir.get() or "").strip()
        if base and os.path.isdir(base):
            roots.append(base)
        local = (self.local_sym_dir.get() or "").strip()
        if local and os.path.isdir(local):
            roots.append(local)
        if not roots:
            return []
        sym_index = {}
        # Never broaden a local check to parent drives or the configured server.
        # Select an additional SYM folder explicitly when it is outside the project.
        sym_roots = list(dict.fromkeys(roots))
        for r in sym_roots:
            for root2, subdirs, files in rns_logic.safe_walk(r):
                for f in files:
                    if f.lower().endswith(".sym"):
                        sym_index.setdefault(f.lower(), os.path.join(root2, f))
        items = []
        seen_rns = set()
        for r in roots:
            for root2, subdirs, files in rns_logic.safe_walk(r):
                for f in files:
                    if not f.lower().endswith(".rns"):
                        continue
                    path = os.path.join(root2, f)
                    key = os.path.abspath(path).lower()
                    if key in seen_rns:
                        continue
                    seen_rns.add(key)
                    try:
                        txt, _encoding = rns_generator.read_rns(path)
                    except Exception:
                        continue
                    for m in _re.finditer(r"<Part>(.*?)</Part>", txt, _re.S):
                        block = m.group(1)
                        om = _re.search(r"<Orient>(.*?)</Orient>", block)
                        sm = _re.search(r"<Symbol>(.*?)</Symbol>", block)
                        if not sm:
                            continue
                        base_name = os.path.basename(_html.unescape(sm.group(1).strip())).lower()
                        geopath = sym_index.get(base_name)
                        if not geopath:
                            for cand in (os.path.join(os.path.dirname(path), base_name),
                                         os.path.join(os.path.dirname(path),
                                                      "вспомогательные", base_name)):
                                if os.path.exists(cand):
                                    geopath = cand
                                    break
                        if not geopath:
                            continue
                        geo = rns_logic.geometry(geopath)
                        if not geo:
                            continue
                        real = 0
                        if om:
                            try:
                                real = int(om.group(1).strip())
                            except ValueError:
                                real = 0
                        items.append((geo["long"], geo["short"], geo["area"], real))
        return items

    def _rules_cfg(self):
        cfg = dict(self.cfg)
        cfg["orient_rules"] = self._orient_rules()
        cfg["prio_rules"] = self._prio_rules()
        cfg["prio_reverse"] = bool(self.prio_reverse_var.get())
        cfg["prio_enabled"] = True
        cfg["orient_enabled"] = True
        cfg["forms_enabled"] = False
        return cfg

    def autotune_rules(self):
        try:
            items = self._gather_rns_geometry()
        except Exception as e:
            messagebox.showerror("Правила", "Ошибка сбора данных:\n%s" % e)
            return
        if not items:
            messagebox.showinfo("Правила", "Готовые RNS не найдены.\nУкажите базовый путь проекта в настройках.")
            return
        rules = rns_logic.suggest_orient_rules(items)
        self._fill_rules_tree(self.orient_rules_tree, rules, "orient")
        prio = rns_logic.suggest_prio_rules(items, reverse=False)
        self._fill_rules_tree(self.prio_rules_tree, prio, "prio")
        self._check_rules_worker()
        messagebox.showinfo("Правила", "Правила подобраны по вашим RNS.\nПроверьте таблицы и нажмите «Сохранить настройки».")

    def create_check_tab(self, parent):
        canvas = tk.Canvas(parent, borderwidth=0, highlightthickness=0, bg=ui_style.C_BG)
        bar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg=ui_style.C_BG)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas_window = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.bind("<Configure>", lambda event: canvas.itemconfigure(canvas_window, width=event.width))
        canvas.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        parent = inner

        ui_style.heading(parent, "Сверка количества",
                         "Сверяет Excel, RNS и DRG по папке проекта. Отчет по картам раскроя строится здесь же.")
        top = tk.LabelFrame(parent, text="1.  Сверка количества Excel / RNS / DRG",
                      font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        top.pack(fill="x", pady=5)
        r1 = tk.Frame(top)
        r1.pack(fill="x", pady=2)
        tk.Label(r1, text="Папка проекта:").pack(side="left")
        tk.Entry(r1, textvariable=self.check_folder, width=75).pack(side="left", padx=5)
        tk.Button(r1, text="Обзор...", command=self.browse_check_folder).pack(side="left", padx=5)
        tk.Button(r1, text="Текущая папка проекта", command=self.set_check_folder_current).pack(side="left", padx=5)

        r2 = tk.Frame(top)
        r2.pack(fill="x", pady=6)
        self.btn_run_check = ui_style.button(r2, "ВЫПОЛНИТЬ ПРОВЕРКУ", self.run_check, kind="primary")
        self.btn_run_check.pack(side="left")
        tk.Checkbutton(r2, text="Не проверять алюминий", variable=self.skip_al_var).pack(side="left", padx=10)


        tk.Label(top, textvariable=self.check_info_var, justify="left", anchor="w", fg=ui_style.C_NEUTRAL).pack(anchor="w", pady=(6, 0))
        tk.Label(top, textvariable=self.check_summary_var, font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, justify="left", anchor="w").pack(anchor="w", pady=(2, 0))

        table = tk.LabelFrame(parent, text="2.  Результат проверки",
                       font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        table.pack(fill="both", expand=False, pady=5)

        area = tk.Frame(table)
        area.pack(fill='both', expand=True)
        columns = ("group", "part", "excel", "rns", "drg", "diff", "status", "sources")
        self.check_tree = ttk.Treeview(area, columns=columns, show="headings", height=10)
        self.check_tree.heading("group", text="RNS-группа / лист")
        self.check_tree.heading("part", text="Деталь")
        self.check_tree.heading("excel", text="Excel")
        self.check_tree.heading("rns", text="RNS")
        self.check_tree.heading("drg", text="DRG")
        self.check_tree.heading("diff", text="Откл.")
        self.check_tree.heading("status", text="Статус")
        self.check_tree.heading("sources", text="Источники")

        self.check_tree.column("group", width=290, minwidth=180, stretch=False)
        self.check_tree.column("part", width=280, minwidth=180, stretch=False)
        self.check_tree.column("excel", width=70, anchor="center", stretch=False)
        self.check_tree.column("rns", width=70, anchor="center", stretch=False)
        self.check_tree.column("drg", width=70, anchor="center", stretch=False)
        self.check_tree.column("diff", width=70, anchor="center", stretch=False)
        self.check_tree.column("status", width=210, minwidth=150, anchor="center", stretch=False)
        self.check_tree.column("sources", width=360, minwidth=180, stretch=False)

        self.check_tree.tag_configure("ok", foreground="#1B5E20")
        self.check_tree.tag_configure("warn", foreground=ui_style.C_WARNING)
        self.check_tree.tag_configure("error", foreground=ui_style.TAG_ERROR)

        scroll = ttk.Scrollbar(area, orient="vertical", command=self.check_tree.yview)
        self.check_hscroll = ttk.Scrollbar(area, orient="horizontal", command=self.check_tree.xview)
        self.check_tree.configure(yscrollcommand=scroll.set, xscrollcommand=self.check_hscroll.set)
        self.check_tree.grid(row=0, column=0, sticky='nsew')
        scroll.grid(row=0, column=1, sticky='ns')
        self.check_hscroll.grid(row=1, column=0, sticky='ew')
        area.rowconfigure(0, weight=1)
        area.columnconfigure(0, weight=1)
        self.check_tree.bind('<Double-1>', self.copy_check_cell)
        self.check_tree.bind('<Control-c>', self.copy_check_rows)

        rep = tk.LabelFrame(parent, text="3.  Отчет по картам раскроя",
                            font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=6)
        rep.pack(fill="both", expand=False, pady=5)
        rb = tk.Frame(rep)
        rb.pack(fill="x", pady=(0, 4))
        ui_style.button(rb, "ПОСТРОИТЬ ОТЧЕТ", self.build_pdf_report, kind="info", side="left")
        ui_style.button(rb, "Сохранить в папку результатов", self.save_pdf_report, side="left", padx=6)
        tk.Label(rb, text="Двойной клик по ячейке — копировать значение",
                 fg=ui_style.C_MUTED).pack(side="left", padx=10)

        self.report_tree = ReportTable(rep, headers=REPORT_HEADERS, height=5)
        self.report_tree.pack(fill='both', expand=True)
        self.report_status_var = tk.StringVar(value='Отчёт появится автоматически при обнаружении готовых PDF в Отчеты.')
        tk.Label(rep, textvariable=self.report_status_var, anchor='w', wraplength=1150).pack(fill='x')

        frame_nc = tk.LabelFrame(parent, text="4.  NC-программы: раскладка по станкам",
                            font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY, padx=10, pady=8)
        frame_nc.pack(fill="x", pady=5)
        n1 = tk.Frame(frame_nc)
        n1.pack(fill="x", pady=2)
        self.btn_organize_nc = tk.Button(n1, text="НАЙТИ NC И РАЗЛОЖИТЬ ПО СТАНКАМ", command=self.organize_nc, bg=ui_style.C_SUCCESS, width=40, font=ui_style.FONT_BOLD)
        self.btn_organize_nc.pack(side="left")
        tk.Label(frame_nc, textvariable=self.nc_info_var, justify="left", anchor="w", fg=ui_style.C_NEUTRAL).pack(fill="x", pady=(4, 0))



    def update_group_dropdown(self):
        if getattr(self, '_project_workflow', False):
            return self._project_update_group_dropdown()
        groups = list(self.grouped_parts.keys())
        if groups:
            self.group_combo['values'] = groups
            self.group_combo.current(0)
            self.on_group_select(None)
        else:
            self.group_combo['values'] = []
            self.group_combo.set("")
            self.group_full_var.set("")
            self.sheet_size_info_var.set("Размер листа для RNS: не определён")
            self.refresh_tree()

    def on_group_select(self, event=None):
        if getattr(self, '_project_workflow', False):
            return self._project_on_group_select()
        group = self.current_group.get()
        self.group_full_var.set(group)

        if group and '|' in group and group in self.grouped_parts:
            info = self._group_info(group)
            self.sheet_size_info_var.set(self._sheet_size_caption(info))
            if not group.startswith("Вставлено вручную"):
                self.subfolder_name.set(info['folder_code'])
                proj = self.project_name.get().strip()
                self.target_rns_dir.set(os.path.join(self.base_copy_dir.get().strip(), proj))
                self.target_rns_name.set(self._rns_name_for_group(proj, info))
        else:
            self.sheet_size_info_var.set("Размер листа для RNS: не определён")
        self._update_rns_preview()

        self.refresh_tree()



    def browse_local_sym_dir(self):
        initial = self.local_sym_dir.get() or config_store.BASE_DIR
        path = filedialog.askdirectory(title="Дополнительная папка с SYM-файлами", initialdir=initial)
        if not path:
            return
        self.local_sym_dir.set(path)
        self.rescan_local_sym()
        self._persist()
        self.apply_server_links()

    def clear_local_sym_dir(self):
        self.local_sym_dir.set("")
        self.local_sym_index = {}
        self.local_sym_info.set("")
        self._persist()
        self.apply_server_links()
        self.refresh_tree()

    def rescan_local_sym(self):
        folder = self.local_sym_dir.get()
        self.local_sym_index = {}
        if not folder or not os.path.isdir(folder):
            self.local_sym_info.set("папка не найдена" if folder else "")
            return 0
        found = 0
        for name in os.listdir(folder):
            if not name.lower().endswith(".sym"):
                continue
            stem = os.path.splitext(name)[0]
            code = naming.digits_code(stem)
            if not code:
                continue
            lookup = ('A ' if naming.is_lettered_code(stem) else '') + code
            keys = {sym_names.canon_code(stem).lower(), sym_names.canon_code(lookup).lower()}
            for key in keys:
                self.local_sym_index.setdefault(key, []).append(os.path.join(folder, name))
            found += 1
        self.local_sym_info.set("SYM в доп. папке: %d" % found)
        return found


    def _save_settings_click(self):
        if getattr(self, '_project_workflow', False):
            import project_settings
            return project_settings.apply_settings(self)
        if not self._check_rules_or_warn():
            return
        self._persist()
        self._update_template_info()
        self._update_rns_preview()
        messagebox.showinfo("Настройки", "Настройки сохранены.")

    def browse_search_dir(self):
        d = filedialog.askdirectory(initialdir=self.search_drive.get())
        if d: self.search_drive.set(d)

    def browse_base_dir(self):
        d = filedialog.askdirectory(initialdir=self.base_copy_dir.get())
        if d: self.base_copy_dir.set(d)

    def browse_target_dir(self):
        d = filedialog.askdirectory(initialdir=self.target_rns_dir.get())
        if d:
            if getattr(self, '_project_workflow', False):
                return self._project_choose_root(d)
            self.target_rns_dir.set(d)
            self._update_rns_preview()

    def browse_check_folder(self):
        initial = self.check_folder.get().strip() or self.base_copy_dir.get().strip()
        d = filedialog.askdirectory(initialdir=initial)
        if d:
            if getattr(self, '_project_workflow', False):
                return self._project_choose_root(d)
            self.check_folder.set(d)

    def set_check_folder_current(self):
        if getattr(self, '_project_workflow', False):
            self.check_folder.set(self._project_root())
            return
        self.check_folder.set(os.path.join(self.base_copy_dir.get().strip(), self.project_name.get().strip()))

    def _cancel_catalog_timer(self):
        token = self._catalog_after_id
        self._catalog_after_id = None
        if token is not None:
            try:
                self.after_cancel(token)
            except (tk.TclError, RuntimeError):
                pass

    def _catalog_poll_delay(self):
        try:
            seconds = int(self.cfg.get('sym_auto_update_interval', 21600))
        except (TypeError, ValueError):
            seconds = 21600
        return max(15, seconds) * 1000

    def _schedule_catalog_refresh(self, delay=None):
        self._cancel_catalog_timer()
        if self._catalog_closed or not self.sym_auto_update_var.get():
            return
        self._catalog_after_id = self.after(
            self._catalog_poll_delay() if delay is None else delay,
            self._automatic_catalog_refresh)

    def _automatic_catalog_refresh(self):
        self._catalog_after_id = None
        if self._catalog_closed or not self.sym_auto_update_var.get():
            return
        root = self.search_drive.get().strip()
        # Do not retry a known-unavailable server on every automatic pass.
        if root and not self.index_scanning and root not in self._index_failed_roots:
            self._start_catalog_refresh(automatic=True)
        self._schedule_catalog_refresh()

    def _on_catalog_folder_changed(self, *args):
        if self._catalog_closed:
            return
        if self.index_scanning:
            self.index_stop.set()
        self._catalog_rescan_requested = bool(self.sym_auto_update_var.get())
        self._schedule_catalog_refresh(delay=750)

    def _on_catalog_auto_changed(self, *args):
        if self.sym_auto_update_var.get():
            self._schedule_catalog_refresh(delay=500)
        else:
            self._catalog_rescan_requested = False
            self._cancel_catalog_timer()
            if self.index_scanning and self._index_automatic:
                self.index_stop.set()

    def _refresh_catalog_views(self):
        self.sym_panel.refresh_catalog_view()
        if self.grouped_parts:
            self.apply_server_links()

    def _start_catalog_refresh(self, automatic=False):
        if self._catalog_closed or self.index_scanning:
            return
        search_path = self.search_drive.get().strip()
        if not search_path:
            if not automatic:
                messagebox.showwarning("База SYM", "Выберите общую папку с SYM-файлами.")
            return
        self.index_scanning = True
        self._index_automatic = automatic
        self._index_scan_root = search_path
        self._catalog_rescan_requested = False
        self.index_stop.clear()
        self.btn_update_index.config(text="ОСТАНОВИТЬ ПОПОЛНЕНИЕ", state="normal", bg=ui_style.C_DANGER)
        self.index_status_var.set("Поиск новых SYM-файлов...")
        # Directory access belongs to the worker, never to the Tk event loop.
        threading.Thread(target=self._update_index_thread, args=(search_path,), daemon=True).start()

    def update_index(self):
        if self.index_scanning:
            self.index_stop.set()
            self.btn_update_index.config(text="Останавливаю...", state="disabled")
            return
        self._start_catalog_refresh(automatic=False)

    def _index_progress(self, seen, names):
        self.index_status_var.set("Просмотрено SYM: %d (имен: %d)..." % (seen, names))

    def _update_index_done(self, new_index, err, cancelled=False):
        automatic = getattr(self, '_index_automatic', False)
        cancelled = cancelled or self.index_stop.is_set() or getattr(self, '_catalog_closed', False)
        root = getattr(self, '_index_scan_root', '')
        root_var = getattr(self, 'search_drive', None)
        if root and root_var is not None and root != root_var.get().strip():
            cancelled = True
        self.index_scanning = False
        self.index_stop.clear()
        self._index_automatic = False
        if getattr(self, '_catalog_closed', False):
            return
        self.btn_update_index.config(text="ДОБАВИТЬ НОВЫЕ ФАЙЛЫ", state="normal", bg=ui_style.C_WARNING)
        old_count = file_index.count_files(self.global_file_index)
        try:
            if cancelled:
                self.index_status_var.set("Пополнение отменено. В базе сохранено: %d файлов" % old_count)
                return
            if err:
                self.index_status_var.set("Папка недоступна. Прежняя база: %d файлов" % old_count)
                if not automatic:
                    messagebox.showerror("База SYM", "Не удалось просканировать:\n%s\n\nПрежняя база сохранена." % err)
                return
            # Merge against the current index: manual additions during the scan survive.
            merged = file_index.merge_index(self.global_file_index, new_index)
            added = max(0, file_index.count_files(merged) - old_count)
            changed = merged != self.global_file_index
            if changed and not file_index.save_index(merged):
                self.index_status_var.set("Не удалось сохранить пополнение. Прежняя база: %d файлов" % old_count)
                if not automatic:
                    messagebox.showerror("База SYM", "Не удалось сохранить новые файлы.\nПрежняя база сохранена.")
                return
            if changed:
                self.global_file_index = merged
                refresh = getattr(self, '_refresh_catalog_views', None)
                if refresh is not None:
                    refresh()
            total = file_index.count_files(self.global_file_index)
            self.index_status_var.set("В общей базе SYM: %d файлов | добавлено: %d" % (total, added))
            if not automatic:
                messagebox.showinfo("База SYM", "Пополнение завершено.\nНовых файлов: %d\nВсего в базе: %d" % (added, total))
        finally:
            if getattr(self, '_catalog_rescan_requested', False):
                self._catalog_rescan_requested = False
                self._schedule_catalog_refresh(delay=250)

    def _update_index_thread(self, search_path):
        try:
            new_index = file_index.scan_server(
                search_path, stop_event=self.index_stop,
                progress=lambda s, n: ui_call(self, self._index_progress, s, n))
        except file_index.ScanCancelled:
            ui_call(self, self._update_index_done, None, None, True)
            return
        except Exception as e:
            logging.exception("Ошибка поиска новых SYM")
            ui_call(self, self._update_index_done, None, str(e))
            return
        ui_call(self, self._update_index_done, new_index, None)






    def scan_template_presets(self):
        # Listing presets must not require write access to the program folder.
        names = []
        if os.path.isdir(config_store.TEMPLATES_DIR):
            names = [os.path.basename(f) for f in glob.glob(os.path.join(config_store.TEMPLATES_DIR, "*.rns"))]
        self.preset_combo['values'] = names
        if names:
            self.preset_combo['values'] = names
            last = self.cfg.get('last_template', '')
            if last and os.path.basename(last) in names and os.path.exists(last):
                self.preset_combo.set(os.path.basename(last))
                self.load_template_file(last)

    def on_preset_select(self, event):
        sel = self.preset_combo.get()
        if sel: self.load_template_file(os.path.join(config_store.TEMPLATES_DIR, sel))

    def load_template(self):
        fp = filedialog.askopenfilename(title="Выберите шаблон RNS", filetypes=[("RNS Files", "*.rns")])
        if fp:
            self.preset_combo.set("")
            self.load_template_file(fp)

    def load_template_file(self, filepath):
        try:
            content, enc = rns_generator.read_rns(filepath)
            self.file_content, self.template_enc, self.template_path = content, enc, filepath
            self._update_template_info()
            self._persist()
            logging.info("Загружен шаблон: %s", filepath)
        except Exception as e:
            logging.error("Ошибка чтения шаблона: %s", e)
            messagebox.showerror("Ошибка", "Не удалось прочитать шаблон:\n%s" % e)

    def pick_existing_rns(self):
        start = self.target_rns_dir.get() or self.base_copy_dir.get()
        if not os.path.isdir(start): start = config_store.BASE_DIR

        path = filedialog.askopenfilename(
            title="Выберите RNS для ПЕРЕЗАПИСИ", initialdir=start, filetypes=[("RNS Files", "*.rns")]
        )
        if path:
            self.target_rns_dir.set(os.path.dirname(path))
            self.target_rns_name.set(os.path.basename(path))
            messagebox.showinfo("Перезапись RNS", "Целевой файл:\n%s\n\nПри нажатии 'ПЕРЕЗАПИСАТЬ' он будет ПЕРЕЗАПИСАН." % path)

    def generate_rns(self):
        if getattr(self, '_project_workflow', False):
            return self._project_generate_all()
        group = self.current_group.get()
        items = self.grouped_parts.get(group) or []
        if not items:
            messagebox.showwarning("RNS", "Сначала загрузите перечень и выберите группу.")
            return
        info = self._group_info(group)
        if not info.get('sheet_size_found'):
            messagebox.showwarning("Размер листа", self._sheet_size_caption(info))
            return
        if self._first_tab_qty_errors(items):
            messagebox.showwarning("Количество", "Исправьте количества в проблемных строках Excel перед сохранением RNS.")
            self.open_link_dialog()
            return
        target_dir = self.target_rns_dir.get().strip()
        target_name = self.target_rns_name.get().strip()
        if not target_dir or not target_name:
            messagebox.showwarning("RNS", "Укажите папку и имя RNS.")
            return
        if ntpath.basename(target_name) != target_name:
            messagebox.showwarning("RNS", "В поле имени укажите только имя файла, без пути.")
            return
        try:
            rns_release.require_output_folder(target_dir)
        except ValueError as error:
            messagebox.showwarning("Папка RNS", str(error))
            return
        signature = (id(self.grouped_parts), group, target_dir, target_name,
                     self.rns_mode_var.get(), self.path_mode_var.get())
        self.btn_generate.config(state="disabled")
        started = self._begin_first_tab_check(
            on_done=lambda: self._save_checked_rns(signature), silent=True)
        if started is False:
            self.btn_generate.config(state="normal")

    def _save_checked_rns(self, signature):
        self.btn_generate.config(state="normal")
        current = (id(self.grouped_parts), self.current_group.get(),
                   self.target_rns_dir.get().strip(), self.target_rns_name.get().strip(),
                   self.rns_mode_var.get(), self.path_mode_var.get())
        if current != signature:
            messagebox.showinfo("RNS", "Перечень, группа или параметры изменились во время проверки. Повторите сохранение.")
            return
        _identity, group, target_dir, target_name, mode, path_mode = signature
        items = self.grouped_parts.get(group) or []
        info = self._group_info(group)
        try:
            target_dir = rns_release.require_output_folder(target_dir)
            plan = rns_release.prepare_release(
                items, mode, info, path_mode, target_dir, self.cfg,
                sym_parser.parse_sym_attributes, rns_logic.apply)
        except ValueError as error:
            messagebox.showerror("RNS не готов", str(error))
            return
        if plan['blocked']:
            problems = []
            for issue in plan['blocked'][:15]:
                rows = ', '.join(str(row) for row in issue['rows'])
                prefix = ('Строки %s: ' % rows) if rows else ''
                problems.append(prefix + issue['name'] + ': ' + issue['reason'])
            messagebox.showerror("RNS не готов к сохранению", '\n'.join(problems))
            return
        filename = rns_release.release_filename(target_name, mode)
        save_path = os.path.join(target_dir, filename)
        target_exists = os.path.exists(save_path)
        try:
            if target_exists:
                content, enc = rns_generator.read_rns(save_path)
            else:
                if not self.file_content:
                    messagebox.showwarning("Нет шаблона", "Выберите шаблон RNS в Настройках.")
                    return
                content, enc = self.file_content, self.template_enc
            parts_xml = rns_generator.build_parts_xml(plan['parts'])
            new_content = rns_generator.replace_parts(content, parts_xml)
            new_content = rns_generator.update_sheet_dimensions(
                new_content, info['sheet_x'], info['sheet_y'])
            new_content = rns_generator.update_project_metadata(
                new_content, ntpath.splitext(filename)[0], target_dir,
                plan['parts'][0]['material'], info['thick'])
            new_content.encode(enc)
        except (OSError, ValueError, KeyError) as error:
            messagebox.showerror("Шаблон RNS", "Не удалось подготовить RNS:\n%s\n\nИсходный файл не изменён." % error)
            return
        label = "ПРОИЗВОДСТВЕННЫЙ RNS" if mode == 'production' else "ЧЕРНОВИК — НЕ ДЛЯ ПРОИЗВОДСТВА"
        summary = ("%s\n\nПеречень: %s\nГруппа: %s\n"
                   "Позиций в перечне: %d\nПозиций в RNS: %d\n"
                   "Штук в перечне: %d\nШтук в RNS: %d\n"
                   "Пропущено проблемных позиций: %d\nРазмер листа: %s мм\n\n"
                   "Файл: %s\n%s" % (
                       label, self.last_excel_path or 'не указан', group,
                       plan['input_positions'], len(plan['parts']),
                       plan['input_qty'], plan['output_qty'], len(plan['skipped']),
                       info['sheet_size_text'], save_path,
                       'Существующий файл будет заменён.' if target_exists else 'Будет создан новый файл.'))
        if mode == 'draft':
            summary += '\n\n' + rns_release.draft_report(plan, self.last_excel_path, group)
        if not messagebox.askyesno("Проверка состава RNS", summary + '\n\nСохранить?'):
            return
        current = (id(self.grouped_parts), self.current_group.get(),
                   self.target_rns_dir.get().strip(), self.target_rns_name.get().strip(),
                   self.rns_mode_var.get(), self.path_mode_var.get())
        if current != signature:
            messagebox.showinfo("RNS", "Перечень, группа или параметры изменились во время подтверждения. Повторите сохранение.")
            return
        try:
            rns_release.require_output_folder(target_dir)
            rns_release.validate_release_sources(plan)
            rns_generator.write_rns(save_path, new_content, enc)
        except Exception as error:
            messagebox.showerror("Ошибка сохранения RNS", "%s\nФайл: %s" % (error, save_path))
            return
        messagebox.showinfo("RNS сохранён", "%s\n%s\nПозиций: %d | Штук: %d\nРазмер: %s мм" % (
            label, save_path, len(plan['parts']), plan['output_qty'], info['sheet_size_text']))

    def _project_dir_path(self):
        if getattr(self, '_project_workflow', False):
            return self._project_root()
        return os.path.join(self.base_copy_dir.get().strip(), self.project_name.get().strip())

    def _on_tab_changed(self, event=None):
        current = self.notebook.select()
        project = self._project_dir_path()
        if current == str(self.tab_check):
            if self.check_folder.get().strip() != project:
                self.check_folder.set(project)
        elif current == str(self.tab_pdf):
            self._sync_pdf_folder()
        elif current == str(self.tab_sym):
            self.sym_panel.refresh_catalog_view()

    def send_pdf_to_check(self, folder):
        if folder:
            self.check_folder.set(folder)
        self.notebook.select(self.tab_check)
        self.run_check()

    def _sync_pdf_folder(self):
        if getattr(self, '_project_workflow', False):
            self._notify_project_context()
            return
        project = os.path.join(self.base_copy_dir.get().strip(), self.project_name.get().strip())
        if os.path.isdir(project):
            self.pdf_panel.set_project_folder(project)

    def run_check(self):
        folder = self.check_folder.get().strip()
        if getattr(self, '_project_workflow', False):
            if not folder:
                messagebox.showwarning('Сверка', 'Укажите папку проекта.', parent=self)
                return
            context = self._project_context()
            root = context.get('root') or ''
            if not root or _check_context_key({'root': folder})[0] != _check_context_key(context)[0]:
                messagebox.showwarning('Сверка', 'Папка сверки отличается от текущего проекта. Сначала откройте нужный проект на первой вкладке.', parent=self)
                return
            corrected = context.get('fixed_excel')
            if not corrected or not os.path.isfile(corrected):
                messagebox.showwarning('Сверка', 'Нет точного исправленного Excel. Сохраните рабочий перечень.', parent=self)
                return
            if context.get('unsaved_changes') or context.get('project_dirty'):
                messagebox.showwarning('Сверка', 'Сначала сохраните несохранённые изменения рабочего Excel.', parent=self)
                return
            folder = os.path.abspath(root)
            self._check_request_id = getattr(self, '_check_request_id', 0) + 1
            request = _check_context_key(context) + (self._check_request_id,)
            self._active_check_request = request
            self.last_check_result = None
            for iid in self.check_tree.get_children():
                self.check_tree.delete(iid)
            self.btn_run_check.config(text='Выполняется...', state='disabled')
            self.check_info_var.set('Групповая сверка по исправленному Excel...')
            self.check_summary_var.set('')
            skip_al = bool(self.skip_al_var.get())
            import verify_grouped
            def work():
                try:
                    result = verify_grouped.compare_project(folder, corrected, context=context, skip_al=skip_al)
                    result['_request'] = request
                    ui_call(self, self._check_done, result)
                except Exception as error:
                    ui_call(self, self._check_failed, str(error), request)
            try:
                threading.Thread(target=work, daemon=True).start()
            except Exception as error:
                self._check_failed(str(error), request)
            return
        if not folder:
            messagebox.showwarning("Внимание", "Укажите папку проекта для проверки.")
            return

        rns_dir = self.target_rns_dir.get().strip()
        name_replacements = {}
        for group, items in self.grouped_parts.items():
            for it in items:
                orig = it.get("original_name")
                if orig and orig != it["part_name"]:
                    name_replacements[orig] = it["part_name"]

        self.btn_run_check.config(text="Выполняется...", state="disabled")
        self.check_info_var.set("Проверка файлов (включая подпапки)...")
        self.check_summary_var.set("")
        threading.Thread(target=self._run_check_thread, args=(folder, rns_dir, name_replacements), daemon=True).start()

    def _run_check_thread(self, folder, rns_dir, name_replacements):
        try:
            result = verify.compare_folder(folder, self.global_file_index, rns_dir, name_replacements,
                                           skip_al=self.skip_al_var.get())
        except Exception as e:
            ui_call(self, self._check_failed, str(e))
        else:
            ui_call(self, self._check_done, result)

    def copy_check_cell(self, event):
        iid = self.check_tree.identify_row(event.y)
        column = self.check_tree.identify_column(event.x)
        if not iid or not column or column == '#0':
            return 'break'
        try:
            values = self.check_tree.item(iid, 'values')
            index = int(column[1:]) - 1
            if not 0 <= index < len(values):
                return 'break'
            self.clipboard_clear()
            self.clipboard_append(str(values[index]))
        except (ValueError, tk.TclError) as error:
            logging.warning('Копирование ячейки сверки: %s', error)
        return 'break'

    def copy_check_rows(self, event=None):
        selected = self.check_tree.selection()
        if not selected:
            return 'break'
        try:
            text = '\n'.join('\t'.join(str(value) for value in self.check_tree.item(iid, 'values')) for iid in selected)
            self.clipboard_clear()
            self.clipboard_append(text)
        except tk.TclError as error:
            logging.warning('Копирование строк сверки: %s', error)
        return 'break'

    def _reset_check_result(self, reason=''):
        self.last_check_result = None
        for iid in self.check_tree.get_children():
            self.check_tree.delete(iid)
        self.check_summary_var.set('')
        if reason:
            self.check_info_var.set(reason)

    def _check_failed(self, msg, request=None):
        if getattr(self, '_catalog_closed', False):
            return
        if getattr(self, '_project_workflow', False):
            active = getattr(self, '_active_check_request', None)
            if (request and request != active) or (not request and active is not None):
                return
            current = self._project_context()
            if request and (request[:3] != _check_context_key(current) or
                            current.get('unsaved_changes') or current.get('project_dirty')):
                self._active_check_request = None
                self.btn_run_check.config(text='ВЫПОЛНИТЬ ПРОВЕРКУ', state='normal')
                self._reset_check_result('Проект изменился; повторите сверку для текущего проекта.')
                return
            self._active_check_request = None
        self.btn_run_check.config(text="ВЫПОЛНИТЬ ПРОВЕРКУ", state="normal")
        self._reset_check_result("Ошибка проверки.")
        messagebox.showerror("Ошибка проверки", msg)

    def _check_done(self, result):
        if getattr(self, '_catalog_closed', False):
            return
        if getattr(self, '_project_workflow', False):
            request = result.get('_request')
            active = getattr(self, '_active_check_request', None)
            if (request and request != active) or (not request and active is not None):
                return
            current = self._project_context()
            stale = bool(request and (request[:3] != _check_context_key(current) or
                                      current.get('unsaved_changes') or current.get('project_dirty')))
            if request and not stale:
                fingerprint = result.get('fixed_excel_fingerprint')
                try:
                    from pdf_editor import pdf_file_signature
                    stale = not fingerprint or pdf_file_signature(current.get('fixed_excel'))['sha256'] != fingerprint
                except (OSError, ValueError, TypeError):
                    stale = True
            if stale:
                self._active_check_request = None
                self.btn_run_check.config(text='ВЫПОЛНИТЬ ПРОВЕРКУ', state='normal')
                self._reset_check_result('Проект или рабочий Excel изменился; повторите сверку.')
                return
            self._active_check_request = None
            result['_check_context'] = _check_context_key(current)
        self.last_check_result = result
        self.btn_run_check.config(text="ВЫПОЛНИТЬ ПРОВЕРКУ", state="normal")

        for i in self.check_tree.get_children():
            self.check_tree.delete(i)

        for row in result['rows']:
            values = (row.get('group', '—'), row['display'], row['excel'], row['rns'], row['drg'], row['diff'], row['status'], row['sources'])
            self.check_tree.insert("", "end", values=values, tags=(row['level'],))

        s = result['summary']
        info = "Папка: %s\nExcel: %s | RNS файлов: %d | DRG файлов: %d | Запуск: %s" % (result['folder'], result['excel_file'], s['rns_files'], s['drg_files'], result['launch'] or '-')
        if result.get('issues'): info += "\nНесоответствий в перечне: %d" % len(result['issues'])
        if result.get('errors'): info += "\nОшибок сверки: %d — %s" % (len(result['errors']), '; '.join(result['errors'][:3]))
        if result.get('fix_warning'): info += "\nВНИМАНИЕ: %s" % result['fix_warning']
        summary = "Деталей: Excel=%d, RNS=%d, DRG=%d | OK=%d, предупреждения=%d, ошибки=%d" % (s['excel'], s['rns'], s['drg'], s['ok'], s['warn'], s['error'])

        self.check_info_var.set(info)
        self.check_summary_var.set(summary)

    def build_pdf_report(self):
        context = self._project_context()
        root = context.get('root')
        if not root:
            messagebox.showwarning('Отчёт', 'Укажите папку проекта.', parent=self)
            return
        request = (root, context.get('fixed_excel'), context.get('data_revision'))
        self.report_status_var.set('Чтение готовых PDF из Отчеты...')
        def work():
            try:
                result = build_project_report(root, corrected_excel=context.get('fixed_excel'), context=context)
                result['_request'] = request
                ui_call(self, self._accept_pdf_report, result)
            except Exception as error:
                ui_call(self, self.report_status_var.set, 'Ошибка отчёта: ' + str(error))
        threading.Thread(target=work, daemon=True).start()

    def _invalidate_stale_check_result(self, current, observed=None):
        key = _check_context_key(current)
        dirty = bool(current.get('unsaved_changes') or current.get('project_dirty'))
        active = getattr(self, '_active_check_request', None)
        if active and (active[:3] != key or dirty):
            self._active_check_request = None
            self.btn_run_check.config(text='ВЫПОЛНИТЬ ПРОВЕРКУ', state='normal')
        result = getattr(self, 'last_check_result', None)
        if not result:
            return
        stale = result.get('_check_context') != key or dirty
        fingerprint = result.get('fixed_excel_fingerprint')
        if not stale and fingerprint:
            # Auto-refresh must not stat/hash a network workbook on the Tk
            # thread. The accepted report carries the exact worker read and
            # its final version check. Missing proof is not a green result.
            observation = observed or {}
            stale = (_check_context_key(observation) != key or
                     observation.get('fixed_excel_fingerprint') != fingerprint)
        if stale:
            active = getattr(self, '_active_check_request', None)
            reason = '' if active and active[:3] == key else 'Проект или рабочий Excel изменился; повторите сверку.'
            self._reset_check_result(reason)

    def _accept_pdf_report(self, result):
        if getattr(self, '_catalog_closed', False):
            return
        current = self._project_context()
        if ntpath.normcase(os.path.abspath(result.get('root') or '')) != ntpath.normcase(os.path.abspath(current.get('root') or '')):
            return
        request = result.get('_request')
        if request and request != (current.get('root'), current.get('fixed_excel'), current.get('data_revision')):
            return
        if ('fixed_excel' in result and
                _check_context_key(result)[:2] != _check_context_key(current)[:2]):
            return
        if 'data_revision' in result and result.get('data_revision') != current.get('data_revision'):
            return
        panel = getattr(self, 'pdf_panel', None)
        if not request and panel is not None and panel.project_context.get('data_revision') != current.get('data_revision'):
            return
        self._invalidate_stale_check_result(current, result)
        self.report_rows = [list(result.get('headers') or REPORT_HEADERS)] + list(result.get('rows') or [])
        self._fill_report_tree()
        errors = result.get('errors') or []
        self.report_status_var.set('Готовых PDF: %d | Строк: %d%s' % (len(result.get('files') or []), len(self.report_rows) - 1,
                                   (' | ' + '; '.join(errors[:3])) if errors else ''))

    def _fill_report_tree(self):
        rows = getattr(self, 'report_rows', []) or []
        self.report_tree.set_rows(rows[1:] if rows else [])

    def copy_report_cell(self, event):
        return self.report_tree.copy_event(event)

    def save_pdf_report(self):
        rows = getattr(self, "report_rows", None)
        if not rows:
            messagebox.showinfo("Отчет", "Сначала постройте отчет.")
            return
        panel = getattr(self, "pdf_panel", None)
        folder = panel.input_dir.get() if panel else ""
        initial = folder or ""
        path = filedialog.asksaveasfilename(
            initialdir=initial, initialfile="Отчет.xlsx", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")])
        if not path:
            return
        try:
            from pdf_report import write_xlsx
            write_xlsx(path, rows)
            messagebox.showinfo("Отчет", "Сохранено:\n%s" % path)
        except Exception as e:
            messagebox.showerror("Отчет", "Не удалось сохранить:\n%s" % e)




    def organize_nc(self):
        project_folder = self.check_folder.get().strip()
        if not project_folder or not os.path.isdir(project_folder):
            messagebox.showwarning("Внимание", "Укажите папку проекта (поле в блоке 5).")
            return
        base_dir = project_folder
        self.btn_organize_nc.config(text="Выполняется...", state="disabled")
        threading.Thread(target=self._organize_nc_thread, args=(project_folder, base_dir), daemon=True).start()

    def _organize_nc_thread(self, project_folder, base_dir):
        try: res = nc_organizer.organize_nc_files(project_folder, base_dir)
        except Exception as e: ui_call(self, self._organize_done, None, str(e))
        else: ui_call(self, self._organize_done, res, None)

    def _organize_done(self, res, err):
        self.btn_organize_nc.config(text="НАЙТИ NC И РАЗЛОЖИТЬ ПО СТАНКАМ", state="normal")
        if err:
            messagebox.showerror("Ошибка", "Не удалось разложить NC:\n%s" % err)
            return

        by_machine = {}
        for c in res['copied']: by_machine[c['machine']] = by_machine.get(c['machine'], 0) + 1

        txt = "Скопировано NC: %d (%s)" % (len(res['copied']), ", ".join("%s: %d" % (k, by_machine[k]) for k in sorted(by_machine)) or "нет файлов")
        if res.get('overwritten'): txt += " | перезаписано: %d" % len(res['overwritten'])
        if res['skipped']: txt += " | ошибок: %d" % len(res['skipped'])
        txt += "\nКуда: %s" % res['prog_root']
        self.nc_info_var.set(txt)