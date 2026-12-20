import copy
import json
import logging
import ui_style
import os
import re
import threading
import time
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import fitz
from PIL import Image, ImageTk

import config_store
from pdf_editor import (
    DEFAULT_PREFIX_MAP, DEFAULT_RULES, DEFAULT_STANDARDS,
    build_full_text, clear_parse_cache, determine_suffix, get_sort_key,
    is_standard_size, open_pdf, overlay_parameters_on_pdf, parse_pdf_data,
    parse_pdf_parts, pdf_file_signature,
)
from pdf_report import (
    REPORT_HEADERS, REPORT_NAME, build_project_report, describe_project_pdf,
    match_pdf_group, normalize_project_root, plan_pdf_outputs,
    prepare_project_context, reports_folder, scan_project_pdfs, write_xlsx,
)
from material_rules import material_metadata
from report_table import ReportTable
import print_adapter
import quantity_validation
from ui_safe import ui_call

try:
    RESAMPLE_LANCZOS = Image.Resampling.LANCZOS
except AttributeError:
    RESAMPLE_LANCZOS = Image.LANCZOS


class PdfPanel(ttk.Frame):
    def __init__(self, master, cfg):
        super().__init__(master)
        self.cfg = cfg
        self.s = cfg
        self.root = self

        self.s.setdefault("sheet_rules", [list(r) for r in DEFAULT_RULES])
        self.s.setdefault("standard_sizes", [list(r) for r in DEFAULT_STANDARDS])
        self.s.setdefault("prefix_map", [list(r) for r in DEFAULT_PREFIX_MAP])
        if not self.s.get("font_path") or not os.path.exists(self.s["font_path"]):
            self.s["font_path"] = r"C:\Windows\Fonts\arial.ttf"

        self.font_files = []
        self.font_names = []
        self.font_map = {}
        self.load_font_list()
        self.ensure_font_in_list(self.s["font_path"])

        self.drag_data = {"target": None, "id": None, "last_x": 0, "last_y": 0}
        self._project_cb = None
        self._project_folder_changed_cb = None
        self._project_excel_changed_cb = None
        self._report_changed_cb = None
        self.project_context = {}
        self._resolved_context = {}
        self.report_result = {"headers": list(REPORT_HEADERS), "rows": [], "errors": [], "files": []}
        self.processed_files = []
        self._report_window = None
        self._report_table = None
        self._loading = False
        self._poll_id = None
        self._scan_signature = None
        self._file_worker_request = None
        self._pending_file_load = None
        self._poll_error = ''
        self._load_failed = False
        self._closed = False
        self._preview_request_id = 0
        self._preview_worker_request = None
        self._pending_preview = None
        self._last_excel_text = ''
        self._pending_context = None
        self.printing = False
        self.print_backend = None
        self.print_stop_event = threading.Event()
        self._print_request_id = 0
        self.input_dir = tk.StringVar(value=normalize_project_root(self.s.get("pdf_last_dir", "")))
        self.text_suffix_var = tk.StringVar(value="лист")
        self.film_var = tk.BooleanVar(value=False)
        self.material_var = tk.StringVar(value="")
        self.size_var = tk.BooleanVar(value=False)
        self.extra_var = tk.StringVar(value="")
        self.materials_list = self.load_materials()
        self.extras_list = self.load_extras()
        self.pdf_files = []
        self.file_data = {}
        self.current_filename = None
        self.scale_ratio = 1.0
        self.excel_map = {}
        self.report_rows = []
        self.set_win = None
        self.set_refreshers = []
        self.load_token = 0
        self.processing = False
        self.stop_event = threading.Event()

        self.create_widgets()
        self.sync_font_controls()
        if self.input_dir.get():
            self.load_file_list()
        self._schedule_poll()

    def save_settings(self):
        top = self.winfo_toplevel()
        if getattr(top, "_config_error", ""):
            logging.warning("Настройки PDF не сохранены: при старте файл настроек был повреждён. Исправьте его и перезапустите программу.")
            return False
        self.s["pdf_last_dir"] = normalize_project_root(
            getattr(self, "project_context", {}).get("root") or self.input_dir.get())
        persist = getattr(top, "_persist", None)
        if callable(persist):
            return persist()  # Shared controller owns startup-error/committed-root guards.
        return config_store.save_config(self.s)

    def s_int(self, key, default):
        try:
            return int(self.s.get(key, default))
        except Exception:
            return default

    def s_float(self, key, default):
        try:
            return float(self.s.get(key, default))
        except Exception:
            return default

    def safe_int_var(self, var, default):
        try:
            return int(var.get())
        except Exception:
            return default

    def safe_float_var(self, var, default):
        try:
            return float(var.get())
        except Exception:
            return default

    def load_font_list(self):
        font_dir = r"C:\Windows\Fonts"
        files = []
        if os.path.isdir(font_dir):
            try:
                for name in sorted(os.listdir(font_dir)):
                    if name.lower().endswith((".ttf", ".otf")):
                        files.append(os.path.join(font_dir, name))
            except Exception:
                pass
        df = os.path.join(font_dir, "arial.ttf")
        if os.path.exists(df) and df not in files:
            files.insert(0, df)
        self.font_files = files
        self.font_names = [os.path.basename(p) for p in files]
        self.font_map = dict(zip(self.font_names, self.font_files))

    def ensure_font_in_list(self, path):
        if not path:
            return
        base = os.path.basename(path)
        if base not in self.font_map:
            self.font_files.append(path)
            self.font_names.append(base)
            self.font_map[base] = path

    def load_materials(self):
        defaults = ["ст3", "304 нерж.", "08Х18Н10 нерж.", "316 нерж.", "321 нерж.",
                    "Китайская нерж.", "оцинк.", "алюм.", "медь", "луж."]
        return config_store.load_json_list(config_store.MATERIALS_FILE, defaults)

    def load_extras(self):
        defaults = ["прочее"]
        return config_store.load_json_list(config_store.EXTRAS_FILE, defaults)

    def save_materials_file(self):
        config_store.save_json_list(config_store.MATERIALS_FILE, self.materials_list)

    def save_extras_file(self):
        config_store.save_json_list(config_store.EXTRAS_FILE, self.extras_list)

    def get_font_family(self):
        base = os.path.basename(self.s["font_path"])
        return os.path.splitext(base)[0] if base else "Arial"

    def get_radius(self):
        return max(6.0, float(self.s_int("circle_radius", 12)))

    def sync_font_controls(self):
        if not hasattr(self, "set_font_cb"):
            return
        self.set_font_cb["values"] = self.font_names
        base = os.path.basename(self.s["font_path"])
        if base in self.font_names:
            self.set_font_cb.set(base)
        elif self.font_names:
            self.set_font_cb.set(self.font_names[0])
            self.s["font_path"] = self.font_map.get(self.set_font_cb.get(), self.s["font_path"])

    def create_widgets(self):
        ui_style.heading(self.root, "Карты раскроя (PDF)",
                         "Сохранение карты, обработка всех PDF, отчет и печать обработанных карт.")
        self._create_pdf_action_bar()
        body = tk.Frame(self.root, bg=ui_style.C_BG)
        body.pack(fill="both", expand=True)
        left_shell = tk.Frame(body, width=430, bg=ui_style.C_BG)
        left_shell.pack(side="left", fill="y", padx=8, pady=8)
        left_shell.pack_propagate(False)
        self._pdf_options_canvas = tk.Canvas(left_shell, width=410, height=1, highlightthickness=0,
                                              bg=ui_style.C_BG, yscrollincrement=24)
        options_scroll = ttk.Scrollbar(left_shell, orient="vertical", command=self._pdf_options_canvas.yview)
        options_scroll.pack(side="right", fill="y")
        self._pdf_options_canvas.pack(side="left", fill="both", expand=True)
        self._pdf_options_canvas.configure(yscrollcommand=options_scroll.set)
        left = tk.Frame(self._pdf_options_canvas, bg=ui_style.C_BG)
        self._pdf_options_frame = left
        self._pdf_options_wrapped = []
        self._pdf_options_window = self._pdf_options_canvas.create_window((0, 0), window=left, anchor="nw")
        left.bind("<Configure>", lambda event: self._pdf_options_canvas.configure(
            scrollregion=self._pdf_options_canvas.bbox("all")))
        self._pdf_options_canvas.bind("<Configure>", self._resize_pdf_options)
        self._pdf_options_canvas.bind("<MouseWheel>", self._scroll_pdf_options)
        options_scroll.bind("<MouseWheel>", self._scroll_pdf_options)
        right = tk.Frame(body, bg=ui_style.C_BORDER)
        right.pack(side="right", fill="both", expand=True, padx=8, pady=8)

        pr = tk.LabelFrame(left, text="1.  Папка проекта",
                      font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        pr.pack(fill="x", pady=(0, 6))
        r = tk.Frame(pr)
        r.pack(fill="x", pady=1)
        self.project_entry = tk.Entry(r, textvariable=self.input_dir, width=40)
        self.project_entry.pack(side="left", fill="x", expand=True, padx=(0, 4))
        self.project_entry.bind("<Return>", lambda event: self.choose_project_folder(self.input_dir.get()))
        tk.Button(r, text="Обзор...", command=self.browse_input).pack(side="left")
        r = tk.Frame(pr)
        r.pack(fill="x", pady=(3, 0))
        tk.Button(r, text="Текущая папка проекта",
                  command=self.set_current_project).pack(side="left")
        tk.Button(r, text="Исправленный Excel...", command=self.browse_corrected_excel).pack(side="left", padx=4)
        tk.Label(pr, text="Исходные PDF — в корне; результаты — в Отчеты. Повторно не обрабатываются.",
                 fg=ui_style.C_MUTED, wraplength=410, justify="left").pack(anchor="w", pady=2)
        tk.Label(left, text="Исходные PDF (план имен результатов):").pack(anchor="w")
        self.listbox = tk.Listbox(left, height=6, exportselection=False,
                                  selectbackground=ui_style.C_PRIMARY, selectforeground="white")
        self.listbox.pack(fill="x", pady=(0, 4))
        self.listbox.bind("<<ListboxSelect>>", self.on_file_select)
        self.current_label = tk.Label(left, text="Текущий файл: не выбран",
                                      fg=ui_style.C_PRIMARY, bg=ui_style.C_BG,
                                      font=ui_style.FONT_BASE,
                                      wraplength=420, justify="left", anchor="w")
        self.current_label.pack(fill="x", pady=(0, 2))
        self.excel_label = tk.Label(left, text="Excel: не загружен", fg=ui_style.C_MUTED,
                                    wraplength=420, justify="left", anchor="w")
        self.excel_label.pack(fill="x", pady=(0, 6))

        tf = tk.LabelFrame(left, text="2.  Основной суффикс",
                      font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        tf.pack(fill="x", pady=2)
        for val, txt in [("лист", "лист / листа / листов"),
                         ("обрезь", "обрезь / обрези / обрезей"),
                         ("обрезь подобрать", "обрезь подобрать")]:
            tk.Radiobutton(tf, text=txt, variable=self.text_suffix_var, value=val,
                           command=lambda v=val: self.select_suffix(v)).pack(anchor="w")

        of = tk.LabelFrame(left, text="3.  Дополнительные приписки",
                      font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        of.pack(fill="x", pady=4)
        tk.Checkbutton(of, text="1. Добавить 'без пленки'", variable=self.film_var,
                       command=self.on_option_change).pack(anchor="w")
        mf = tk.Frame(of)
        mf.pack(fill="x", pady=2)
        self.mat_label = tk.Label(mf, text="2. Мат-л (авто / вручную):", fg=ui_style.C_MUTED, anchor="w")
        self.mat_label.pack(side="left")
        self.material_cb = ttk.Combobox(mf, textvariable=self.material_var, values=self.materials_list, width=19)
        self.material_cb.pack(side="left", fill="x", expand=True, padx=4)
        self.material_cb.bind("<<ComboboxSelected>>", lambda event: self.on_option_change())
        self.material_cb.bind("<KeyRelease>", lambda event: self.on_option_change())
        tk.Button(of, text="Указать группу карты вручную...", command=self.choose_current_group).pack(anchor="w", pady=2)
        tk.Checkbutton(of, text="3. Добавить 'Размер листа!' (авто для нестандартных листов)",
                       variable=self.size_var, command=self.on_option_change).pack(anchor="w")
        ef = tk.Frame(of)
        ef.pack(fill="x", pady=2)
        tk.Label(ef, text="4. Прочее:").pack(side="left")
        self.extra_cb = ttk.Combobox(ef, textvariable=self.extra_var, values=self.extras_list)
        self.extra_cb.pack(side="left", fill="x", expand=True, padx=4)
        self.extra_cb.bind("<<ComboboxSelected>>", lambda e: self.on_option_change())
        self.extra_cb.bind("<KeyRelease>", lambda e: self.on_option_change())
        tk.Button(ef, text="+", width=3, command=self.save_new_extra).pack(side="left")

        lf = tk.LabelFrame(left, text="4.  Линии отреза",
                      font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        lf.pack(fill="x", pady=4)
        tk.Button(lf, text="+ Горизонтальная  -", command=self.add_h_line,
                  font=ui_style.FONT_BASE, bg=ui_style.C_BG_ALT).pack(fill="x", pady=2, padx=4)
        tk.Button(lf, text="+ Вертикальная  |", command=self.add_v_line,
                  font=ui_style.FONT_BASE, bg=ui_style.C_BG_ALT).pack(fill="x", pady=2, padx=4)
        tk.Button(lf, text="Очистить все линии", command=self.clear_lines,
                  font=ui_style.FONT_BASE, bg=ui_style.C_BG_ALT,
                  fg=ui_style.C_DANGER).pack(fill="x", pady=2, padx=4)

        tk.Label(left, text="Сохранение текущей карты и обработка всех файлов выполняются кнопками сверху.\n"
                            "Результаты сохраняются в Отчеты, исходные PDF не изменяются.",
                 fg=ui_style.C_MUTED, wraplength=400, justify="left").pack(anchor="w", pady=4)

        tk.Label(right, text="Предпросмотр: тяните за кружок или за текст").pack(anchor="w")
        self.canvas = tk.Canvas(right, bg="white", cursor="crosshair")
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", self.on_canvas_resize)
        self.canvas.bind("<Motion>", self.on_mouse_hover)
        self.canvas.bind("<ButtonPress-1>", self.on_drag_start)
        self.canvas.bind("<B1-Motion>", self.on_drag_motion)
        self.canvas.bind("<ButtonRelease-1>", self.on_drag_stop)
        self._bind_pdf_options_wheel(self._pdf_options_frame)

    def _create_pdf_action_bar(self):
        self._pdf_action_bar = tk.Frame(self.root, bg=ui_style.C_BG)
        self._pdf_action_bar.pack(fill="x", padx=8, pady=(2, 4))
        actions = (
            ("save_current_btn", "Сохранить текущую карту", self.process_single, "primary"),
            ("process_all_btn", "Обработать ВСЕ карты", self.process_batch, "success"),
            ("save_report_btn", "Сохранить отчет", self.save_current_report, "normal"),
            ("show_report_btn", "Показать отчет", self.make_report, "normal"),
            ("print_btn", "Печать ВСЕХ обработанных PDF", self.print_all_processed, "info"),
            ("cancel_btn", "Остановить обработку PDF", self.cancel_processing, "danger"),
        )
        for index, (name, text, command, kind) in enumerate(actions):
            button = ui_style.button(self._pdf_action_bar, text, command, kind=kind)
            button.configure(wraplength=300)
            button.grid(row=index // 3, column=index % 3, sticky="ew", padx=3, pady=2)
            setattr(self, name, button)
        self.cancel_btn.configure(state="disabled")
        for column in range(3):
            self._pdf_action_bar.columnconfigure(column, weight=1, uniform="pdf-actions")
        tk.Label(self._pdf_action_bar, text="PDF сохраняются в Отчеты. Печатаются все обработанные карты. "
                                            "При обработке Стоп завершает текущий PDF; при печати отменяет задание и оставшиеся файлы.",
                 fg=ui_style.C_MUTED, font=ui_style.FONT_BASE, anchor="w", justify="left",
                 wraplength=1100).grid(row=2, column=0, columnspan=3, sticky="ew", padx=3, pady=(2, 0))

    def _bind_pdf_options_wheel(self, widget):
        if widget is not self.listbox:
            widget.bind("<MouseWheel>", self._scroll_pdf_options, add="+")
            widget.bind("<Button-4>", self._scroll_pdf_options, add="+")
            widget.bind("<Button-5>", self._scroll_pdf_options, add="+")
        if widget.winfo_class() in ("Label", "Checkbutton"):
            self._pdf_options_wrapped.append(widget)
        for child in widget.winfo_children():
            self._bind_pdf_options_wheel(child)

    def _resize_pdf_options(self, event):
        self._pdf_options_canvas.itemconfigure(self._pdf_options_window, width=max(1, event.width))
        for widget in self._pdf_options_wrapped:
            padding = 38 if widget.winfo_class() == "Checkbutton" else 14
            widget.configure(wraplength=max(160, event.width - padding))

    def _scroll_pdf_options(self, event):
        widget = getattr(event, "widget", None)
        if widget is self.listbox:
            return
        if widget is not None and widget.winfo_class() == "TCombobox" and self.focus_get() is widget:
            return
        number = getattr(event, "num", None)
        delta = getattr(event, "delta", 0)
        step = -1 if number == 4 else 1 if number == 5 else (-1 if delta > 0 else 1 if delta < 0 else 0)
        if step:
            self._pdf_options_canvas.yview_scroll(step, "units")
            return "break"

    def save_current_report(self):
        if (self.processing or self._loading or self.printing
                or getattr(self, '_preview_worker_request', None) is not None):
            messagebox.showwarning("Занято", "Дождитесь окончания текущей операции.")
            return
        if self.make_report(show=False) is None:
            messagebox.showwarning("Отчет", "Сначала выберите корень проекта.")
            return
        self.save_report_default()


    def build_settings(self, fr):
        self.set_win = fr.winfo_toplevel()
        self.set_refreshers = []

        def rowf(parent):
            f = tk.Frame(parent)
            f.pack(fill="x", pady=2, padx=4)
            return f

        def spin(parent, label, var, frm, to, inc=None, fmt=None):
            tk.Label(parent, text=label, anchor="w").pack(side="left")
            kw = dict(from_=frm, to=to, width=6, textvariable=var,
                      command=self.on_settings_spin_change)
            if inc is not None:
                kw["increment"] = inc
            if fmt:
                kw["format"] = fmt
            sp = tk.Spinbox(parent, **kw)
            sp.pack(side="left", padx=(2, 10))
            sp.bind("<FocusOut>", self.on_settings_spin_change)
            return sp

        f1 = tk.LabelFrame(fr, text="Шрифт, штамп и кружок",
                        font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        f1.pack(fill="x", padx=6, pady=4)
        r = rowf(f1)
        tk.Label(r, text="Шрифт:").pack(side="left")
        self.set_font_cb = ttk.Combobox(r, state="readonly", width=26)
        self.set_font_cb.pack(side="left", padx=(4, 6))
        self.set_font_cb.bind("<<ComboboxSelected>>", self.on_set_font_change)
        tk.Button(r, text="Файл...", command=self.browse_font).pack(side="left")
        r = rowf(f1)
        self.v_fs_num = tk.IntVar(value=self.s_int("font_size_num", 14))
        self.v_fs_text = tk.IntVar(value=self.s_int("font_size_text", 12))
        spin(r, "Номер, pt:", self.v_fs_num, 6, 72)
        spin(r, "Текст, pt:", self.v_fs_text, 6, 72)
        r = rowf(f1)
        self.v_stamp_x = tk.IntVar(value=self.s_int("stamp_x", 150))
        self.v_stamp_y = tk.IntVar(value=self.s_int("stamp_y", 150))
        spin(r, "Штамп X:", self.v_stamp_x, 0, 3000)
        spin(r, "Y:", self.v_stamp_y, 0, 3000)
        r = rowf(f1)
        self.v_circ_r = tk.IntVar(value=self.s_int("circle_radius", 12))
        self.v_circ_w = tk.DoubleVar(value=self.s_float("circle_width", 1.2))
        spin(r, "Радиус кружка:", self.v_circ_r, 6, 60)
        spin(r, "Толщина обводки:", self.v_circ_w, 0.5, 6.0, inc=0.5, fmt="%.1f")
        self.sync_font_controls()

        f2 = tk.LabelFrame(fr, text="Размеры листов и суффиксы",
                        font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        f2.pack(fill="x", padx=6, pady=4)
        tk.Label(f2, text="Правило: размер (±2 мм) => суффикс:", anchor="w").pack(fill="x", padx=4)
        self.rules_lb = tk.Listbox(f2, height=6, exportselection=False)
        self.rules_lb.pack(fill="x", padx=4, pady=2)
        r = rowf(f2)
        tk.Label(r, text="Ширина:").pack(side="left")
        self.v_rule_w = tk.Entry(r, width=8); self.v_rule_w.pack(side="left", padx=(2, 8))
        tk.Label(r, text="Высота:").pack(side="left")
        self.v_rule_h = tk.Entry(r, width=8); self.v_rule_h.pack(side="left", padx=(2, 8))
        self.v_rule_suffix = tk.StringVar(value="лист")
        ttk.Combobox(r, textvariable=self.v_rule_suffix, state="readonly", width=16,
                     values=["лист", "обрезь", "обрезь подобрать"]).pack(side="left")
        r = rowf(f2)
        tk.Button(r, text="Добавить", command=self.add_rule).pack(side="left", padx=(0, 6))
        tk.Button(r, text="Заменить", command=self.replace_rule).pack(side="left", padx=(0, 6))
        tk.Button(r, text="Удалить", command=self.delete_rule).pack(side="left")
        tk.Label(f2, text="Стандартные листы (для них и для обрези галка размера НЕ ставится):",
                 anchor="w").pack(fill="x", padx=4, pady=(4, 0))
        self.std_lb = tk.Listbox(f2, height=3, exportselection=False)
        self.std_lb.pack(fill="x", padx=4, pady=2)
        r = rowf(f2)
        tk.Label(r, text="Ширина:").pack(side="left")
        self.v_std_w = tk.Entry(r, width=8); self.v_std_w.pack(side="left", padx=(2, 8))
        tk.Label(r, text="Высота:").pack(side="left")
        self.v_std_h = tk.Entry(r, width=8); self.v_std_h.pack(side="left", padx=(2, 8))
        tk.Button(r, text="Добавить", command=self.add_standard).pack(side="left", padx=(0, 6))
        tk.Button(r, text="Удалить", command=self.delete_standard).pack(side="left")
        r = rowf(f2)
        self.v_autosize = tk.BooleanVar(value=bool(self.s.get("auto_size_nonstandard", True)))
        tk.Checkbutton(r, text="Авто-галка размера для нестандартных ЛИСТОВ",
                       variable=self.v_autosize,
                       command=self.on_autosize_change).pack(side="left")
        tk.Button(r, text="Пересчитать список", command=self.recalc_all).pack(side="left", padx=(10, 0))
        r = rowf(f2)
        self.v_excel_auto = tk.BooleanVar(value=bool(self.s.get("excel_auto", True)))
        tk.Checkbutton(r, text="Автоподстановка материала и 'без пленки' из Excel перечня",
                       variable=self.v_excel_auto,
                       command=self.on_excel_auto_change).pack(side="left")

        f3 = tk.LabelFrame(fr, text="Пустые страницы",
                        font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        f3.pack(fill="x", padx=6, pady=4)
        r = rowf(f3)
        self.v_remove_blank = tk.BooleanVar(value=bool(self.s.get("remove_blank_pages", True)))
        tk.Checkbutton(r, text="Удалять пустые страницы (кроме первой)",
                       variable=self.v_remove_blank,
                       command=self.on_blank_toggle).pack(side="left")
        r = rowf(f3)
        self.v_blank_px = tk.IntVar(value=self.s_int("blank_pixel_threshold", 250))
        self.v_blank_blocks = tk.IntVar(value=self.s_int("blank_max_blocks", 3))
        self.v_blank_area = tk.IntVar(value=self.s_int("blank_max_area_pct", 6))
        spin(r, "Порог белизны:", self.v_blank_px, 200, 255)
        spin(r, "Блоков текста:", self.v_blank_blocks, 0, 10)
        spin(r, "Площадь, %:", self.v_blank_area, 0, 50)

        f4 = tk.LabelFrame(fr, text="Префикс файла по материалу",
                        font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        f4.pack(fill="x", padx=6, pady=4)
        self.prefix_lb = tk.Listbox(f4, height=3, exportselection=False)
        self.prefix_lb.pack(fill="x", padx=4, pady=2)
        r = rowf(f4)
        tk.Label(r, text="Слово:").pack(side="left")
        self.v_pf_kw = tk.Entry(r, width=10); self.v_pf_kw.pack(side="left", padx=(2, 8))
        tk.Label(r, text="Префикс:").pack(side="left")
        self.v_pf_val = tk.Entry(r, width=6); self.v_pf_val.pack(side="left", padx=(2, 8))
        tk.Button(r, text="Добавить", command=self.add_prefix).pack(side="left", padx=(0, 6))
        tk.Button(r, text="Удалить", command=self.delete_prefix).pack(side="left")
        r = rowf(f4)
        tk.Label(r, text="По умолчанию:").pack(side="left")
        self.v_def_prefix = tk.StringVar(value=str(self.s.get("default_prefix", "2.0")))
        tk.Entry(r, width=6, textvariable=self.v_def_prefix).pack(side="left", padx=(2, 6))
        tk.Button(r, text="Сохранить", command=self.on_default_prefix_change).pack(side="left")

        self._list_editor(fr, "Список материалов (пункт 2)",
                          lambda: self.materials_list, self._mat_change)
        self._list_editor(fr, "Список приписок 'Прочее' (пункт 4)",
                          lambda: self.extras_list, self._extra_change)

        f7 = tk.LabelFrame(fr, text="Прочее",
                        font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        f7.pack(fill="x", padx=6, pady=(4, 10))
        r = rowf(f7)
        tk.Label(r, text="Подпапка результатов:").pack(side="left")
        self.v_outdir = tk.StringVar(value="Отчеты")
        tk.Entry(r, width=14, textvariable=self.v_outdir, state="readonly").pack(side="left", padx=(2, 6))
        tk.Label(r, text="Всегда непосредственно в корне проекта").pack(side="left")

        self.refresh_rules_lb()
        self.refresh_std_lb()
        self.refresh_prefix_lb()
    def _list_editor(self, parent, title, get_list, on_change):
        lf = tk.LabelFrame(parent, text=title,
                        font=ui_style.FONT_TITLE, fg=ui_style.C_PRIMARY)
        lf.pack(fill="x", padx=6, pady=4)
        box = tk.Frame(lf)
        box.pack(fill="x", padx=4, pady=4)
        lb = tk.Listbox(box, height=4, exportselection=False)
        lb.pack(side="left", fill="x", expand=True)
        btns = tk.Frame(box)
        btns.pack(side="left", padx=(6, 0))
        en = tk.Entry(btns, width=18)
        en.pack(pady=(0, 4))

        def refresh():
            lb.delete(0, tk.END)
            for it in get_list():
                lb.insert(tk.END, it)

        def add():
            v = en.get().strip()
            if not v:
                return
            on_change("add", v, lb.curselection())
            refresh()
            en.delete(0, tk.END)

        def dele():
            sel = lb.curselection()
            if sel:
                on_change("del", None, sel)
                refresh()

        tk.Button(btns, text="Добавить", command=add).pack(fill="x", pady=2)
        tk.Button(btns, text="Удалить", command=dele).pack(fill="x", pady=2)
        refresh()
        self.set_refreshers.append(refresh)

    def _mat_change(self, action, value, sel):
        if action == "add":
            if value not in self.materials_list:
                self.materials_list.append(value)
                self.save_materials_file()
        else:
            if sel:
                self.materials_list.pop(sel[0])
                self.save_materials_file()

    def _extra_change(self, action, value, sel):
        if action == "add":
            if value not in self.extras_list:
                self.extras_list.append(value)
                self.save_extras_file()
                self.extra_cb["values"] = self.extras_list
        else:
            if sel:
                self.extras_list.pop(sel[0])
                self.save_extras_file()
                self.extra_cb["values"] = self.extras_list

    def refresh_settings_lists(self):
        if self.set_win is not None and self.set_win.winfo_exists():
            for fn in self.set_refreshers:
                try:
                    fn()
                except Exception:
                    pass

    def on_settings_spin_change(self, event=None):
        pairs = [("font_size_num", "v_fs_num", 14, False),
                 ("font_size_text", "v_fs_text", 12, False),
                 ("stamp_x", "v_stamp_x", 150, False),
                 ("stamp_y", "v_stamp_y", 150, False),
                 ("circle_radius", "v_circ_r", 12, False),
                 ("circle_width", "v_circ_w", 1.2, True),
                 ("blank_pixel_threshold", "v_blank_px", 250, False),
                 ("blank_max_blocks", "v_blank_blocks", 3, False),
                 ("blank_max_area_pct", "v_blank_area", 6, False)]
        for key, vname, dflt, is_float in pairs:
            var = getattr(self, vname, None)
            if var is None:
                continue
            if is_float:
                self.s[key] = self.safe_float_var(var, dflt)
            else:
                self.s[key] = self.safe_int_var(var, dflt)
        self.save_settings()
        self.update_preview()

    def on_set_font_change(self, event=None):
        sel = self.set_font_cb.get().strip()
        if sel in self.font_map:
            self.s["font_path"] = self.font_map[sel]
            self.save_settings()
            self.update_preview()

    def browse_font(self):
        initial = r"C:\Windows\Fonts"
        if self.s["font_path"] and os.path.exists(self.s["font_path"]):
            initial = os.path.dirname(self.s["font_path"])
        path = filedialog.askopenfilename(initialdir=initial,
                                          filetypes=[("Шрифты", "*.ttf *.otf"), ("Все файлы", "*.*")])
        if path:
            self.ensure_font_in_list(path)
            self.s["font_path"] = path
            self.sync_font_controls()
            self.save_settings()
            self.update_preview()

    def on_autosize_change(self):
        self.s["auto_size_nonstandard"] = bool(self.v_autosize.get())
        self.save_settings()

    def on_excel_auto_change(self):
        self.s["excel_auto"] = bool(self.v_excel_auto.get())
        self.save_settings()

    def on_blank_toggle(self):
        self.s["remove_blank_pages"] = bool(self.v_remove_blank.get())
        self.save_settings()

    def on_default_prefix_change(self):
        self.s["default_prefix"] = self.v_def_prefix.get().strip() or "2.0"
        self.save_settings()

    def on_outdir_change(self):
        self.s["output_subdir"] = self.v_outdir.get().strip() or "отчеты"
        self.save_settings()

    def read_rule_fields(self):
        try:
            w = float(self.v_rule_w.get().replace(",", ".").strip())
            h = float(self.v_rule_h.get().replace(",", ".").strip())
            s = self.v_rule_suffix.get()
            if w <= 0 or h <= 0:
                raise ValueError
            return w, h, s
        except Exception:
            messagebox.showerror("Ошибка", "Введите положительные ширину и высоту.")
            return None

    def refresh_rules_lb(self):
        if not hasattr(self, "rules_lb"):
            return
        self.rules_lb.delete(0, tk.END)
        for i, r in enumerate(self.s.get("sheet_rules", []), start=1):
            try:
                w = float(r[0]); h = float(r[1])
                ws = str(int(w)) if w.is_integer() else str(w)
                hs = str(int(h)) if h.is_integer() else str(h)
                self.rules_lb.insert(tk.END, f"{i:02d}. {ws} x {hs} => {r[2]}")
            except Exception:
                self.rules_lb.insert(tk.END, f"{i:02d}. ошибка")

    def add_rule(self):
        v = self.read_rule_fields()
        if not v:
            return
        self.s.setdefault("sheet_rules", []).append(list(v))
        self.save_settings(); self.refresh_rules_lb()
        self.v_rule_w.delete(0, tk.END); self.v_rule_h.delete(0, tk.END)

    def replace_rule(self):
        sel = self.rules_lb.curselection()
        if not sel:
            return
        v = self.read_rule_fields()
        if not v:
            return
        self.s["sheet_rules"][sel[0]] = list(v)
        self.save_settings(); self.refresh_rules_lb()

    def delete_rule(self):
        sel = self.rules_lb.curselection()
        if sel and messagebox.askyesno("Удалить", "Удалить выбранное правило?"):
            self.s["sheet_rules"].pop(sel[0])
            self.save_settings(); self.refresh_rules_lb()

    def refresh_std_lb(self):
        if not hasattr(self, "std_lb"):
            return
        self.std_lb.delete(0, tk.END)
        for i, r in enumerate(self.s.get("standard_sizes", []), start=1):
            try:
                w = float(r[0]); h = float(r[1])
                ws = str(int(w)) if w.is_integer() else str(w)
                hs = str(int(h)) if h.is_integer() else str(h)
                self.std_lb.insert(tk.END, f"{i:02d}. {ws} x {hs}")
            except Exception:
                self.std_lb.insert(tk.END, f"{i:02d}. ошибка")

    def add_standard(self):
        try:
            w = float(self.v_std_w.get().replace(",", ".").strip())
            h = float(self.v_std_h.get().replace(",", ".").strip())
            if w <= 0 or h <= 0:
                raise ValueError
        except Exception:
            messagebox.showerror("Ошибка", "Введите положительные ширину и высоту.")
            return
        self.s.setdefault("standard_sizes", []).append([w, h])
        self.save_settings(); self.refresh_std_lb()
        self.v_std_w.delete(0, tk.END); self.v_std_h.delete(0, tk.END)

    def delete_standard(self):
        sel = self.std_lb.curselection()
        if sel and messagebox.askyesno("Удалить", "Удалить стандартный размер?"):
            self.s["standard_sizes"].pop(sel[0])
            self.save_settings(); self.refresh_std_lb()

    def refresh_prefix_lb(self):
        if not hasattr(self, "prefix_lb"):
            return
        self.prefix_lb.delete(0, tk.END)
        for i, r in enumerate(self.s.get("prefix_map", []), start=1):
            self.prefix_lb.insert(tk.END, f"{i:02d}. '{r[0]}' => {r[1]}")

    def add_prefix(self):
        kw = self.v_pf_kw.get().strip(); pf = self.v_pf_val.get().strip()
        if not kw or not pf:
            messagebox.showerror("Ошибка", "Заполните слово и префикс.")
            return
        self.s.setdefault("prefix_map", []).append([kw, pf])
        self.save_settings(); self.refresh_prefix_lb()
        self.v_pf_kw.delete(0, tk.END); self.v_pf_val.delete(0, tk.END)

    def delete_prefix(self):
        sel = self.prefix_lb.curselection()
        if sel and messagebox.askyesno("Удалить", "Удалить правило префикса?"):
            self.s["prefix_map"].pop(sel[0])
            self.save_settings(); self.refresh_prefix_lb()

    def auto_size_flag(self, suffix, w, h):
        if not bool(self.s.get("auto_size_nonstandard", True)):
            return False
        if suffix != "лист":
            return False
        if w <= 0 or h <= 0:
            return False
        return not is_standard_size(w, h, self.s.get("standard_sizes", []))

    def recalc_all(self):
        rules = self.s.get("sheet_rules", [])
        for fname, info in self.file_data.items():
            w = float(info.get("w", 0)); h = float(info.get("h", 0))
            info["suffix"] = determine_suffix(w, h, rules)
            info["size"] = self.auto_size_flag(info["suffix"], w, h)
        if self.current_filename in self.file_data:
            info = self.file_data[self.current_filename]
            self.select_suffix(info.get("suffix", "лист"))
            self.size_var.set(info.get("size", False))
        self.update_preview()
        messagebox.showinfo("Готово", "Суффиксы и галки размера пересчитаны.")
    def _project_dir(self):
        cb = getattr(self, "_project_cb", None)
        if cb:
            try:
                return cb()
            except Exception:
                return ""
        return ""

    def set_current_project(self):
        folder = self._project_dir()
        if folder and os.path.isdir(folder):
            self.set_project_folder(folder)
        else:
            messagebox.showinfo("Папка", "Папка проекта не найдена. Сначала загрузите перечень.")

    def set_project_context(self, context):
        snapshot = copy.deepcopy(context or {})
        folder = normalize_project_root(snapshot.get("root") or "")
        if not folder:
            return
        snapshot["root"] = folder
        if self.processing:
            self._pending_context = snapshot
            return
        previous_root = normalize_project_root(self.project_context.get("root") or self.input_dir.get() or "")
        root_changed = os.path.normcase(folder) != os.path.normcase(previous_root)
        if root_changed:
            # Discard source-bound state BEFORE taking a new worker snapshot.
            self.file_data, self.pdf_files, self.processed_files = {}, [], []
            self.current_filename, self._resolved_context = None, {}
            self.report_rows = []
            if getattr(self, "printing", False):
                event = getattr(self, "print_stop_event", None)
                if event is not None:
                    event.set()
        previous = self.project_context
        same_sources = (not root_changed and
                        snapshot.get('fixed_excel') == previous.get('fixed_excel') and
                        snapshot.get('source_excel') == previous.get('source_excel'))
        self.project_context = snapshot
        if self.input_dir.get() != folder:
            self.input_dir.set(folder)
        self.s["pdf_last_dir"] = folder
        # A quantity/name/SYM draft changes the model, not the list of PDF files.
        # File-list reloads belong to root/source changes or an explicit refresh.
        if not same_sources:
            self.load_file_list()

    def set_project_folder(self, project_dir):
        folder = normalize_project_root(project_dir)
        if not folder:
            return
        if folder != normalize_project_root(self.project_context.get("root") or ""):
            context = {"root": folder}
        else:
            context = dict(self.project_context, root=folder)
        self.set_project_context(context)

    def choose_project_folder(self, folder):
        previous = self.project_context.get('root') or ''
        callback = getattr(self, '_project_folder_changed_cb', None)
        if callback:
            if callback(folder):
                self.save_settings()
                return True
            # The entry edits input_dir before Return is pressed. A rejected
            # selection must restore it, not leave private PDF state elsewhere.
            self.input_dir.set(previous)
            return False
        self.set_project_folder(folder)
        self.save_settings()
        return True

    def browse_input(self):
        folder = filedialog.askdirectory(initialdir=self.input_dir.get() or "/")
        return self.choose_project_folder(folder) if folder else False

    def browse_corrected_excel(self):
        if self.processing:
            messagebox.showwarning("Занято", "Сначала дождитесь окончания обработки PDF.")
            return
        path = filedialog.askopenfilename(initialdir=self.input_dir.get() or "/",
                                         title="Выберите точный исправленный Excel",
                                         filetypes=[("Excel", "*.xlsx")])
        if path:
            callback = getattr(self, "_project_excel_changed_cb", None)
            if callback:
                if callback(path):
                    self.save_settings()
                return
            context = {"root": self.input_dir.get() or os.path.dirname(path), "fixed_excel": path}
            self.set_project_context(context)

    def _snapshot_context(self):
        folder = normalize_project_root(self.input_dir.get())
        if folder != normalize_project_root(self.project_context.get("root") or ""):
            context = {"root": folder}
        else:
            context = copy.deepcopy(self.project_context)
        context["root"] = folder
        context["pdf_settings"] = copy.deepcopy(self.s)
        overrides = {}
        for name, info in self.file_data.items():
            fields = info.get("manual_fields", [])
            source = os.path.abspath(str(info.get("source_path") or ""))
            expected = os.path.abspath(os.path.join(folder, name))
            version = info.get("source_signature")
            if not fields or not version or os.path.normcase(source) != os.path.normcase(expected):
                continue
            # The worker verifies the version. Do not hash PDFs on the Tk thread.
            overrides[name] = {field: copy.deepcopy(info.get(field)) for field in fields}
            overrides[name]["_source_signature"] = copy.deepcopy(version)
        context["pdf_overrides"] = overrides
        return context

    def _files_signature(self, folder, fixed='', paths=None):
        """Disk-only operation; callers supply immutable main-thread snapshots."""
        paths = scan_project_pdfs(folder) if paths is None else paths
        files = paths['raw'] + paths['processed']
        values = []
        for path in files:
            stat = os.stat(path)
            values.append((path, stat.st_mtime_ns, stat.st_size))
        if fixed:
            try:
                stat = os.stat(fixed)
            except FileNotFoundError:
                # A missing exact Excel is a detectable state, not a reason to
                # silently fall back to another workbook.
                values.append((fixed, None, None))
            else:
                values.append((fixed, stat.st_mtime_ns, stat.st_size))
        return tuple(values)

    def _schedule_poll(self):
        if not self._closed and self._poll_id is None:
            self._poll_id = self.after(1500, self._poll_files)

    def _poll_files(self):
        self._poll_id = None
        if self._closed:
            return
        try:
            self._start_pending_file_load()
            self._start_pending_preview()
            if (not self.processing and not self.printing and not self._loading and self._file_worker_request is None
                    and self._preview_worker_request is None):
                folder = normalize_project_root(self.input_dir.get())
                if folder:
                    request = ('poll', self.load_token, folder, self.project_context.get('fixed_excel') or '')
                    self._file_worker_request = request
                    try:
                        threading.Thread(target=self._poll_worker, args=(request,), daemon=True).start()
                    except Exception as error:
                        self._poll_done(request, None, str(error))
                        self._file_worker_finished(request)
        finally:
            self._schedule_poll()

    def _poll_worker(self, request):
        try:
            signature = self._files_signature(request[2], request[3])
            ui_call(self, self._poll_done, request, signature, '')
        except Exception as error:
            ui_call(self, self._poll_done, request, None, str(error))
        finally:
            ui_call(self, self._file_worker_finished, request)

    def _poll_done(self, request, signature, error):
        if self._closed:
            return
        current = ('poll', self.load_token, normalize_project_root(self.input_dir.get()),
                   self.project_context.get('fixed_excel') or '')
        if request != current or self._pending_file_load is not None or self.processing:
            return
        if error:
            if error != self._poll_error:
                logging.warning('Опрос PDF %s: %s', request[2], error)
            self._poll_error = error
            self.excel_label.config(text='PDF: папка временно недоступна — %s' % error)
            return  # Keep the last good list/report/signature; retry next timer.
        recovered = bool(self._poll_error)
        self._poll_error = ''
        if signature != self._scan_signature or self._load_failed:
            self.load_file_list()
        elif recovered:
            self.excel_label.config(text=self._last_excel_text)

    def _file_worker_finished(self, request):
        if self._file_worker_request != request:
            return
        self._file_worker_request = None
        if not self._closed:
            self._start_pending_file_load()
            self._start_pending_preview()

    def _start_pending_file_load(self):
        if (self._closed or self.processing or self.printing or self._file_worker_request is not None
                or self._preview_worker_request is not None or self._pending_file_load is None):
            return
        payload = self._pending_file_load
        self._pending_file_load = None
        request = ('load', payload[1])
        self._file_worker_request = request
        try:
            threading.Thread(target=self._load_file_list_worker, args=payload, daemon=True).start()
        except Exception as error:
            self._load_file_list_failed(payload[1], str(error))
            self._file_worker_finished(request)

    def destroy(self):
        self._closed = True
        self.load_token += 1
        self._preview_request_id += 1
        self._pending_file_load = self._pending_preview = None
        self.stop_event.set()
        event = getattr(self, 'print_stop_event', None)
        if event is not None:
            event.set()
        if self._poll_id is not None:
            try:
                self.after_cancel(self._poll_id)
            except tk.TclError:
                pass
            self._poll_id = None
        super().destroy()

    def load_file_list(self):
        if self.processing or self._closed:
            return
        self.load_token += 1
        token = self.load_token
        folder = normalize_project_root(self.input_dir.get())
        self.input_dir.set(folder)
        snapshot = self._snapshot_context()  # ALL Tk/settings getters on main thread.
        previous = copy.deepcopy(self.file_data)
        self._loading = True
        self._poll_error = ''
        # Leave a last good list/report visible during a slow refresh. A root
        # switch has already discarded its source-bound state.
        if not self.pdf_files:
            self.listbox.delete(0, tk.END)
            self.listbox.insert(tk.END, '  Загрузка списка файлов...')
            self._apply_report({'headers': list(REPORT_HEADERS), 'rows': [], 'errors': [], 'files': [], 'root': folder})
            self.clear_preview()
        self.update_current_label()
        if not folder:
            self._loading = False
            self._pending_file_load = None
            self.listbox.delete(0, tk.END)
            return
        self._pending_file_load = (folder, token, snapshot, previous)
        self._start_pending_file_load()

    def clear_preview(self):
        self._preview_request_id += 1
        self._pending_preview = None
        try:
            self.canvas.delete('all')
        except tk.TclError:
            pass
        self.tk_img = None

    def _load_file_list_worker(self, folder, token, snapshot, previous):
        try:
            if self._closed or token != self.load_token:
                return
            paths = scan_project_pdfs(folder)
            signature = self._files_signature(folder, snapshot.get('fixed_excel') or '', paths)
            context, context_errors = prepare_project_context(snapshot)
            settings = snapshot.get("pdf_settings", {})
            context["pdf_settings"] = settings
            context["pdf_overrides"] = snapshot.get("pdf_overrides", {})
            temp_list = []
            for n, full_path in enumerate(paths["raw"], 1):
                if token != self.load_token:
                    return
                filename = os.path.basename(full_path)
                info = describe_project_pdf(full_path, context, settings,
                                            context["pdf_overrides"].get(filename))
                if info.get("is_processed"):
                    continue
                info["size"] = (bool(settings.get("auto_size_nonstandard", True)) and
                                info["suffix"] == "лист" and info["w"] > 0 and info["h"] > 0 and
                                not is_standard_size(info["w"], info["h"], settings.get("standard_sizes", DEFAULT_STANDARDS)))
                if "size" in context["pdf_overrides"].get(filename, {}):
                    info["size"] = context["pdf_overrides"][filename]["size"]
                temp_list.append(info)
                if n % 5 == 0 or n == len(paths["raw"]):
                    ui_call(self, self._load_progress, token, n, len(paths["raw"]))
            temp_list = plan_pdf_outputs(temp_list)
            result = build_project_report(folder, context=context)
            result["errors"] = list(dict.fromkeys(context_errors + result["errors"]))
            fixed = context.get("fixed_excel")
            text = "Excel: %s | Групп: %d | Проблем: %d" % (
                os.path.basename(fixed) if fixed else "используется итоговый контекст",
                len(context.get("grouped_parts", {})), len(result["errors"]))
            ui_call(self, self._load_file_list_done, token, folder, context,
                    text, temp_list, result, previous, signature)
        except Exception as error:
            logging.exception("Ошибка загрузки списка PDF: %s", error)
            ui_call(self, self._load_file_list_failed, token, str(error))
        finally:
            ui_call(self, self._file_worker_finished, ('load', token))

    def _load_progress(self, token, done, total):
        if self._closed or token != self.load_token:
            return
        self.excel_label.config(text="Разбор PDF: %d из %d..." % (done, total))

    def _load_file_list_failed(self, token, msg):
        if self._closed or token != self.load_token:
            return
        self._loading = False
        self._load_failed = True
        if not self.pdf_files:
            self.listbox.delete(0, tk.END)
        self.update_current_label()
        self.excel_label.config(text="PDF: ошибка загрузки — %s" % msg)
        if not self.pdf_files:
            self._apply_report({"headers": list(REPORT_HEADERS), "rows": [], "errors": [msg],
                                "files": [], "root": self.input_dir.get()})

    def _load_file_list_done(self, token, folder, context, excel_text, temp_list, result, previous, signature):
        if self._closed or token != self.load_token or folder != self.input_dir.get():
            return
        self._loading = False
        self._load_failed = False
        self._scan_signature = signature
        self._last_excel_text = excel_text
        self._resolved_context = context
        self.excel_map = {}
        self.current_filename = None
        self.clear_preview()
        self.excel_label.config(text=excel_text)
        self.listbox.delete(0, tk.END)
        self.pdf_files, self.file_data = [], {}
        def_x, def_y = self.s_int("stamp_x", 150), self.s_int("stamp_y", 150)
        for idx, item in enumerate(temp_list, 1):
            original = item["original_name"]
            info = dict(item)
            old = previous.get(original, {})
            compatible = (os.path.normcase(str(old.get("source_path") or "")) ==
                          os.path.normcase(str(info.get("source_path") or "")) and
                          bool(info.get("source_signature")) and
                          old.get("source_signature") == info.get("source_signature"))
            info.update(x=old.get("x", def_x) if compatible else def_x,
                        y=old.get("y", def_y) if compatible else def_y,
                        lines=copy.deepcopy(old.get("lines", [])) if compatible else [],
                        manual_fields=list(old.get("manual_fields", [])) if compatible else [])
            info.setdefault("extra", "")
            self.pdf_files.append(original)
            self.file_data[original] = info
            badge = " — ТРЕБУЕТ ПРОВЕРКИ" if info.get("errors") else ""
            self.listbox.insert(tk.END, "%02d. %s%s" % (idx, info["out_name"], badge))
        if self.pdf_files:
            self.listbox.selection_set(0)
            self.on_file_select(None)
        self.update_current_label()
        self._apply_report(result)

    def _apply_report(self, result):
        self.report_result = result
        self.report_rows = [list(result.get("headers", REPORT_HEADERS))] + [list(row) for row in result.get("rows", [])]
        self.processed_files = list(result.get("files", []))
        if self._report_table is not None and self._report_table.winfo_exists():
            self._report_table.set_rows(result.get("rows", []))
        callback = getattr(self, "_report_changed_cb", None)
        if callback:
            try:
                callback(copy.deepcopy(result))
            except Exception:
                logging.exception("Не удалось передать обновленный отчет основной вкладке")

    def choose_current_group(self):
        if (not self.current_filename or self._loading or self.processing or self.printing
                or self._preview_worker_request is not None):
            return
        groups = self._resolved_context.get("grouped_parts", {})
        if not groups:
            messagebox.showwarning("Группа карты", "Сначала выберите исправленный Excel / итоговый проект.")
            return
        win = tk.Toplevel(self.root)
        win.title("Группа текущей карты — ручное подтверждение")
        win.geometry("900x190")
        win.transient(self.winfo_toplevel())
        tk.Label(win, text="Выберите итоговую группу: материал, формат, пленка и ТТИ.", anchor="w").pack(fill="x", padx=10, pady=10)
        selection = tk.StringVar(value=self.file_data[self.current_filename].get("group_key") or "")
        combo = ttk.Combobox(win, textvariable=selection, values=list(groups), state="readonly", width=115)
        combo.pack(fill="x", padx=10, pady=6)
        def apply():
            from pdf_editor import parse_pdf_part_records
            key = selection.get()
            info = self.file_data[self.current_filename]
            records = parse_pdf_part_records(info["source_path"])
            group, errors = match_pdf_group(records, info, self._resolved_context, key)
            if group is None or errors:
                messagebox.showwarning("Группа карты", "\n".join(errors) or "Выберите группу.", parent=win)
                return
            fields = set(info.get("manual_fields", []))
            fields.add("group_key")
            info["group_key"], info["manual_fields"] = group, sorted(fields)
            g_info = self._resolved_context["group_info"][group]
            info["material_line"] = g_info.get("material_text", "")
            info["material_order"] = g_info.get("material_order")
            if "material" not in fields:
                info["material"] = material_metadata(info["material_line"])["label"]
            if "film" not in fields:
                info["film"] = bool(g_info.get("film_possible") and not g_info.get("film"))
            info["errors"] = [] if info.get("run_hours") is not None else ["Run Time не прочитан."]
            self.on_file_select(None)
            self.make_report(show=False)
            win.destroy()
        tk.Button(win, text="Подтвердить соответствие группы", command=apply).pack(side="left", padx=10, pady=10)
        tk.Button(win, text="Отмена", command=win.destroy).pack(side="right", padx=10, pady=10)
        win.grab_set()
    def update_current_label(self):
        if self.current_filename and self.current_filename in self.file_data:
            info = self.file_data[self.current_filename]
            self.current_label.config(
                text=f"Текущий: {info.get('out_name', '')} (исх: {self.current_filename})")
        else:
            self.current_label.config(text="Текущий файл: не выбран")

    def save_new_extra(self):
        new_extra = self.extra_var.get().strip()
        if new_extra and new_extra not in self.extras_list:
            self.extras_list.append(new_extra)
            self.extra_cb["values"] = self.extras_list
            self.save_extras_file()
            self.refresh_settings_lists()
            messagebox.showinfo("Сохранено", f"Приписка '{new_extra}' добавлена!")
        self.on_option_change()

    def make_report(self, show=True):
        if (getattr(self, 'processing', False) or getattr(self, '_loading', False)
                or getattr(self, 'printing', False) or getattr(self, '_preview_worker_request', None) is not None):
            if show:
                messagebox.showwarning('Занято', 'Дождитесь окончания текущей операции PDF.')
            return None
        folder = normalize_project_root(self.input_dir.get())
        if not folder:
            if show:
                messagebox.showwarning("Отчет", "Выберите корень проекта.")
            return None
        result = build_project_report(folder, context=self._snapshot_context())
        self._apply_report(result)
        if show:
            self.show_report()
        return result

    def show_report(self):
        if self._report_window is not None and self._report_window.winfo_exists():
            self._report_window.lift()
            self._report_table.set_rows(self.report_result.get("rows", []))
            return
        win = tk.Toplevel(self.root)
        self._report_window = win
        win.title("Отчет по картам раскроя")
        win.geometry("1200x480")
        win.minsize(800, 360)
        btns = tk.Frame(win)
        btns.pack(side="bottom", fill="x", padx=8, pady=(4, 8))
        tk.Button(btns, text="Сохранить в Отчеты", command=self.save_report_default, height=1).pack(side="left", padx=(0, 6))
        tk.Button(btns, text="Сохранить как...", command=self.save_report_as, height=1).pack(side="left", padx=(0, 6))
        tk.Button(btns, text="Закрыть", command=win.destroy, height=1).pack(side="right")
        top = tk.Frame(win)
        top.pack(fill="x", padx=8, pady=(8, 4))
        hint = tk.Label(top, text="Материал: первое вхождение черное, повторные серые. Двойной клик — копировать полное значение.",
                        anchor="w", font=ui_style.FONT_BASE, justify="left", wraplength=1100)
        hint.pack(fill="x")
        top.bind("<Configure>", lambda event: hint.configure(wraplength=max(200, event.width - 8)))
        errors = self.report_result.get("errors", [])
        if errors:
            tk.Label(top, text="Требует проверки: " + " | ".join(errors[:3]),
                     fg=ui_style.TAG_ERROR, wraplength=1150, justify="left").pack(fill="x")
        self._report_table = ReportTable(win, headers=REPORT_HEADERS, height=7)
        self._report_table.pack(fill="both", expand=True, padx=8, pady=4)
        self._report_table.set_rows(self.report_result.get("rows", []))

    def save_report_default(self):
        folder = self.input_dir.get()
        if not folder:
            messagebox.showwarning("Отчет", "Корень проекта не выбран.")
            return
        output_folder = reports_folder(folder)
        os.makedirs(output_folder, exist_ok=True)
        self._write_report(os.path.join(output_folder, REPORT_NAME))

    def save_report_as(self):
        path = filedialog.asksaveasfilename(
            initialdir=self.input_dir.get() or "/", initialfile=REPORT_NAME,
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx"), ("Все файлы", "*.*")])
        if path:
            self._write_report(path)

    def _write_report(self, path):
        try:
            write_xlsx(path, self.report_result.get("rows", []), headers=REPORT_HEADERS)
            messagebox.showinfo("Отчет", "Отчет сохранен:\n%s" % path)
        except Exception as error:
            messagebox.showerror("Отчет", "Не удалось сохранить отчет: %s" % error)

    def select_suffix(self, val):
        self.text_suffix_var.set(val)
        self.on_option_change()

    def add_h_line(self):
        if not self.current_filename:
            return
        info = self.file_data[self.current_filename]
        x = float(info.get("x", 150)); y = float(info.get("y", 150))
        info["lines"].append({"id": time.time_ns(), "type": "H",
                              "x1": x-100, "y1": y, "x2": x+100, "y2": y})
        self.update_preview()

    def add_v_line(self):
        if not self.current_filename:
            return
        info = self.file_data[self.current_filename]
        x = float(info.get("x", 150)); y = float(info.get("y", 150))
        info["lines"].append({"id": time.time_ns(), "type": "V",
                              "x1": x, "y1": y-100, "x2": x, "y2": y+100})
        self.update_preview()

    def clear_lines(self):
        if not self.current_filename:
            return
        self.file_data[self.current_filename]["lines"] = []
        self.update_preview()

    def on_file_select(self, event):
        selection = self.listbox.curselection()
        if not selection:
            return
        idx = selection[0]
        if idx >= len(self.pdf_files):
            return
        self.current_filename = self.pdf_files[idx]
        info = self.file_data.get(self.current_filename)
        if info:
            self.text_suffix_var.set(info.get("suffix", "лист"))
            self.film_var.set(info.get("film", False))
            self.material_var.set(info.get("material", ""))
            self.size_var.set(info.get("size", False))
            self.extra_var.set(info.get("extra", ""))
        self.listbox.see(idx)
        self.update_current_label()
        self.render_pdf_page()

    def on_option_change(self):
        if self.current_filename and self.current_filename in self.file_data:
            info = self.file_data[self.current_filename]
            values = {"suffix": self.text_suffix_var.get(), "film": self.film_var.get(),
                      "material": self.material_var.get().strip(), "size": self.size_var.get(),
                      "extra": self.extra_var.get().strip()}
            manual = set(info.get("manual_fields", []))
            for field, value in values.items():
                if info.get(field) != value:
                    manual.add(field)
                info[field] = value
            info["manual_fields"] = sorted(manual)
        self.update_preview()

    def on_canvas_resize(self, event):
        if self.current_filename:
            self.render_pdf_page()

    def render_pdf_page(self):
        if self._closed or not self.current_filename:
            return
        cw, ch = self.canvas.winfo_width(), self.canvas.winfo_height()
        if cw < 10 or ch < 10:
            return
        self._preview_request_id += 1
        info = self.file_data.get(self.current_filename, {})
        self._pending_preview = (self._preview_request_id, self.load_token,
            normalize_project_root(self.input_dir.get()), self.current_filename, cw, ch,
            copy.deepcopy(info.get('source_signature')))
        self._start_pending_preview()

    def _start_pending_preview(self):
        if (self._closed or self.processing or self.printing or self._loading
                or self._file_worker_request is not None or self._preview_worker_request is not None
                or self._pending_preview is None):
            return
        request = self._pending_preview
        self._pending_preview = None
        self._preview_worker_request = request[0]
        try:
            threading.Thread(target=self._preview_worker, args=(request,), daemon=True).start()
        except Exception as error:
            self._preview_done(request, None, str(error))
            self._preview_finished(request[0])

    def _preview_worker(self, request):
        doc = image = resized = None
        try:
            path = os.path.join(request[2], request[3])
            before = pdf_file_signature(path)
            if request[6] and before != request[6]:
                raise ValueError('PDF изменился; обновите список файлов.')
            doc = open_pdf(path)
            if not doc.page_count:
                raise ValueError('PDF не содержит страниц.')
            pix = doc[0].get_pixmap(matrix=fitz.Matrix(1, 1), colorspace=fitz.csRGB, alpha=False)
            image = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
            del pix
            doc.close()
            doc = None
            scale = min(request[4] / image.width, request[5] / image.height)
            size = (max(1, int(image.width * scale)), max(1, int(image.height * scale)))
            resized = image.resize(size, RESAMPLE_LANCZOS)
            if pdf_file_signature(path) != before:
                raise ValueError('PDF изменился во время предпросмотра; обновите список файлов.')
            payload = (size, resized.tobytes(), scale)
            ui_call(self, self._preview_done, request, payload, '')
        except Exception as error:
            ui_call(self, self._preview_done, request, None, str(error))
        finally:
            if resized is not None:
                resized.close()
            if image is not None:
                image.close()
            if doc is not None:
                doc.close()
            ui_call(self, self._preview_finished, request[0])

    def _preview_done(self, request, payload, error):
        if (self._closed or request[0] != self._preview_request_id or request[1] != self.load_token
                or request[2] != normalize_project_root(self.input_dir.get())
                or request[3] != self.current_filename):
            return
        if error:
            self.canvas.delete('bg')
            self.tk_img = None
            logging.warning('Ошибка предпросмотра %s: %s', request[3], error)
            return
        size, samples, scale = payload
        image = Image.frombytes('RGB', size, samples)
        try:
            self.tk_img = ImageTk.PhotoImage(image)
        finally:
            image.close()
        self.scale_ratio = scale
        self.canvas.delete('bg')
        self.canvas.create_image(0, 0, anchor='nw', image=self.tk_img, tags='bg')
        self.update_preview()

    def _preview_finished(self, request_id):
        if self._preview_worker_request == request_id:
            self._preview_worker_request = None
            if not self._closed:
                self._start_pending_file_load()
                self._start_pending_preview()

    def get_text_width_estimate(self, info):
        return max(300.0, len(build_full_text(info)) * self.s_int("font_size_text", 12) * 0.65)

    def on_mouse_hover(self, event):
        if self.drag_data.get("target"):
            return
        self.canvas.delete("hover")
        if not hasattr(self, "tk_img") or not self.current_filename:
            return
        info = self.file_data.get(self.current_filename)
        if not info:
            return
        ex, ey = event.x, event.y
        scale = self.scale_ratio
        if scale <= 0:
            return
        for line in info["lines"]:
            x1, y1 = line["x1"]*scale, line["y1"]*scale
            x2, y2 = line["x2"]*scale, line["y2"]*scale
            near_p1 = (ex-x1)**2 + (ey-y1)**2 < 400
            near_p2 = (ex-x2)**2 + (ey-y2)**2 < 400
            near_body = False
            if line.get("type") == "V":
                near_body = abs(ex-x1) <= 15 and min(y1, y2) <= ey <= max(y1, y2)
            else:
                near_body = abs(ey-y1) <= 15 and min(x1, x2) <= ex <= max(x1, x2)
            if near_p1 or near_p2 or near_body:
                self.canvas.create_oval(x1-5, y1-5, x1+5, y1+5, fill=ui_style.C_PRIMARY, outline="black", tags="hover")
                self.canvas.create_oval(x2-5, y2-5, x2+5, y2+5, fill=ui_style.C_PRIMARY, outline="black", tags="hover")
                self.canvas.config(cursor="fleur")
                return
        bx, by = info["x"]*scale, info["y"]*scale
        radius = self.get_radius()*scale
        tw = self.get_text_width_estimate(info)*scale
        fs = self.s_int("font_size_text", 12)*scale
        if (ex-bx)**2 + (ey-by)**2 < (radius+10)**2 or (
                bx <= ex <= bx+tw and by-max(15*scale, fs) <= ey <= by+max(15*scale, fs)):
            self.canvas.config(cursor="fleur")
            return
        self.canvas.config(cursor="crosshair")

    def update_preview(self, *args):
        self.canvas.delete("overlay", "hover")
        if not hasattr(self, "tk_img") or not self.current_filename:
            return
        info = self.file_data.get(self.current_filename)
        if not info:
            return
        scale = self.scale_ratio
        if scale <= 0:
            return
        for line in info["lines"]:
            self.canvas.create_line(line["x1"]*scale, line["y1"]*scale,
                                    line["x2"]*scale, line["y2"]*scale,
                                    fill="black", width=2, tags="overlay")
        x = info["x"]*scale; y = info["y"]*scale
        r = self.get_radius()*scale
        cw = max(1.0, self.s_float("circle_width", 1.2))
        self.canvas.create_oval(x-r, y-r, x+r, y+r, fill="white", outline="black",
                                width=cw, tags="overlay")
        fs_num = max(6, int(self.s_int("font_size_num", 14)*scale))
        fs_text = max(6, int(self.s_int("font_size_text", 12)*scale))
        family = self.get_font_family()
        self.canvas.create_text(x, y, text=str(info.get("num_sheets", "1")),
                                fill="black", font=(family, fs_num, "bold"), tags="overlay")
        self.canvas.create_text(x+r+8, y, text=build_full_text(info), fill="black",
                                anchor="w", font=(family, fs_text, "bold"), tags="overlay")

    def on_drag_start(self, event):
        if not hasattr(self, "tk_img") or not self.current_filename:
            return
        self.canvas.delete("hover")
        info = self.file_data[self.current_filename]
        ex, ey = event.x, event.y
        scale = self.scale_ratio
        if scale <= 0:
            return
        self.drag_data["last_x"] = ex
        self.drag_data["last_y"] = ey
        for line in info["lines"]:
            x1, y1 = line["x1"]*scale, line["y1"]*scale
            x2, y2 = line["x2"]*scale, line["y2"]*scale
            if (ex-x1)**2 + (ey-y1)**2 < 400:
                self.drag_data.update({"target": "line_p1", "id": line["id"]})
                return
            if (ex-x2)**2 + (ey-y2)**2 < 400:
                self.drag_data.update({"target": "line_p2", "id": line["id"]})
                return
        for line in info["lines"]:
            x1, y1 = line["x1"]*scale, line["y1"]*scale
            x2, y2 = line["x2"]*scale, line["y2"]*scale
            if line.get("type") == "V":
                if abs(ex-x1) <= 15 and min(y1, y2) <= ey <= max(y1, y2):
                    self.drag_data.update({"target": "line_body", "id": line["id"]})
                    return
            else:
                if abs(ey-y1) <= 15 and min(x1, x2) <= ex <= max(x1, x2):
                    self.drag_data.update({"target": "line_body", "id": line["id"]})
                    return
        bx, by = info["x"]*scale, info["y"]*scale
        radius = self.get_radius()*scale
        tw = self.get_text_width_estimate(info)*scale
        fs = self.s_int("font_size_text", 12)*scale
        if (ex-bx)**2 + (ey-by)**2 < (radius+10)**2 or (
                bx <= ex <= bx+tw and by-max(15*scale, fs) <= ey <= by+max(15*scale, fs)):
            self.drag_data.update({"target": "main_text", "id": None})

    def on_drag_motion(self, event):
        if not self.drag_data["target"] or not self.current_filename:
            return
        info = self.file_data[self.current_filename]
        scale = self.scale_ratio
        if scale <= 0:
            return
        ex = max(0, min(event.x, self.canvas.winfo_width()))
        ey = max(0, min(event.y, self.canvas.winfo_height()))
        dx = (ex - self.drag_data["last_x"]) / scale
        dy = (ey - self.drag_data["last_y"]) / scale
        t = self.drag_data["target"]
        if t == "main_text":
            info["x"] = ex / scale
            info["y"] = ey / scale
        elif t == "line_p1":
            for line in info["lines"]:
                if line["id"] == self.drag_data["id"]:
                    if line.get("type") == "V":
                        line["x1"] = line["x2"] = ex/scale
                        line["y1"] = ey/scale
                    else:
                        line["y1"] = line["y2"] = ey/scale
                        line["x1"] = ex/scale
                    break
        elif t == "line_p2":
            for line in info["lines"]:
                if line["id"] == self.drag_data["id"]:
                    if line.get("type") == "V":
                        line["x1"] = line["x2"] = ex/scale
                        line["y2"] = ey/scale
                    else:
                        line["y1"] = line["y2"] = ey/scale
                        line["x2"] = ex/scale
                    break
        elif t == "line_body":
            for line in info["lines"]:
                if line["id"] == self.drag_data["id"]:
                    line["x1"] += dx; line["x2"] += dx
                    line["y1"] += dy; line["y2"] += dy
                    break
            self.drag_data["last_x"] = ex
            self.drag_data["last_y"] = ey
        self.update_preview()

    def on_drag_stop(self, event):
        self.drag_data = {"target": None, "id": None, "last_x": 0, "last_y": 0}
        self.on_mouse_hover(event)

    def process_batch(self):
        self._process(is_batch=True)

    def process_single(self):
        self._process(is_batch=False)

    def _overlay_options(self):
        # Called only by the Tk thread. Workers use this immutable snapshot.
        return {"font_path": self.s.get("font_path"),
                "font_size_num": self.s_int("font_size_num", 14),
                "font_size_text": self.s_int("font_size_text", 12),
                "circle_radius": self.s_int("circle_radius", 12),
                "circle_width": self.s_float("circle_width", 1.2),
                "remove_blank": bool(self.s.get("remove_blank_pages", True)),
                "blank_pixel_threshold": self.s_int("blank_pixel_threshold", 250),
                "blank_max_blocks": self.s_int("blank_max_blocks", 3),
                "blank_max_area_pct": self.s_int("blank_max_area_pct", 6)}

    def _process(self, is_batch=True):
        if (self.processing or self._loading or self.printing
                or getattr(self, '_preview_worker_request', None) is not None):
            messagebox.showwarning("Занято", "Дождитесь окончания текущей операции.")
            return
        input_folder = normalize_project_root(self.input_dir.get())
        if not input_folder or not os.path.isdir(input_folder) or not self.pdf_files:
            messagebox.showwarning("PDF", "В корне проекта нет исходных PDF для обработки.")
            return
        self.on_option_change()
        if is_batch:
            files = list(self.pdf_files)
        else:
            selection = self.listbox.curselection()
            if not selection:
                return
            files = [self.pdf_files[selection[0]]]
        blocked = [name for name in files if not self.file_data.get(name, {}).get("group_key")]
        if blocked:
            messagebox.showwarning("Проверка группы", "Сначала укажите итоговую группу карты:\n" + "\n".join(blocked[:10]))
            return
        context = self._snapshot_context()
        if context.get("unsaved_changes") or context.get("project_dirty"):
            messagebox.showwarning("Excel", "Сначала сохраните несохранённые изменения рабочего перечня.")
            return
        invalid_counts = [name for name in files if not quantity_validation.validate_quantity(
            self.file_data.get(name, {}).get("num_sheets"))['valid']]
        if invalid_counts:
            messagebox.showwarning("Количество листов", "Количество листов PDF неизвестно или некорректно; 1 не подставляется:\n" + "\n".join(invalid_counts[:10]))
            return
        fixed = context.get("fixed_excel")
        fixed_fingerprint = ""
        if fixed:
            if not os.path.isfile(fixed):
                messagebox.showwarning("Excel", "Выбранный исправленный Excel не найден:\n%s" % fixed)
                return
            fixed_fingerprint = getattr(self, "_resolved_context", {}).get("fixed_excel_fingerprint") or ""
            try:
                changed = not fixed_fingerprint or pdf_file_signature(fixed)["sha256"] != fixed_fingerprint
            except (OSError, ValueError):
                changed = True
            if changed:
                messagebox.showwarning("Excel", "Исправленный Excel изменился после загрузки карт. Список будет обновлён; проверьте материал и повторите обработку.")
                self.load_file_list()
                return
        snapshots = {name: copy.deepcopy(self.file_data[name]) for name in files}
        for name, info in snapshots.items():
            if fixed:
                info["_fixed_excel_path"] = fixed
                info["_fixed_excel_fingerprint"] = fixed_fingerprint
            out = str(info.get("out_name") or "")
            if os.path.basename(out) != out or not out.casefold().endswith(".pdf") or re.search(r'[\\/:*?"<>|]', out):
                messagebox.showerror("PDF", "Недопустимое имя результата: %s" % out)
                return
            if os.path.normcase(os.path.dirname(os.path.abspath(info.get("source_path") or ""))) != os.path.normcase(input_folder):
                messagebox.showerror("PDF", "Список файлов устарел. Обновите корень проекта.")
                return
        output_folder = reports_folder(input_folder)
        try:
            os.makedirs(output_folder, exist_ok=True)
        except OSError as error:
            messagebox.showerror("PDF", "Не удалось создать Отчеты: %s" % error)
            return
        options = self._overlay_options()
        self.processing = True
        self.stop_event.clear()
        self.cancel_btn.config(text="Остановить обработку PDF", state="normal")
        self.print_btn.config(state="disabled")
        self.project_entry.config(state="disabled")
        threading.Thread(target=self._process_worker,
                         args=(input_folder, output_folder, files, snapshots, options, context, is_batch),
                         daemon=True).start()

    def cancel_processing(self):
        if getattr(self, "printing", False):
            self.print_stop_event.set()
            self.cancel_btn.config(text="Отменяю задание и оставшиеся PDF...", state="disabled")
        elif self.processing:
            self.stop_event.set()
            self.cancel_btn.config(text="Сохраняю текущий PDF и останавливаю...", state="disabled")

    def _process_worker(self, input_folder, output_folder, files, snapshots, options, context, is_batch):
        success_count, errors, saved = 0, [], []
        try:
            for number, filename in enumerate(files, 1):
                if self.stop_event.is_set():
                    break
                snapshot = snapshots[filename]
                output = os.path.join(output_folder, snapshot["out_name"])
                try:
                    success, message = overlay_parameters_on_pdf(
                        input_pdf=os.path.join(input_folder, filename), output_pdf=output,
                        file_info=snapshot, lines_data=snapshot.get("lines", []), **options)
                except Exception as error:
                    logging.exception("Ошибка обработки %s", filename)
                    success, message = False, str(error)
                if success:
                    success_count += 1
                    saved.append(output)
                else:
                    errors.append("%s: %s" % (filename, message))
                ui_call(self, self._process_progress, number, len(files))
        except Exception as error:
            errors.append(str(error))
        finally:
            # Observe Stop through final reporting too, including a single PDF.
            try:
                report = build_project_report(input_folder, context=context)
            except Exception as error:
                report = {"headers": list(REPORT_HEADERS), "rows": [], "files": saved,
                          "errors": [str(error)], "root": input_folder}
            cancelled = self.stop_event.is_set()
            ui_call(self, self._process_done, success_count, errors, output_folder,
                    is_batch, cancelled, input_folder, report)

    def _process_progress(self, done, total):
        self.current_label.config(text="Обработка PDF: %d из %d..." % (done, total))

    def _process_done(self, success_count, errors, output_folder, is_batch, cancelled, input_folder, report):
        self.processing = False
        self.stop_event.clear()
        self.cancel_btn.config(text="Остановить обработку PDF", state="disabled")
        self.print_btn.config(state="normal")
        self.project_entry.config(state="normal")
        title = "Обработка PDF остановлена" if cancelled else "Обработка PDF завершена"
        message = "Сохранено файлов: %d\nПапка: %s" % (success_count, output_folder)
        if cancelled:
            message += "\nТекущий файл завершен; остальные отменены. Сохраненные файлы оставлены."
        if errors:
            message += "\n\nОшибки:\n" + "\n".join(errors[:10])
            messagebox.showwarning(title, message)
        else:
            messagebox.showinfo(title, message)
        if self._pending_context is not None:
            pending, self._pending_context = self._pending_context, None
            self.set_project_context(pending)
        elif input_folder == self.input_dir.get():
            self._apply_report(report)  # Automatic, without a Show-report question.
            self.load_file_list()

    def print_all_processed(self):
        if (self.processing or self._loading or self.printing
                or getattr(self, '_preview_worker_request', None) is not None):
            messagebox.showwarning("Занято", "Дождитесь окончания текущей операции.")
            return
        result = self.make_report(show=False)
        files = list((result or {}).get("files", []))
        if not files:
            messagebox.showwarning("Печать", "В Отчеты нет обработанных PDF. Сначала выполните обработку.")
            return
        folder = normalize_project_root(self.input_dir.get())
        try:
            owner = self.winfo_toplevel().winfo_id()
            backend, selection = print_adapter.choose_printer(owner, self.print_backend)
        except Exception as error:
            messagebox.showerror("Печать", "Не удалось открыть диалог принтера: %s" % error)
            return
        if selection is None:
            self.last_print_result = {"sent": [], "failed": [], "cancelled": True}
            return
        if os.path.normcase(folder) != os.path.normcase(normalize_project_root(self.input_dir.get())):
            try:
                backend.close_selection(selection)
            except Exception as error:
                messagebox.showerror("Печать", "Проект изменился; освобождение контекста принтера: %s" % error)
                return
            messagebox.showwarning("Печать", "Проект изменился во время выбора принтера. Повторите печать для текущего проекта.")
            return
        self._print_request_id = getattr(self, "_print_request_id", 0) + 1
        request = (self._print_request_id, folder)
        self._active_print_request = request
        self.print_stop_event = threading.Event()
        stop = self.print_stop_event
        self.printing = True
        self.print_btn.config(state="disabled")
        self.cancel_btn.config(text="Остановить печать", state="normal")
        try:
            # Not daemon: on window close the cancellation/AbortDoc/handle-finally
            # must finish before Python exits, rather than abandoning native DCs.
            threading.Thread(target=self._print_worker, args=(files, backend, selection, request, stop), daemon=False).start()
        except Exception as error:
            stop.set()
            try:
                backend.close_selection(selection)
            except Exception as cleanup:
                error = RuntimeError("%s; освобождение принтера: %s" % (error, cleanup))
            self.printing = False
            self.print_btn.config(state="normal")
            self.cancel_btn.config(text="Остановить обработку PDF", state="disabled")
            messagebox.showerror("Печать", "Печать не начата: %s" % error)

    def _print_worker(self, files, backend, selection, request=None, stop=None):
        if stop is None:
            stop = getattr(self, "print_stop_event", getattr(self, "stop_event", None))
        progress = (lambda done, total: ui_call(self, self._print_progress, done, total, request)) if request else (
            lambda done, total: ui_call(self, self._print_progress, done, total))
        status_callback = getattr(self, '_print_status', None)
        status = (lambda text: ui_call(self, status_callback, text, request)) if status_callback else None
        result = print_adapter.print_pdf_files(files, backend=backend, selection=selection,
                                               stop_event=stop, progress=progress, status=status)
        if request:
            ui_call(self, self._print_done, result, request)
        else:
            ui_call(self, self._print_done, result)

    def _print_progress(self, done, total, request=None):
        if request and (request != getattr(self, "_active_print_request", None) or
                        os.path.normcase(request[1]) != os.path.normcase(normalize_project_root(self.input_dir.get()))):
            return
        self.current_label.config(text="Подготовка единого PDF: %d из %d карт..." % (done, total))

    def _print_status(self, text, request=None):
        if request and (request != getattr(self, "_active_print_request", None) or
                        os.path.normcase(request[1]) != os.path.normcase(normalize_project_root(self.input_dir.get()))):
            return
        self.current_label.config(text=text)

    def _print_done(self, result, request=None):
        if request and request != getattr(self, "_active_print_request", None):
            return
        self.printing = False
        self.last_print_result = result
        self.print_btn.config(state="normal")
        self.cancel_btn.config(text="Остановить обработку PDF", state="disabled")
        if request and os.path.normcase(request[1]) != os.path.normcase(normalize_project_root(self.input_dir.get())):
            return  # Do not show an old project's status or dialog in a new one.
        self.update_current_label()
        message = "Комплектов передано в очередь: %d | Ошибок: %d" % (len(result["sent"]), len(result["failed"]))
        prepared = result.get('prepared') or {}
        if prepared:
            message += "\nОбъединено карт: %d | Страниц: %d | Удалено пустых: %d" % (
                len(prepared.get('source_files', [])), prepared.get('pages', 0), prepared.get('removed_blank_pages', 0))
        if result.get("cancelled"):
            message += "\nОтмена запрошена. Уже принятые задания/страницы могут остаться в очереди."
        message += "\nФизическая печать контролируется драйвером/очередью принтера."
        if result["failed"]:
            message += "\n" + "\n".join(item["error"] for item in result["failed"][:5])
            messagebox.showwarning("Очередь печати", message)
        else:
            messagebox.showinfo("Очередь печати", message)
