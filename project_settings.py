"""Validated settings UI for the full-project workflow; legacy tables are optional."""
import math
import os
import tkinter as tk
from tkinter import ttk, messagebox

import config_store
import project_paths
import rns_logic
import ui_style


def priority_distribution(app):
    variable = getattr(app, 'priority_distribution_var', None)
    return variable.get() if variable is not None else (getattr(app, 'cfg', {}) or {}).get('priority_distribution', 'rank')


def build_settings(app, parent):
    ui_style.heading(parent, 'Настройки проекта', 'Изменения правил применяются только после проверки и сохранения.')
    canvas = tk.Canvas(parent, highlightthickness=0)
    scroll = ttk.Scrollbar(parent, orient='vertical', command=canvas.yview)
    content = tk.Frame(canvas, padx=10)
    window = canvas.create_window((0, 0), window=content, anchor='nw')
    content.bind('<Configure>', lambda event: canvas.configure(scrollregion=canvas.bbox('all')))
    canvas.bind('<Configure>', lambda event: canvas.itemconfigure(window, width=event.width))
    canvas.configure(yscrollcommand=scroll.set)
    canvas.pack(side='left', fill='both', expand=True)
    scroll.pack(side='right', fill='y')
    def section(title):
        frame = tk.LabelFrame(content, text=title, font=ui_style.FONT_TITLE, padx=10, pady=8)
        frame.pack(fill='x', pady=6)
        return frame
    def entry(frame, label, variable, command=None):
        row = tk.Frame(frame)
        row.pack(fill='x', pady=2)
        tk.Label(row, text=label, width=23, anchor='w').pack(side='left')
        tk.Entry(row, textvariable=variable).pack(side='left', fill='x', expand=True)
        if command:
            tk.Button(row, text='Обзор...', command=command).pack(side='left', padx=5)
    project = section('1. Папка проекта')
    entry(project, 'Папка новых запусков:', app.base_copy_dir, app.browse_base_dir)
    entry(project, 'Текущий проект:', app.project_name)
    tk.Label(project, textvariable=app.project_root_info, anchor='w', wraplength=1100).pack(fill='x')
    tk.Label(project, text='Excel можно выбирать из любой папки. В указанной папке создаётся zapusk <номер из Excel>. Смена этой папки относится только к новым запускам; открытый проект не переносится. RNS, исправленный Excel, сверка и карты используют один корень.',
             anchor='w', wraplength=1100).pack(fill='x')
    catalog = section('2. Общий каталог SYM и ручная память')
    entry(catalog, 'Общая папка SYM:', app.search_drive, app.browse_search_dir)
    entry(catalog, 'Дополнительная папка:', app.local_sym_dir, app.browse_local_sym_dir)
    tk.Checkbutton(catalog, text='Автопополнение при старте и каждые 6 часов', variable=app.sym_auto_update_var).pack(anchor='w')
    tk.Label(catalog, textvariable=app.index_status_var, anchor='w', wraplength=1100).pack(fill='x')
    tk.Label(catalog, text='Связи LR + извещение запоминаются только после ручного подтверждения точного SYM. Пополнение каталога их не стирает.',
             anchor='w', wraplength=1100).pack(fill='x')
    template = section('3. RNS: шаблон и папка запуска')
    row = tk.Frame(template)
    row.pack(fill='x')
    app.preset_combo = ttk.Combobox(row, state='readonly', width=45)
    app.preset_combo.pack(side='left', fill='x', expand=True)
    app.preset_combo.bind('<<ComboboxSelected>>', app.on_preset_select)
    tk.Button(row, text='Выбрать шаблон .rns...', command=app.load_template).pack(side='left', padx=5)
    tk.Label(template, text='Общая папка RNS и исправленного Excel:', anchor='w').pack(fill='x')
    tk.Entry(template, textvariable=app.target_rns_dir, state='readonly').pack(fill='x')
    tk.Label(template, text='Папка запуска создаётся автоматически. В ней сохраняется исправленный Excel, '
                           'а после проверки выпускаются RNS: без подпапок, копий SYM и текстовых отчётов. '
                           'Symbol ссылается на выбранный исходный SYM. Толщина берётся из группы Excel, '
                           'толщина внутри SYM не проверяется.',
              anchor='w', justify='left', wraplength=1100).pack(fill='x', pady=5)
    tk.Label(template, text='Готовые RNS перезаписываются. Неподготовленные группы не выпускаются.', anchor='w').pack(fill='x')
    app.settings_check_sym_materials_btn = tk.Checkbutton(
        template, text='Проверять совпадение материалов SYM (необязательно)',
        variable=app.check_sym_materials_var)
    app.settings_check_sym_materials_btn.pack(anchor='w')
    rules = section('4. Ориентация и приоритет')
    app.orientation_mode_var = tk.StringVar(value=app.cfg.get('orientation_mode', 'long_side'))
    app.priority_mode_var = tk.StringVar(value=app.cfg.get('priority_mode', 'group_relative'))
    app.stretch_ratio_var = tk.StringVar(value=str(app.cfg.get('stretch_ratio', 5)))
    tk.Checkbutton(rules, text='Рассчитывать ориентацию', variable=app.orient_enabled_var).pack(anchor='w')
    tk.Radiobutton(rules, text='Автоматически: исходный SYM Orient=1 сохраняется; вытянутые X→5 / Y→6; остальные→7',
                   variable=app.orientation_mode_var, value='long_side').pack(anchor='w')
    entry(rules, 'Порог длинная/короткая:', app.stretch_ratio_var)
    tk.Label(rules, text='Коды: 1 ←; 2 ↑; 3 ←↑; 5 ←→; 6 ↑↓; 7 ←↑→↓; 8 ○. X/Y — исходные оси SYM, не отсортированные стороны.',
             anchor='w', wraplength=1100).pack(fill='x')
    tk.Checkbutton(rules, text='Рассчитывать приоритет', variable=app.prio_enabled_var).pack(anchor='w', pady=(8, 0))
    tk.Radiobutton(rules, text='Отдельно для каждого RNS: крупные детали→1, мелкие→9; равные площади — равный приоритет',
                   variable=app.priority_mode_var, value='group_relative').pack(anchor='w')
    app.priority_distribution_var = tk.StringVar(value=app.cfg.get('priority_distribution', 'rank'))
    tk.Radiobutton(rules, text='По рангу площади: большая панель не сжимает остальные приоритеты в 9',
                   variable=app.priority_distribution_var, value='rank').pack(anchor='w', padx=20)
    tk.Radiobutton(rules, text='Линейно по площади (архивный расчёт)',
                   variable=app.priority_distribution_var, value='linear').pack(anchor='w', padx=20)
    tk.Label(rules, text='Площадь контура из SYM; если её нет — X×Y. Если все площади равны, приоритет 5. Количество и фильтр «Только проблемные» не меняют расчёт.',
             anchor='w', wraplength=1100).pack(fill='x')
    tk.Button(rules, text='Предпросмотр на текущем перечне', command=app._project_preview_rules).pack(anchor='w', pady=5)
    advanced = tk.LabelFrame(rules, text='Расширенные пользовательские правила', padx=8, pady=6)
    show_advanced = tk.BooleanVar(value=False)
    def toggle():
        if show_advanced.get():
            advanced.pack(fill='x', pady=4)
        else:
            advanced.pack_forget()
    tk.Checkbutton(rules, text='Показать ручные / архивные пороги', variable=show_advanced, command=toggle).pack(anchor='w')
    tk.Radiobutton(advanced, text='Использовать ручные правила ориентации', variable=app.orientation_mode_var, value='custom').pack(anchor='w')
    app.orient_rules_tree = app._make_rules_table(advanced, app.orient_rules_tree_cols(), app.orient_rules_tree_heads(),
                                               app.orient_rules_tree_widths(), height=4)
    row = tk.Frame(advanced); row.pack(fill='x')
    for title, command in (('Добавить', app.add_orient_rule), ('Удалить', app.del_orient_rule),
                           ('Выше', app.up_orient_rule), ('Ниже', app.down_orient_rule)):
        tk.Button(row, text=title, command=command).pack(side='left', padx=3)
    tk.Radiobutton(advanced, text='Использовать ручные пороги приоритета', variable=app.priority_mode_var, value='custom').pack(anchor='w')
    app.prio_rules_tree = app._make_rules_table(advanced, app.prio_rules_tree_cols(), app.prio_rules_tree_heads(),
                                             app.prio_rules_tree_widths(), height=4)
    row = tk.Frame(advanced); row.pack(fill='x')
    for title, command in (('Добавить', app.add_prio_rule), ('Удалить', app.del_prio_rule),
                           ('Выше', app.up_prio_rule), ('Ниже', app.down_prio_rule)):
        tk.Button(row, text=title, command=command).pack(side='left', padx=3)
    app._fill_rules_tree(app.orient_rules_tree, app._saved_orient_rules, 'orient')
    app._fill_rules_tree(app.prio_rules_tree, app._saved_prio_rules, 'prio')
    tk.Label(advanced, text='Ручные пороги не используются в автоматическом групповом режиме. SYM Orient=1 сохраняется в любом режиме.',
             anchor='w', wraplength=1100).pack(fill='x')
    appearance = section('5. Оформление')
    app._theme_names = [value[0] for value in ui_style.theme_list()]
    app._theme_titles = [value[1] for value in ui_style.theme_list()]
    app.theme_var = tk.StringVar()
    app.theme_combo = ttk.Combobox(appearance, textvariable=app.theme_var, state='readonly', values=app._theme_titles, width=30)
    app.theme_combo.pack(anchor='w')
    app.theme_combo.current(app._theme_names.index(app.cfg.get('theme', 'light')) if app.cfg.get('theme', 'light') in app._theme_names else 0)
    app.theme_combo.bind('<<ComboboxSelected>>', lambda event: app._on_theme_pick())
    app.accent_var = tk.StringVar(value=app.cfg.get('accent_color') or ui_style.C_PRIMARY)
    row = tk.Frame(appearance); row.pack(fill='x', pady=4)
    app.accent_btn = tk.Button(row, text='Цвет акцента...', command=app._pick_accent, bg=app.accent_var.get())
    app.accent_btn.pack(side='left')
    app.accent_label = tk.Label(row, textvariable=app.accent_var); app.accent_label.pack(side='left', padx=8)
    pdf = section('6. PDF и печать')
    tk.Label(pdf, text='Перед печатью все готовые PDF объединяются в один документ, подтверждённо пустые страницы удаляются. '
                       'В очередь отправляется одно задание. Копии, масштаб и двусторонний режим выбираются в драйвере принтера.',
             anchor='w', wraplength=1100).pack(fill='x')
    app.pdf_panel.build_settings(pdf)
    bottom = tk.Frame(content); bottom.pack(fill='x', pady=10)
    tk.Button(bottom, text='ПРОВЕРИТЬ И СОХРАНИТЬ НАСТРОЙКИ', bg=ui_style.C_PRIMARY, fg='white', command=app._save_settings_click).pack(side='left')
    tk.Label(bottom, text='Память имён и каталог при сохранении настроек не очищаются.', anchor='w').pack(side='left', padx=8)


def validate_settings(app):
    errors = []
    try:
        ratio = float(str(app.stretch_ratio_var.get()).replace(',', '.'))
        if not math.isfinite(ratio) or ratio < 1:
            raise ValueError()
    except (ValueError, TypeError):
        errors.append('Порог вытянутости должен быть конечным числом не меньше 1.')
    if app.orientation_mode_var.get() not in ('long_side', 'custom'):
        errors.append('Неизвестный режим ориентации.')
    if app.priority_mode_var.get() not in ('group_relative', 'custom'):
        errors.append('Неизвестный режим приоритета.')
    if priority_distribution(app) not in ('rank', 'linear'):
        errors.append('Неизвестное распределение приоритетов.')
    if not app.base_copy_dir.get().strip() or not app.project_name.get().strip():
        errors.append('Папка и имя проекта не должны быть пустыми.')
    try:
        app.winfo_rgb(app.accent_var.get())
    except tk.TclError:
        errors.append('Недопустимый цвет акцента.')
    for tree, mode, kind in ((app.orient_rules_tree, app.orientation_mode_var.get(), 'orient'),
                              (app.prio_rules_tree, app.priority_mode_var.get(), 'prio')):
        if mode != 'custom':
            continue
        rows = tree.get_children()
        if not rows:
            errors.append('Таблица ручных правил пуста.')
        for iid in rows:
            values = list(tree.item(iid, 'values'))
            indices = list(range(2, 8)) + [9] if kind == 'orient' else [1, 2, 3]
            try:
                numbers = [float(str(values[index]).replace(',', '.')) for index in indices]
                if not all(math.isfinite(value) and value >= 0 for value in numbers):
                    raise ValueError()
                code = values[9] if kind == 'orient' else values[3]
                if not (rns_logic.valid_orient(code) if kind == 'orient' else rns_logic.valid_priority(code)):
                    raise ValueError()
            except (ValueError, TypeError, IndexError):
                errors.append('Ручное правило содержит неверное число или недопустимый код %s.' % kind)
    return errors


def apply_settings(app):
    _stored, config_error = config_store.read_config_file()
    if getattr(app, '_config_error', '') or config_error:
        messagebox.showerror('Настройки не сохранены',
                             'Файл настроек повреждён или недоступен. Восстановите валидную резервную копию '
                             'и перезапустите программу; настройки по умолчанию не будут записаны поверх неё.', parent=app)
        return False
    if getattr(app, '_project_batch_running', False) or getattr(app, '_first_tab_check_running', False):
        messagebox.showwarning('Настройки', 'Дождитесь завершения проверки или выпуска RNS.', parent=app)
        return False
    errors = validate_settings(app)
    if errors:
        messagebox.showerror('Настройки не сохранены', '\n'.join(errors), parent=app)
        return False
    old_root = app._project_root()
    base, name = app.base_copy_dir.get().strip(), app.project_name.get().strip()
    if os.path.basename(name) != name:
        messagebox.showerror('Настройки', 'Имя проекта должно быть без вложенного пути.', parent=app)
        return False
    try:
        base = project_paths.validate_base(base, app.search_drive.get().strip())
    except ValueError as error:
        messagebox.showerror('Настройки', str(error), parent=app)
        return False
    proposed = (old_root if name == os.path.basename(old_root)
                else os.path.abspath(os.path.join(base, name)))
    if app.grouped_parts:
        if name != os.path.basename(old_root):
            messagebox.showwarning('Смена проекта',
                                   'Перечень уже загружен. Откройте другой проект или очистите перечень; '
                                   'его данные не будут автоматически перенесены в новую папку.', parent=app)
            return False
        # Changing the parent only affects the NEXT imported launch; the opened
        # project's workbook/RNS/PDF stay together in their original folder.
        proposed = old_root
    try:
        project_paths.validate_root(proposed, app.search_drive.get().strip())
    except ValueError as error:
        messagebox.showerror('Настройки', str(error), parent=app)
        return False
    candidate = dict(app.cfg)
    candidate.update(base_copy_dir=base, project_name=name, local_sym_dir=app.local_sym_dir.get().strip(),
                     orientation_mode=app.orientation_mode_var.get(), priority_mode=app.priority_mode_var.get(),
                     priority_distribution=priority_distribution(app),
                     stretch_ratio=float(app.stretch_ratio_var.get().replace(',', '.')),
                     orient_enabled=app.orient_enabled_var.get(), prio_enabled=app.prio_enabled_var.get(),
                     preserve_sym_orient1=True, orient_rules=app._orient_rules(), prio_rules=app._prio_rules(),
                     path_mode='server', create_backup=False,
                     check_sym_materials=app.check_sym_materials_var.get(), target_rns_dir=proposed,
                      check_folder=proposed,
                     theme=app._theme_key(), accent_color=app.accent_var.get(), sym_auto_update_interval=21600,
                     search_drive=app.search_drive.get(), sym_auto_update=app.sym_auto_update_var.get())
    project_rule_keys = ('orientation_mode', 'priority_mode', 'priority_distribution', 'stretch_ratio',
                         'orient_enabled', 'prio_enabled', 'orient_rules', 'prio_rules',
                         'search_drive', 'local_sym_dir', 'check_sym_materials')
    refresh_project = any(candidate.get(key) != app.cfg.get(key) for key in project_rule_keys)
    if not config_store.save_config(candidate):
        messagebox.showerror('Настройки', 'Не удалось записать настройки. Проверьте доступ к папке программы.', parent=app)
        return False
    # Commit shared in-memory settings only after a successful atomic disk write.
    app.cfg.update(candidate)
    app._project_default_base = os.path.abspath(base)
    app._project_committed_root = proposed
    app._apply_theme_now()
    app._update_template_info()
    if app.grouped_parts and refresh_project:
        app._project_data_changed(recheck=True)
    else:
        app._notify_project_context()
    messagebox.showinfo('Настройки', 'Настройки проверены, сохранены и применены.', parent=app)
    return True
