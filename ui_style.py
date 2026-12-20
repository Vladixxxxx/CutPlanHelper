import tkinter as tk
from tkinter import ttk


FONT = "Segoe UI"
BASE_SIZE = 9
FONT_BASE = (FONT, BASE_SIZE)
FONT_BOLD = (FONT, 9, "bold")
FONT_TITLE = (FONT, 10, "bold")
FONT_H1 = (FONT, 13, "bold")
FONT_OK = (FONT, 9, "bold")

C_BG = "#F5F6F8"
C_PANEL = "#FFFFFF"
C_BORDER = "#D0D5DD"
C_TEXT = "#1F2937"
C_MUTED = "#6B7280"
C_BG_ALT = "#E5E7EB"
C_OK_BG = "#DCFCE7"
C_WARN_BG = "#FEF3C7"
C_ROW_ODD = "#F7F8FA"
HEAD_BG = "#E5E7EB"
SEL_BG = "#DBEAFE"

C_PRIMARY = "#2563EB"
C_SUCCESS = "#16A34A"
C_WARNING = "#D97706"
C_DANGER = "#DC2626"
C_INFO = "#0891B2"
C_NEUTRAL = "#4B5563"
C_ACCENT = "#7C3AED"

TAG_OK = "#15803D"
TAG_WARN = "#C2410C"
TAG_ERROR = "#B91C1C"
TAG_INFO = "#1D4ED8"
TAG_MUTED = "#4B5563"


def setup_theme(root):
    global_fonts(root)
    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass
    style.configure(".", font=FONT_BASE, background=C_BG, foreground=C_TEXT)
    style.configure("TFrame", background=C_BG)
    style.configure("TLabel", background=C_BG, foreground=C_TEXT, font=FONT_BASE)
    style.configure("TButton", font=FONT_BASE, padding=(10, 5))
    style.configure("TCheckbutton", background=C_BG, foreground=C_TEXT, font=FONT_BASE)
    style.configure("TRadiobutton", background=C_BG, foreground=C_TEXT, font=FONT_BASE)
    style.configure("TLabelframe", background=C_BG, bordercolor=C_BORDER,
                    relief="solid", borderwidth=1)
    style.configure("TLabelframe.Label", background=C_BG, foreground=C_PRIMARY,
                    font=FONT_TITLE)
    style.configure("TNotebook", background=C_BG, borderwidth=0)
    style.configure("TNotebook.Tab", font=FONT_BOLD, padding=(16, 8),
                    background=HEAD_BG, foreground=C_NEUTRAL)
    style.map("TNotebook.Tab",
              background=[("selected", C_PANEL)],
              foreground=[("selected", C_PRIMARY)])
    style.configure("Treeview", font=FONT_BASE, rowheight=24,
                    background=C_PANEL, fieldbackground=C_PANEL, foreground=C_TEXT,
                    borderwidth=1, relief="solid")
    style.configure("Treeview.Heading", font=FONT_BOLD, background=HEAD_BG,
                    foreground=C_TEXT, padding=(6, 6), relief="flat")
    style.map("Treeview.Heading", background=[("active", SEL_BG)])
    style.map("Treeview", background=[("selected", SEL_BG)],
              foreground=[("selected", C_TEXT)])
    style.configure("TEntry", fieldbackground=C_PANEL, foreground=C_TEXT,
                    bordercolor=C_BORDER, padding=3)
    style.configure("TCombobox", fieldbackground=C_PANEL, foreground=C_TEXT, padding=3)
    style.configure("Vertical.TScrollbar", background=HEAD_BG, troughcolor=C_BG,
                    bordercolor=C_BG, arrowcolor=C_NEUTRAL)
    style.configure("Horizontal.TScrollbar", background=HEAD_BG, troughcolor=C_BG,
                    bordercolor=C_BG, arrowcolor=C_NEUTRAL)
    style.configure("TLabelframe.Label", font=FONT_TITLE)


def make_root(root):
    root.configure(bg=C_BG)
    setup_theme(root)


def card(parent, title=None, pad=10):
    frame = tk.LabelFrame(parent, text=title or "", font=FONT_TITLE,
                          fg=C_PRIMARY, bg=C_BG, bd=1, relief="solid",
                          padx=pad, pady=pad)
    return frame


def flat_frame(parent, pad=0, bg=None):
    return tk.Frame(parent, bg=bg or C_BG, padx=pad, pady=pad)


def button(parent, text, command, kind="normal", width=None, side=None, padx=0, pady=0):
    colors = {
        "primary": (C_PRIMARY, "white"),
        "success": (C_SUCCESS, "white"),
        "warning": (C_WARNING, "white"),
        "danger": (C_DANGER, "white"),
        "info": (C_INFO, "white"),
        "accent": (C_ACCENT, "white"),
        "neutral": (C_NEUTRAL, "white"),
        "normal": ("#E5E7EB", C_TEXT),
    }
    bg, fg = colors.get(kind, colors["normal"])
    kw = dict(text=text, command=command, bg=bg, fg=fg, font=FONT_BOLD,
              bd=0, relief="flat", padx=12, pady=6, cursor="hand2",
              activebackground=bg, activeforeground=fg)
    if width:
        kw["width"] = width
    btn = tk.Button(parent, **kw)
    btn.bind("<Enter>", lambda e, b=btn, c=bg: b.configure(bg=_lighten(c)))
    btn.bind("<Leave>", lambda e, b=btn, c=bg: b.configure(bg=c))
    if side:
        btn.pack(side=side, padx=padx, pady=pady)
    return btn


def _lighten(color):
    try:
        r = int(color[1:3], 16)
        g = int(color[3:5], 16)
        b = int(color[5:7], 16)
        r = min(255, int(r + (255 - r) * 0.18))
        g = min(255, int(g + (255 - g) * 0.18))
        b = min(255, int(b + (255 - b) * 0.18))
        return "#%02X%02X%02X" % (r, g, b)
    except Exception:
        return color


def heading(parent, text, sub=None):
    frame = flat_frame(parent, pad=0)
    frame.pack(fill="x", padx=2, pady=(0, 6))
    tk.Label(frame, text=text, font=FONT_H1, fg=C_TEXT, bg=C_BG,
             anchor="w").pack(fill="x")
    if sub:
        tk.Label(frame, text=sub, font=FONT_BASE, fg=C_MUTED, bg=C_BG,
                 anchor="w", justify="left").pack(fill="x")
    return frame


def label(parent, textvariable=None, text=None, muted=False, bold=False, fg=None, wrap=None):
    kw = dict(bg=C_BG, anchor="w", justify="left",
              font=FONT_BOLD if bold else FONT_BASE,
              fg=fg or (C_MUTED if muted else C_TEXT))
    if textvariable is not None:
        kw["textvariable"] = textvariable
    else:
        kw["text"] = text or ""
    if wrap:
        kw["wraplength"] = wrap
    return tk.Label(parent, **kw)


def entry(parent, variable, width=40):
    return tk.Entry(parent, textvariable=variable, width=width, font=FONT_BASE,
                    bg=C_PANEL, fg=C_TEXT, bd=1, relief="solid",
                    highlightthickness=0)


def combo(parent, variable=None, values=None, width=30, readonly=True):
    cb = ttk.Combobox(parent, textvariable=variable, values=values or [],
                      width=width, font=FONT_BASE,
                      state="readonly" if readonly else "normal")
    return cb


def tree(parent, columns, headings, widths, anchors=None, height=14):
    wrap = tk.Frame(parent, bg=C_BG)
    wrap.pack(fill="both", expand=True)
    vsb = ttk.Scrollbar(wrap, orient="vertical")
    hsb = ttk.Scrollbar(wrap, orient="horizontal")
    tv = ttk.Treeview(wrap, columns=columns, show="headings", height=height,
                      yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    vsb.config(command=tv.yview)
    hsb.config(command=tv.xview)
    vsb.pack(side="right", fill="y")
    hsb.pack(side="bottom", fill="x")
    tv.pack(side="left", fill="both", expand=True)
    for i, c in enumerate(columns):
        tv.heading(c, text=headings[i])
        anchor = (anchors[i] if anchors else ("w" if i in (1,) else "center"))
        tv.column(c, width=widths[i], anchor=anchor)
    return tv


def row(parent, pady=2):
    f = tk.Frame(parent, bg=C_BG)
    f.pack(fill="x", pady=pady)
    return f


def separator(parent):
    sep = tk.Frame(parent, bg=C_BORDER, height=1)
    sep.pack(fill="x", pady=6)
    return sep


def tag_config(tv):
    tv.tag_configure("ok", foreground=TAG_OK)
    tv.tag_configure("warn", foreground=TAG_WARN)
    tv.tag_configure("error", foreground=TAG_ERROR)
    tv.tag_configure("info", foreground=TAG_INFO)
    tv.tag_configure("muted", foreground=TAG_MUTED)
    tv.tag_configure("zebra", background=C_ROW_ODD)
    return tv

def normalize_tree(tree):
    tree.tag_configure("odd", background=C_ROW_ODD)
    tree.tag_configure("even", background=C_PANEL)
    return tree


def card_title(parent, text, color=None, pad=8):
    lf = tk.LabelFrame(parent, text=text, font=FONT_TITLE,
                       fg=color or C_PRIMARY, bg=C_BG, bd=1, relief="solid",
                       padx=pad, pady=pad)
    return lf


def hint(parent, text, wrap=520):
    return tk.Label(parent, text=text, font=FONT_BASE, fg=C_MUTED, bg=C_BG,
                    anchor="w", justify="left", wraplength=wrap)


def field_row(parent, label, widget, label_width=22, pady=2):
    f = tk.Frame(parent, bg=C_BG)
    f.pack(fill="x", pady=pady)
    tk.Label(f, text=label, width=label_width, anchor="w", bg=C_BG, fg=C_TEXT,
             font=FONT_BASE).pack(side="left")
    widget.pack(side="left", padx=4)
    return f


def style_treeview(tv):
    tv.tag_configure("ok", foreground=TAG_OK)
    tv.tag_configure("warn", foreground=TAG_WARN)
    tv.tag_configure("error", foreground=TAG_ERROR)
    tv.tag_configure("info", foreground=TAG_INFO)
    tv.tag_configure("muted", foreground=TAG_MUTED)
    tv.tag_configure("manual", foreground=TAG_INFO)
    tv.tag_configure("checkrow", background=_mix(C_PRIMARY, C_PANEL, 0.92))
    tv.tag_configure("checkrow_odd", background=_mix(C_PRIMARY, C_PANEL, 0.86))
    tv.tag_configure("odd", background=C_ROW_ODD)
    return tv


def toolbar(parent, pady=4):
    f = tk.Frame(parent, bg=C_BG)
    f.pack(fill="x", pady=pady)
    return f


def scroll_area(parent):
    canvas = tk.Canvas(parent, borderwidth=0, highlightthickness=0, bg=C_BG)
    bar = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
    inner = tk.Frame(canvas, bg=C_BG)
    inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    win = canvas.create_window((0, 0), window=inner, anchor="nw")

    def _resize(e):
        canvas.itemconfigure(win, width=e.width)

    canvas.bind("<Configure>", _resize)
    canvas.configure(yscrollcommand=bar.set)
    bar.pack(side="right", fill="y")
    canvas.pack(side="left", fill="both", expand=True)

    def _wheel(e):
        canvas.yview_scroll(int(-1 * (e.delta / 120)), "units")

    canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _wheel))
    canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))
    return inner

def section(parent, text, color=None, padx=10, pady=8, pack=None):
    lf = tk.LabelFrame(parent, text=text, font=FONT_TITLE,
                       fg=color or C_PRIMARY, bg=C_BG, bd=1, relief="solid",
                       padx=padx, pady=pady)
    if pack is not False:
        lf.pack(fill=pack or "x", pady=6)
    return lf

def global_fonts(root):
    import tkinter.font as tkfont
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont",
                 "TkCaptionFont", "TkSmallCaptionFont", "TkIconFont", "TkTooltipFont"):
        try:
            f = tkfont.nametofont(name)
            f.configure(family=FONT, size=BASE_SIZE, weight="normal")
        except Exception:
            pass
    try:
        tkfont.nametofont("TkHeadingFont").configure(
            family=FONT, size=BASE_SIZE, weight="bold")
    except Exception:
        pass
    try:
        root.option_add("*Font", (FONT, BASE_SIZE))
        root.option_add("*TCombobox*Listbox.font", (FONT, BASE_SIZE))
        root.option_add("*Entry.font", (FONT, BASE_SIZE))
        root.option_add("*Text.font", (FONT, BASE_SIZE))
        root.option_add("*Listbox.font", (FONT, BASE_SIZE))
    except Exception:
        pass

BTN_COLORS = {
    "primary": (C_PRIMARY, "white"),
    "success": (C_SUCCESS, "white"),
    "warning": (C_WARNING, "white"),
    "danger": (C_DANGER, "white"),
    "info": (C_INFO, "white"),
    "accent": (C_ACCENT, "white"),
    "neutral": (C_NEUTRAL, "white"),
    "normal": (C_BG_ALT, C_TEXT),
}


def _pick_kind(bg, fg):
    bg = str(bg).strip()
    fg = str(fg).strip()
    for kind in ("primary", "success", "warning", "danger", "info", "accent"):
        if bg.upper() == BTN_COLORS[kind][0].upper():
            return kind
    if bg in ("SystemButtonFace", "SystemButtonText") or bg.upper() == C_BG_ALT.upper():
        if fg.upper() in (TAG_ERROR.upper(), C_DANGER.upper()):
            return "danger"
        return "normal"
    if bg.upper() in (C_OK_BG.upper(),):
        return "success"
    if bg.upper() in (C_WARN_BG.upper(),):
        return "warning"
    try:
        if bg.startswith("#") and len(bg) == 7:
            r = int(bg[1:3], 16)
            g = int(bg[3:5], 16)
            b = int(bg[5:7], 16)
            if r > 235 and g > 235 and b > 235:
                return "normal"
    except Exception:
        pass
    return "normal"


def paint_button(btn, kind=None):
    old_bg = str(btn.cget("bg"))
    old_fg = str(btn.cget("fg"))
    if kind is None:
        kind = _pick_kind(old_bg, old_fg)
    bg, fg = BTN_COLORS.get(kind, BTN_COLORS["normal"])
    try:
        big = str(btn.cget("font")).startswith(str(FONT_H1)) or "13" in str(btn.cget("font"))
    except Exception:
        big = False
    btn.configure(bg=bg, fg=fg, font=FONT_TITLE if big else FONT_BOLD,
                  relief="flat", bd=0, padx=12, pady=6,
                  activebackground=_lighten(bg), activeforeground=fg,
                  cursor="hand2")
    btn.bind("<Enter>", lambda e, b=btn, c=bg: b.configure(bg=_lighten(c)))
    btn.bind("<Leave>", lambda e, b=btn, c=bg: b.configure(bg=c))
    try:
        btn.configure(disabledforeground=C_MUTED)
    except Exception:
        pass
    return btn


def normalize_buttons(root):
    count = 0
    def walk(w):
        nonlocal count
        for c in w.winfo_children():
            try:
                if c.winfo_class() == "Button":
                    paint_button(c)
                    count += 1
            except Exception:
                pass
            walk(c)
    walk(root)
    return count

THEME_LIGHT = {
    "C_BG": "#F5F6F8", "C_PANEL": "#FFFFFF", "C_BORDER": "#D0D5DD",
    "C_TEXT": "#1F2937", "C_MUTED": "#6B7280", "C_BG_ALT": "#E5E7EB",
    "C_OK_BG": "#DCFCE7", "C_WARN_BG": "#FEF3C7", "C_ROW_ODD": "#F7F8FA",
    "C_PRIMARY": "#2563EB", "C_SUCCESS": "#16A34A", "C_WARNING": "#D97706",
    "C_DANGER": "#DC2626", "C_INFO": "#0891B2", "C_NEUTRAL": "#4B5563",
    "C_ACCENT": "#7C3AED", "TAG_OK": "#15803D", "TAG_WARN": "#C2410C",
    "TAG_ERROR": "#B91C1C", "TAG_INFO": "#1D4ED8", "TAG_MUTED": "#4B5563",
    "HEAD_BG": "#E5E7EB", "SEL_BG": "#DBEAFE",
}

THEME_DARK = {
    "C_BG": "#1E1F22", "C_PANEL": "#2B2D31", "C_BORDER": "#3F4147",
    "C_TEXT": "#E6E7EA", "C_MUTED": "#9BA0A8", "C_BG_ALT": "#35373C",
    "C_OK_BG": "#1B3A28", "C_WARN_BG": "#3D2E14", "C_ROW_ODD": "#26282C",
    "C_PRIMARY": "#3B82F6", "C_SUCCESS": "#22C55E", "C_WARNING": "#F59E0B",
    "C_DANGER": "#EF4444", "C_INFO": "#06B6D4", "C_NEUTRAL": "#6B7280",
    "C_ACCENT": "#A78BFA", "TAG_OK": "#4ADE80", "TAG_WARN": "#FBBF24",
    "TAG_ERROR": "#F87171", "TAG_INFO": "#60A5FA", "TAG_MUTED": "#9BA0A8",
    "HEAD_BG": "#3F4147", "SEL_BG": "#1E3A5F",
}

THEME_BLUE = {
    "C_BG": "#EAF2FB", "C_PANEL": "#FFFFFF", "C_BORDER": "#A8C4E0",
    "C_TEXT": "#10243A", "C_MUTED": "#4E6580", "C_BG_ALT": "#D3E3F3",
    "C_OK_BG": "#D6EFDC", "C_WARN_BG": "#FBEBC8", "C_ROW_ODD": "#F2F8FE",
    "C_PRIMARY": "#1D4ED8", "C_SUCCESS": "#0F7B3F", "C_WARNING": "#B45309",
    "C_DANGER": "#B91C1C", "C_INFO": "#0E7490", "C_NEUTRAL": "#3D556E",
    "C_ACCENT": "#5B21B6", "TAG_OK": "#0F7B3F", "TAG_WARN": "#B45309",
    "TAG_ERROR": "#B91C1C", "TAG_INFO": "#1D4ED8", "TAG_MUTED": "#4E6580",
    "HEAD_BG": "#D3E3F3", "SEL_BG": "#BBD6F2",
}

THEME_KEYS = ("light", "dark", "blue", "custom")
COLOR_KEYS = tuple(THEME_LIGHT.keys())


def theme_list():
    return [("light", "Светлая"), ("dark", "Тёмная"), ("blue", "Синяя"),
            ("custom", "Своя (свой цвет)")]


def current_palette():
    return {k: globals().get(k) for k in COLOR_KEYS}


def build_palette(key, accent=None):
    if key == "custom":
        base = dict(THEME_LIGHT)
        if accent:
            base["C_PRIMARY"] = accent
            base["TAG_INFO"] = accent
            base["SEL_BG"] = _mix(accent, "#FFFFFF", 0.85)
            base["HEAD_BG"] = _mix(accent, "#FFFFFF", 0.88)
            base["C_BORDER"] = _mix(accent, "#FFFFFF", 0.62)
        return base
    if key == "dark":
        return dict(THEME_DARK)
    if key == "blue":
        return dict(THEME_BLUE)
    return dict(THEME_LIGHT)


def _mix(a, b, ratio):
    try:
        ar = [int(a[1:3], 16), int(a[3:5], 16), int(a[5:7], 16)]
        br = [int(b[1:3], 16), int(b[3:5], 16), int(b[5:7], 16)]
        out = [int(ar[i] * (1 - ratio) + br[i] * ratio) for i in range(3)]
        return "#%02X%02X%02X" % tuple(max(0, min(255, v)) for v in out)
    except Exception:
        return a


def set_palette(palette):
    g = globals()
    for k in COLOR_KEYS:
        if k in palette and palette[k]:
            g[k] = palette[k]


def _recolor_widget(w, mapping):
    changed = False
    for opt in ("bg", "fg", "background", "foreground", "activebackground",
                "activeforeground", "selectbackground", "selectforeground",
                "fieldbackground", "highlightbackground", "highlightcolor",
                "insertbackground", "troughcolor", "disabledforeground"):
        try:
            cur = str(w.cget(opt))
        except Exception:
            continue
        new = mapping.get(cur.upper())
        if new:
            try:
                w.configure(**{opt: new})
                changed = True
            except Exception:
                pass
    return changed


def recolor_tree(root, old, new):
    mapping = {}
    for k in COLOR_KEYS:
        o = old.get(k)
        n = new.get(k)
        if o and n and str(o).upper() != str(n).upper():
            mapping[str(o).upper()] = n
    if not mapping:
        return 0
    count = 0
    def walk(w):
        nonlocal count
        for c in w.winfo_children():
            if _recolor_widget(c, mapping):
                count += 1
            walk(c)
    walk(root)
    return count


def apply_theme(root, key, accent=None):
    old = current_palette()
    palette = build_palette(key, accent)
    set_palette(palette)
    setup_theme(root)
    recolor_tree(root, old, palette)
    fix_default_colors(root)
    normalize_buttons(root)
    try:
        root.configure(bg=C_BG)
    except Exception:
        pass
    return palette

def fix_default_colors(root, base_bg=None):
    base_bg = base_bg or C_BG
    count = [0]

    def walk(w, parent_bg):
        for c in w.winfo_children():
            cls = c.winfo_class()
            if cls.startswith("T") and cls not in ("Text",):
                walk(c, parent_bg)
                continue
            try:
                own = str(c.cget("bg"))
            except Exception:
                own = None
            is_sys = own is None or own.startswith("System")
            if is_sys and parent_bg:
                try:
                    if cls == "Listbox":
                        c.configure(bg=C_PANEL, fg=C_TEXT, selectbackground=SEL_BG,
                                    selectforeground=C_TEXT, highlightthickness=1,
                                    highlightbackground=C_BORDER)
                    elif cls == "Canvas":
                        c.configure(bg=parent_bg, highlightthickness=0, bd=0)
                    elif cls in ("Checkbutton", "Radiobutton"):
                        c.configure(bg=parent_bg, activebackground=parent_bg,
                                    selectcolor=C_PANEL, fg=C_TEXT,
                                    activeforeground=C_TEXT)
                    elif cls == "Text":
                        c.configure(bg=C_PANEL, fg=C_TEXT, insertbackground=C_TEXT,
                                    selectbackground=SEL_BG, selectforeground=C_TEXT)
                    else:
                        c.configure(bg=parent_bg)
                        if cls == "Label":
                            try:
                                if str(c.cget("fg")).startswith("System"):
                                    c.configure(fg=C_TEXT)
                            except Exception:
                                pass
                    count[0] += 1
                except Exception:
                    pass
            child_bg = parent_bg if is_sys else own
            walk(c, child_bg)

    walk(root, base_bg)
    return count[0]
