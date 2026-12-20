"""Compact canvas report table; full values are retained for export and copying."""
import tkinter as tk
from tkinter import font as tkfont, ttk

from pdf_report import REPORT_HEADERS, material_cell_colors


def display_cell(value, column):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "✓" if value else ""
    if column == 6 and isinstance(value, (int, float)):
        return "%.3f" % value
    if column == 5 and isinstance(value, (int, float)):
        return "%.1f" % value
    return str(value)


def ellipsize(text, width, measure):
    """Single-line rendering only; the underlying cell value is never shortened."""
    text = str(text).replace("\r", " ").replace("\n", " ").replace("\t", " ")
    if measure(text) <= width:
        return text
    if measure("…") > width:
        return ""
    low, high = 0, len(text)
    while low < high:
        middle = (low + high + 1) // 2
        if measure(text[:middle] + "…") <= width:
            low = middle
        else:
            high = middle - 1
    return text[:low] + "…"


class ReportTable(tk.Frame):
    """Nine-column report. get_rows/copy_cell always use complete BODY data."""
    def __init__(self, master, headers=None, height=7, **kwargs):
        super().__init__(master, **kwargs)
        self.headers = list(headers or REPORT_HEADERS)
        self._rows, self._material_colors = [], []
        self.widths = [42, 88, 280, 210, 102, 78, 132, 64, 116]
        if len(self.headers) != len(self.widths):
            self.widths = [140] * len(self.headers)
        self._cell_font = tkfont.Font(root=self, font=("Arial", 9))
        self._header_font = tkfont.Font(root=self, font=("Arial", 9, "bold"))
        self.row_height = max(26, self._cell_font.metrics("linespace") + 6)
        self.header_height = max(42, 2 * self._header_font.metrics("linespace") + 6)
        self._tip, self._tip_cell, self._copy_after = None, None, None
        self._copy_info_var = tk.StringVar(master=self, value="Двойной клик — копировать полное значение. Наведение — длинный текст.")
        self.header = tk.Canvas(self, height=self.header_height, highlightthickness=0, background="#E8EEF7")
        self.body = tk.Canvas(self, height=max(1, int(height)) * self.row_height,
                              highlightthickness=0, background="white", cursor="hand2",
                              yscrollincrement=self.row_height)
        self.vscroll = ttk.Scrollbar(self, orient="vertical", command=self.body.yview)
        self.hscroll = ttk.Scrollbar(self, orient="horizontal", command=self._scroll_x)
        self.body.configure(yscrollcommand=self.vscroll.set, xscrollcommand=self._xscroll_changed)
        self.header.grid(row=0, column=0, sticky="ew")
        self.body.grid(row=1, column=0, sticky="nsew")
        self.vscroll.grid(row=1, column=1, sticky="ns")
        self.hscroll.grid(row=2, column=0, sticky="ew")
        tk.Label(self, textvariable=self._copy_info_var, anchor="w", font=("Arial", 8),
                 fg="#4B5563").grid(row=3, column=0, columnspan=2, sticky="ew")
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)
        self.body.bind("<Double-1>", self._copy_event)
        self.body.bind("<Motion>", self._hover_event)
        self.body.bind("<Leave>", self._hide_tip)
        self.body.bind("<MouseWheel>", self._wheel)
        self.body.bind("<Shift-MouseWheel>", self._wheel_x)
        self.body.bind("<Button-4>", lambda event: self.body.yview_scroll(-1, "units"))
        self.body.bind("<Button-5>", lambda event: self.body.yview_scroll(1, "units"))
        self.bind("<Destroy>", self._on_destroy, add="+")
        self._draw_headers()
        self.set_rows([])

    def _scroll_x(self, *args):
        self._hide_tip()
        self.body.xview(*args)
        self.header.xview(*args)

    def _xscroll_changed(self, first, last):
        self.hscroll.set(first, last)
        self.header.xview_moveto(first)
        self._hide_tip()

    def _wheel(self, event):
        self._hide_tip()
        if event.delta:
            self.body.yview_scroll(-1 if event.delta > 0 else 1, "units")
        return "break"

    def _wheel_x(self, event):
        self._scroll_x("scroll", -1 if event.delta > 0 else 1, "units")
        return "break"

    def _measure(self, text):
        font = self.__dict__.get("_cell_font")
        return font.measure(text) if font is not None else len(text) * 6

    def _draw_headers(self):
        self.header.delete("all")
        x = 0
        for text, width in zip(self.headers, self.widths):
            self.header.create_rectangle(x, 0, x + width, self.header_height, outline="#C5CFDC", fill="#E8EEF7")
            self.header.create_text(x + 6, self.header_height / 2, text=text, width=width - 12,
                                    anchor="w", font=self._header_font, fill="#111111")
            x += width
        self.header.configure(scrollregion=(0, 0, x, self.header_height))

    def set_rows(self, rows):
        rows = [list(row) for row in rows]
        if rows and rows[0] == self.headers:
            rows = rows[1:]
        if any(len(row) != len(self.headers) for row in rows):
            raise ValueError("Количество ячеек не соответствует заголовкам отчета.")
        self._hide_tip()
        self._clear_copy_flash()
        views = self.body.xview(), self.body.yview()
        positions = [view[0] if isinstance(view, (tuple, list)) and view else 0 for view in views]
        self._rows = rows
        self._material_colors = material_cell_colors(rows) if len(self.headers) >= 3 else ["000000"] * len(rows)
        self.body.delete("all")
        for row_index, row in enumerate(rows):
            x, y = 0, row_index * self.row_height
            for column, (value, width) in enumerate(zip(row, self.widths)):
                self.body.create_rectangle(x, y, x + width, y + self.row_height, fill="white", outline="#D9DFE7")
                self.body.create_text(x + 6, y + self.row_height / 2,
                                      text=ellipsize(display_cell(value, column), width - 12, self._measure),
                                      anchor="w", font=self.__dict__.get("_cell_font", ("Arial", 9)),
                                      fill=self.get_cell_color(row_index, column))
                x += width
        self.body.configure(scrollregion=(0, 0, sum(self.widths), max(1, len(rows)) * self.row_height))
        self.body.yview_moveto(positions[1])
        self.body.xview_moveto(positions[0])
        self.header.xview_moveto(positions[0])

    def get_rows(self):
        return [list(row) for row in self._rows]

    def get_cell_color(self, row, column):
        return "#" + (self._material_colors[row] if column == 2 else "000000")

    def copy_cell(self, row, column):
        if not 0 <= row < len(self._rows) or not 0 <= column < len(self.headers):
            return False
        try:
            self.clipboard_clear()
            self.clipboard_append(display_cell(self._rows[row][column], column))
            self.update_idletasks()
        except tk.TclError:
            info = self.__dict__.get("_copy_info_var")
            if info is not None:
                info.set("Буфер обмена недоступен. Повторите двойной клик.")
            return False
        info = self.__dict__.get("_copy_info_var")
        if info is not None:
            info.set("Скопировано полное значение: %s, строка %d." % (self.headers[column], row + 1))
        return True

    def _hit_cell(self, event):
        x, y = event.x, event.y
        if getattr(event, "widget", self.body) is not self.body:
            x, y = event.x_root - self.body.winfo_rootx(), event.y_root - self.body.winfo_rooty()
        if x < 0 or y < 0:
            return None
        width, height = self.body.winfo_width(), self.body.winfo_height()
        if isinstance(width, (int, float)) and x >= width or isinstance(height, (int, float)) and y >= height:
            return None
        row = int(self.body.canvasy(y) // self.row_height)
        if not 0 <= row < len(self._rows):
            return None
        x, left = self.body.canvasx(x), 0
        for column, width in enumerate(self.widths):
            if left <= x < left + width:
                return row, column, left
            left += width
        return None

    def _copy_event(self, event):
        self._hide_tip()
        cell = self._hit_cell(event)
        if cell is not None:
            row, column, left = cell
            if self.copy_cell(row, column):
                self._clear_copy_flash()
                self.body.create_rectangle(left + 1, row * self.row_height + 1,
                                           left + self.widths[column] - 1, (row + 1) * self.row_height - 1,
                                           outline="#2F5597", width=2, tags="copy-feedback")
                self._copy_after = self.after(700, self._clear_copy_flash)
        return "break"

    copy_event = _copy_event

    def _clear_copy_flash(self):
        token = self.__dict__.get("_copy_after")
        self._copy_after = None
        if token is not None:
            self.after_cancel(token)
        try:
            self.body.delete("copy-feedback")
        except tk.TclError:
            pass

    def _hover_event(self, event):
        cell = self._hit_cell(event)
        if cell == self.__dict__.get("_tip_cell"):
            return
        self._hide_tip()
        self._tip_cell = cell
        if cell is None:
            return
        row, column, _left = cell
        text = display_cell(self._rows[row][column], column)
        if ellipsize(text, self.widths[column] - 12, self._measure) == text:
            return
        tip = tk.Toplevel(self)
        tip.overrideredirect(True)
        tk.Label(tip, text=text, justify="left", wraplength=min(560, self.winfo_screenwidth() - 40),
                 font=("Arial", 9), bg="#FFFBEA", fg="#111111", relief="solid", bd=1,
                 padx=6, pady=4).pack()
        tip.update_idletasks()
        x = min(event.x_root + 12, self.winfo_screenwidth() - tip.winfo_reqwidth() - 12)
        y = event.y_root + 18
        if y + tip.winfo_reqheight() > self.winfo_screenheight() - 12:
            y = event.y_root - tip.winfo_reqheight() - 18
        tip.geometry("+%d+%d" % (max(0, x), max(0, y)))
        self._tip = tip

    def _hide_tip(self, event=None):
        tip = self.__dict__.get("_tip")
        self._tip, self._tip_cell = None, None
        if tip is not None:
            try:
                tip.destroy()
            except tk.TclError:
                pass

    def _on_destroy(self, event):
        if event.widget is self:
            self._hide_tip()
            self._clear_copy_flash()
