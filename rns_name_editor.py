"""Inline RNS-name fields. Refreshing the tree never destroys a pending edit."""
import tkinter as tk

import ui_style


class RnsNameCell(tk.Entry):
    def __init__(self, owner, key, name):
        self.owner, self.group_key = owner, key
        self.value = tk.StringVar(master=owner.tree, value=name)
        self.saved_name = name
        self.pending = False
        self._syncing = False
        tk.Entry.__init__(self, owner.tree, textvariable=self.value,
                          font=ui_style.FONT_BASE, bd=1, relief='solid',
                          bg=ui_style.C_PANEL, fg=ui_style.C_TEXT,
                          insertbackground=ui_style.C_TEXT,
                          readonlybackground=ui_style.C_BG,
                          highlightthickness=1,
                          highlightbackground=ui_style.C_BORDER,
                          highlightcolor=ui_style.C_PRIMARY)
        self.value.trace_add('write', self._changed)
        self.bind('<FocusIn>', self._focus)
        self.bind('<FocusOut>', self._leave)
        self.bind('<Return>', self._accept)
        self.bind('<Escape>', self._cancel)
        self.bind('<Control-s>', self._save)
        self.bind('<MouseWheel>', self._wheel)
        self.bind('<Shift-MouseWheel>', self._wheel_horizontal)

    def _changed(self, *args):
        if self._syncing:
            return
        self.pending = self.value.get() != self.saved_name
        self.configure(highlightbackground=ui_style.C_BORDER,
                       highlightcolor=ui_style.C_PRIMARY)
        if self.pending:
            self.owner._project_dirty = True
            self.owner.project_save_info.set('Имя изменено: Enter или переход из поля — сохранить; Esc — отменить.')
        self.owner._update_project_name_legend()

    def set_saved_name(self, name):
        self._syncing = True
        try:
            self.saved_name = name
            self.value.set(name)
            self.pending = False
            self.configure(highlightbackground=ui_style.C_BORDER,
                           highlightcolor=ui_style.C_PRIMARY)
        finally:
            self._syncing = False

    def sync(self, name):
        if not self.pending:
            self.set_saved_name(name)
        else:
            # An async check may refresh model facts, but not the user's text.
            self.saved_name = name

    def mark_error(self):
        self.configure(highlightbackground=ui_style.C_DANGER,
                       highlightcolor=ui_style.C_DANGER)

    def _focus(self, event=None):
        self.owner._project_select_name_group(self.group_key)

    def _leave(self, event=None):
        if self.pending:
            self.owner.apply_project_rns_name(key=self.group_key, show_error=False)

    def _accept(self, event=None):
        self.owner.apply_project_rns_name(key=self.group_key)
        return 'break'

    def _cancel(self, event=None):
        name = self.owner.excel_meta.get('rns_names', {}).get(self.group_key, self.saved_name)
        self.set_saved_name(name)
        self.owner._update_project_name_legend()
        return 'break'

    def _save(self, event=None):
        self.owner.make_fixed_excel()
        return 'break'

    def _wheel(self, event):
        self.owner.tree.yview_scroll(-int(event.delta / 120), 'units')
        self.owner._schedule_project_name_layout()
        return 'break'

    def _wheel_horizontal(self, event):
        self.owner.tree.xview_scroll(-int(event.delta / 120), 'units')
        self.owner._schedule_project_name_layout()
        return 'break'
