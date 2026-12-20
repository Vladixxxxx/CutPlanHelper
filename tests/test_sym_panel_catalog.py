"""Flat shared SYM catalog UI regressions: AST + in-memory Tk/storage stubs only.

No production module imports, user configuration, real Tk, SYM reads or scans.
"""
import ast
import builtins
import copy
import ntpath
from pathlib import Path
import re
import sys
import types
import unittest
from unittest.mock import Mock, patch

PROJECT_DIR = Path(__file__).absolute().parent.parent
PANEL_PATH = PROJECT_DIR / "sym_panel.py"


def source_tree(name):
    path = PROJECT_DIR / name
    return ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))


def load_functions(name, wanted, namespace):
    tree = source_tree(name)
    nodes = [node for node in tree.body
             if isinstance(node, ast.FunctionDef) and node.name in wanted]
    if {node.name for node in nodes} != set(wanted):
        raise AssertionError("Missing source functions")
    exec(compile(ast.Module(body=nodes, type_ignores=[]), str(PROJECT_DIR / name), "exec"), namespace)


class Variable:
    def __init__(self, value="", **kwargs):
        self.value = value
        self.traces = []

    def get(self):
        return self.value

    def set(self, value):
        self.value = value
        for callback in self.traces:
            callback("", "", "write")

    def trace_add(self, mode, callback):
        self.traces.append(callback)


class Widget:
    def __init__(self, master=None, **kwargs):
        self.master = master
        self.options = dict(kwargs)
        self.children = []
        self.bindings = {}
        if master is not None:
            master.children.append(self)

    def pack(self, **kwargs):
        pass

    def grid(self, **kwargs):
        pass

    def configure(self, **kwargs):
        self.options.update(kwargs)

    config = configure

    def cget(self, name):
        return self.options.get(name)

    def bind(self, event, callback):
        self.bindings[event] = callback

    def rowconfigure(self, *args, **kwargs):
        pass

    columnconfigure = rowconfigure

    def xview(self, *args):
        pass

    yview = xview
    set = xview

    def title(self, value):
        self.options["title"] = value

    def geometry(self, value):
        self.options["geometry"] = value

    def destroy(self):
        self.options["destroyed"] = True

    def invoke(self):
        return self.options["command"]()


class Tree(Widget):
    def __init__(self, master=None, **kwargs):
        super().__init__(master, **kwargs)
        self.rows = {}
        self.selected = ()
        self.focused = ""
        self.headings = {}
        self.columns = {}
        self.tags = {}

    def heading(self, key, **kwargs):
        self.headings[key] = kwargs

    def column(self, key, **kwargs):
        self.columns[key] = kwargs

    def tag_configure(self, key, **kwargs):
        self.tags[key] = kwargs

    def insert(self, parent, position, iid=None, values=(), tags=()):
        iid = str(iid) if iid is not None else "i%d" % len(self.rows)
        if iid in self.rows:
            raise AssertionError("Duplicate row id")
        self.rows[iid] = {"values": tuple(values), "tags": tuple(tags)}
        return iid

    def get_children(self):
        return tuple(self.rows)

    def delete(self, iid):
        self.rows.pop(iid)
        self.selected = tuple(item for item in self.selected if item != iid)
        if self.focused == iid:
            self.focused = ""

    def item(self, iid, option=None, **kwargs):
        self.rows[iid].update(kwargs)
        return self.rows[iid][option] if option else dict(self.rows[iid])

    def selection(self):
        return self.selected

    def selection_set(self, items):
        items = (items,) if isinstance(items, str) else tuple(items)
        if not all(item in self.rows for item in items):
            raise AssertionError("Selecting an absent row")
        self.selected = items

    def focus(self, iid=None):
        if iid is not None:
            self.focused = iid
        return self.focused

    def see(self, iid):
        if iid not in self.rows:
            raise AssertionError("Scrolling to an absent row")


def walk_widgets(widget):
    yield widget
    for child in widget.children:
        yield from walk_widgets(child)


def flat_rows(index):
    """The flat metadata-only catalog_rows contract; paths need not exist."""
    rows, seen = [], set()
    for paths in index.values():
        paths = [paths] if isinstance(paths, str) else paths
        for path in paths:
            key = ntpath.normcase(ntpath.abspath(path))
            if key in seen:
                continue
            seen.add(key)
            name = ntpath.basename(path)
            rows.append({"path": path, "file_name": name,
                         "stem": ntpath.splitext(name)[0]})
    return rows


class CatalogPanelTests(unittest.TestCase):
    def setUp(self):
        self.paths = (r"C:\catalog\a\190.1.sym", r"C:\catalog\b\190.1.sym")
        self.state = {"index": {"190.1": list(self.paths)}}
        self.saved_index = copy.deepcopy(self.state["index"])
        self.entries = {"190.1": {"correct_name": "kept name", "source": "manual", "note": "keep note"}}
        self.aliases = {"900.1": "190.1"}
        self.links = {"kept": {"server_name": "kept", "server_path": r"C:\catalog\kept.sym", "source": "manual"}}
        self.events = []
        self.forbidden = Mock(side_effect=AssertionError("Unexpected production file access / scan"))
        safe_builtins = dict(vars(builtins))
        safe_builtins["open"] = self.forbidden
        self.filesystem = types.SimpleNamespace(path=ntpath, listdir=self.forbidden,
                                               walk=self.forbidden, scandir=self.forbidden,
                                               stat=self.forbidden, makedirs=self.forbidden)
        names_scope = {"__builtins__": safe_builtins, "os": self.filesystem, "re": re,
                       "load_entries": Mock(side_effect=lambda: copy.deepcopy(self.entries)),
                       "load_aliases": Mock(side_effect=lambda: dict(self.aliases)),
                       "TRUST_MANUAL": "manual", "TRUST_INNER": "inner"}
        load_functions("naming.py", ("normalize_designation_letters", "clean_part_name", "strip_bracket_note"), names_scope)
        load_functions("sym_names.py", ("canon_code", "split_execution", "build_table", "audit"), names_scope)
        canon = names_scope["canon_code"]

        def remember_name(code, name, source="manual", note=""):
            self.events.append(("name", code, name))
            self.entries[canon(code)] = {"correct_name": name, "source": source, "note": note}

        def remember_alias(wrong, right):
            self.events.append(("alias", wrong, right))
            self.aliases[canon(wrong)] = canon(right)

        def remember_link(name, server_name, server_path="", source="manual"):
            self.events.append(("link", name, server_path))
            self.links[name] = {"server_name": server_name, "server_path": server_path, "source": source}
            return self.links[name]

        self.names = types.SimpleNamespace(
            build_table=Mock(side_effect=names_scope["build_table"]),
            audit=Mock(side_effect=names_scope["audit"]),
            load_entries=names_scope["load_entries"], canon_code=canon, TRUST_MANUAL="manual",
            get_entry=Mock(side_effect=lambda code: copy.deepcopy(self.entries.get(canon(code)))),
            remember_name=Mock(side_effect=remember_name), remember_alias=Mock(side_effect=remember_alias),
            forget_name=Mock(side_effect=lambda code: self.entries.pop(canon(code), None)),
            forget_alias=Mock(side_effect=lambda code: self.aliases.pop(canon(code), None)),
            find_code=Mock(return_value=None), suggest=Mock(return_value=[]),
            apply_memory=self.forbidden, _save_raw=self.forbidden)
        self.index = types.SimpleNamespace(
            catalog_rows=Mock(side_effect=flat_rows),
            load_index=Mock(side_effect=lambda: self.saved_index),
            scan_server=self.forbidden, save_index=self.forbidden)
        self.link_store = types.SimpleNamespace(
            load_links=Mock(side_effect=lambda: copy.deepcopy(self.links)),
            lookup=Mock(side_effect=lambda name: copy.deepcopy(self.links.get(name))),
            stats=Mock(side_effect=lambda: {"total": len(self.links)}),
            remember=Mock(side_effect=remember_link), forget=Mock(side_effect=lambda name: self.links.pop(name, None)),
            SOURCE_MANUAL="manual", SOURCE_LABEL={"manual": "указано вручную"})
        self.getter = Mock(side_effect=lambda: self.state["index"])
        self.refresh = Mock(return_value="parent scan")
        self.folder = Variable(r"C:\shared")
        self.catalog_status = Variable("parent progress")
        self.auto = Variable(True)
        self.cfg = {"search_drive": r"C:\catalog", "sym_last_dir": r"C:\legacy", "sym_auto_update": True}
        self.dialogs = types.SimpleNamespace(askdirectory=Mock(return_value=""), asksaveasfilename=Mock(return_value=""))
        self.messages = types.SimpleNamespace(showinfo=Mock(), showwarning=Mock(), showerror=Mock(), askyesno=Mock(return_value=True))
        ui = types.SimpleNamespace(Frame=Widget, LabelFrame=Widget, Entry=Widget, Button=Widget,
                                   Label=Widget, Checkbutton=Widget, Toplevel=Widget,
                                   StringVar=Variable, BooleanVar=Variable)
        style = types.SimpleNamespace(heading=Mock(), FONT_TITLE="title", FONT_BOLD="bold",
                                      C_PRIMARY="blue", C_SUCCESS="green", C_BG_ALT="gray", C_ACCENT="purple",
                                      C_MUTED="gray", C_BG="white", C_WARNING="yellow", TAG_ERROR="red")
        self.scope = {"__builtins__": safe_builtins, "os": self.filesystem,
                      "tk": ui, "ttk": types.SimpleNamespace(Frame=Widget, Treeview=Tree, Scrollbar=Widget),
                      "file_index": self.index, "sym_names": self.names, "sym_links": self.link_store,
                      "ui_style": style, "filedialog": self.dialogs, "messagebox": self.messages}
        tree = source_tree("sym_panel.py")
        nodes = [node for node in tree.body if isinstance(node, (ast.Assign, ast.FunctionDef, ast.ClassDef))]
        exec(compile(ast.Module(body=nodes, type_ignores=[]), str(PANEL_PATH), "exec"), self.scope)
        self.panel_class = self.scope["SymPanel"]
        self.link_class = self.scope["LinkDialog"]

    def panel(self, shared=True, metadata_probe=None):
        if not shared:
            return self.panel_class(Widget(), self.cfg)
        return self.panel_class(Widget(), self.cfg, catalog_getter=self.getter,
                                refresh_catalog=self.refresh, folder_var=self.folder,
                                catalog_status_var=self.catalog_status, auto_update_var=self.auto,
                                metadata_probe=metadata_probe)

    def select_path(self, panel, path):
        iid = next(iid for iid in panel.tree.get_children() if panel.record_by_iid(iid)["path"] == path)
        panel.tree.selection_set(iid)
        panel.on_select()
        return iid

    def assert_no_scan_or_autosave(self):
        self.forbidden.assert_not_called()
        self.names.remember_name.assert_not_called()
        self.names.remember_alias.assert_not_called()
        self.link_store.remember.assert_not_called()

    def test_saved_shared_index_visible_immediately_without_sym_reads(self):
        panel = self.panel()
        self.getter.assert_called_once_with()
        self.index.catalog_rows.assert_called_once_with(self.state["index"])
        self.index.load_index.assert_not_called()
        self.assertEqual([row["path"] for row in panel.table], list(self.paths))
        self.assertEqual([row["correct_name"] for row in panel.table], ["kept name", "kept name"])
        self.assert_no_scan_or_autosave()

    def test_only_simple_flat_columns_and_duplicate_rows_are_retained(self):
        panel = self.panel()
        expected = ["code", "file_name", "path", "correct_name", "trust"]
        self.assertEqual([item[0] for item in self.scope["VISIBLE"]], expected)
        self.assertEqual(list(panel.tree.options["columns"]), expected)
        self.assertEqual(len(panel.tree.rows), 2)
        self.assertTrue(any(issue["kind"] == "дубликат" for issue in panel.issues))
        self.assertEqual({row["file_name"] for row in panel.table}, {"190.1.sym"})
        self.assert_no_scan_or_autosave()

    def test_shared_variables_are_used_by_widgets_and_name_status_is_separate(self):
        panel = self.panel()
        self.assertIs(panel.folder_var, self.folder)
        self.assertIs(panel.auto_update_var, self.auto)
        self.assertIs(panel.catalog_status_var, self.catalog_status)
        self.assertIsNot(panel.status_var, self.catalog_status)
        widgets = list(walk_widgets(panel))
        self.assertTrue(any(widget.options.get("textvariable") is self.folder for widget in widgets))
        self.assertTrue(any(widget.options.get("variable") is self.auto for widget in widgets))
        self.assertTrue(any(widget.options.get("textvariable") is self.catalog_status for widget in widgets))
        self.assertEqual(self.catalog_status.get(), "parent progress")

    def test_add_button_only_delegates_parent_scan_and_does_not_manage_progress(self):
        panel = self.panel()
        self.getter.reset_mock()
        self.index.catalog_rows.reset_mock()
        self.assertEqual(panel.scan_btn.cget("text"), "Добавить новые файлы")
        panel.scan_btn.config(text="Остановить", state="normal")
        self.assertEqual(panel.scan_btn.invoke(), "parent scan")
        self.refresh.assert_called_once_with()
        self.getter.assert_not_called()
        self.index.catalog_rows.assert_not_called()
        self.assertEqual(panel.scan_btn.cget("text"), "Остановить")
        self.assertEqual(self.catalog_status.get(), "parent progress")
        self.assert_no_scan_or_autosave()

    def test_refresh_uses_latest_getter_and_preserves_selection_and_memory(self):
        panel = self.panel()
        self.select_path(panel, self.paths[1])
        before = copy.deepcopy((self.entries, self.aliases, self.links))
        self.state["index"] = {"001": [r"C:\catalog\001.sym"], "190.1": list(self.paths)}
        self.assertTrue(panel.refresh_catalog_view())
        self.assertEqual(len(panel.table), 3)
        self.assertEqual(panel.current_record()["path"], self.paths[1])
        self.assertEqual(panel.name_var.get(), "kept name")
        self.assertEqual((self.entries, self.aliases, self.links), before)
        self.assertEqual(self.catalog_status.get(), "parent progress")
        self.assert_no_scan_or_autosave()

    def test_fallback_only_reloads_the_same_saved_index_and_shared_folder_key(self):
        panel = self.panel(shared=False)
        self.assertEqual(panel.folder_var.get(), self.cfg["search_drive"])
        self.assertNotEqual(panel.folder_var.get(), self.cfg["sym_last_dir"])
        self.assertTrue(panel.auto_update_var.get())
        self.assertEqual(self.index.load_index.call_count, 1)
        self.saved_index = {"190.1": list(self.paths), "200": [r"C:\catalog\200.sym"]}
        self.assertTrue(panel.scan_folder())
        self.assertEqual(self.index.load_index.call_count, 2)
        self.assertEqual(len(panel.table), 3)
        self.assertIn("3", panel.catalog_status_var.get())
        self.assert_no_scan_or_autosave()

    def test_browse_updates_the_shared_folder_without_scanning_or_legacy_store(self):
        panel = self.panel()
        self.getter.reset_mock()
        self.dialogs.askdirectory.return_value = r"C:\new-catalog"
        panel.browse_folder()
        self.assertEqual(self.folder.get(), r"C:\new-catalog")
        self.assertEqual(self.cfg["search_drive"], r"C:\new-catalog")
        self.assertEqual(self.cfg["sym_last_dir"], r"C:\legacy")
        self.refresh.assert_not_called()
        self.getter.assert_not_called()
        self.assert_no_scan_or_autosave()

    def test_explicit_pending_opens_link_dialog_with_fresh_shared_rows(self):
        panel = self.panel()
        self.state["index"] = {"new": [r"C:\catalog\new.sym"]}
        dialog = Mock(return_value="dialog")
        self.scope["LinkDialog"] = dialog
        pending = ["Excel order"]
        self.assertEqual(panel.open_link_dialog(pending), "dialog")
        owner, table, passed = dialog.call_args.args
        self.assertIs(owner, panel)
        self.assertIs(table, panel.table)
        self.assertIs(passed, pending)
        self.assertEqual([row["path"] for row in table], [r"C:\catalog\new.sym"])
        self.assert_no_scan_or_autosave()

    def test_none_pending_supports_legacy_attribute_but_explicit_empty_stays_empty(self):
        panel = self.panel()
        panel.pending_links = ["legacy pending"]
        dialog = Mock()
        self.scope["LinkDialog"] = dialog
        panel.open_link_dialog()
        self.assertEqual(dialog.call_args.args[2], ["legacy pending"])
        panel.open_link_dialog([])
        self.assertEqual(dialog.call_args.args[2], [])
        self.assert_no_scan_or_autosave()

    def test_manual_name_survives_catalog_update_and_applies_to_duplicate_paths(self):
        panel = self.panel()
        self.select_path(panel, self.paths[1])
        panel.name_var.set("operator name")
        panel.note_var.set("operator note")
        links_before = copy.deepcopy(self.links)
        panel.save_name()
        self.names.remember_name.assert_called_once_with("190.1", "operator name", source="manual", note="operator note")
        self.assertEqual([row["correct_name"] for row in panel.table], ["operator name", "operator name"])
        self.assertEqual(panel.current_record()["path"], self.paths[1])
        self.assertEqual(self.links, links_before)
        self.assertEqual(self.aliases, {"900.1": "190.1"})
        self.assertIn("Запомнено", panel.status_var.get())
        self.assertEqual(self.catalog_status.get(), "parent progress")
        self.forbidden.assert_not_called()

    def test_refresh_error_keeps_previous_view_selection_and_parent_status(self):
        panel = self.panel()
        self.select_path(panel, self.paths[1])
        table = panel.table
        rows = copy.deepcopy(panel.tree.rows)
        self.getter.side_effect = ValueError("injected getter failure")
        self.assertFalse(panel.refresh_catalog_view())
        self.assertIs(panel.table, table)
        self.assertEqual(panel.tree.rows, rows)
        self.assertEqual(panel.current_record()["path"], self.paths[1])
        self.assertEqual(self.catalog_status.get(), "parent progress")
        self.messages.showerror.assert_called_once()
        self.assert_no_scan_or_autosave()

    def test_link_dialog_has_only_name_path_and_uses_selected_duplicate_path(self):
        # Synthetic paths do not exist: inject an explicit metadata probe instead
        # of weakening the real availability check.
        panel = self.panel(metadata_probe=lambda path: True)
        dialog = self.link_class(panel, panel.table, ["order"])
        self.assertEqual(dialog.server_tree.options["columns"], ("name", "path"))
        self.assertEqual(dialog.server_tree.item("s0", "values"), ("190.1", self.paths[0]))
        self.assertEqual(dialog.server_tree.item("s1", "values"), ("190.1", self.paths[1]))
        dialog.pending_tree.selection_set("0")
        dialog.server_tree.selection_set("s1")
        dialog.on_pick_server()
        # Only the exact manual link is remembered; a bare LR alias/name would
        # silently confirm a different revision of the same drawing.
        self.link_store.remember.assert_called_once_with("order", "190.1", server_path=self.paths[1], source="manual")
        self.names.remember_alias.assert_not_called()
        self.names.remember_name.assert_not_called()
        self.assertEqual([event[0] for event in self.events], ["link"])
        self.forbidden.assert_not_called()

    def test_export_has_flat_columns_and_remarks_without_attribute_fields(self):
        panel = self.panel()

        class Sheet:
            def __init__(self):
                self.title = ""
                self.rows = []

            def append(self, row):
                self.rows.append(list(row))

        class Workbook:
            def __init__(self):
                self.active = Sheet()
                self.sheets = [self.active]
                self.saved = None

            def create_sheet(self, title):
                sheet = Sheet()
                sheet.title = title
                self.sheets.append(sheet)
                return sheet

            def save(self, path):
                self.saved = path

        workbook = Workbook()
        stub = types.ModuleType("openpyxl")
        stub.Workbook = Mock(return_value=workbook)
        with patch.dict(sys.modules, {"openpyxl": stub}):
            panel._write_xlsx("mock-target.xlsx")
        self.assertEqual(workbook.saved, "mock-target.xlsx")
        self.assertEqual(workbook.active.rows[0], [item[1] for item in self.scope["VISIBLE"]])
        self.assertTrue(all(len(row) == 5 for row in workbook.active.rows))
        self.assertEqual(workbook.sheets[1].title, "Замечания")
        self.assertEqual(len(workbook.sheets[1].rows), len(panel.issues) + 1)
        self.assert_no_scan_or_autosave()

    def test_panel_source_has_no_attribute_parser_or_separate_scan_imports(self):
        tree = source_tree("sym_panel.py")
        imports = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                imports.update(alias.name for alias in node.names)
            elif isinstance(node, ast.ImportFrom):
                imports.add(node.module)
        self.assertFalse(imports & {"sym_parser", "threading", "ui_safe", "config_store"})
        forbidden = {"scan_sym_folder", "parse_sym_attributes", "apply_memory", "scan_server"}
        calls = {node.func.attr for node in ast.walk(tree)
                 if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)}
        self.assertFalse(calls & forbidden)


if __name__ == "__main__":
    unittest.main()
