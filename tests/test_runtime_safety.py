"""Runtime safety checks without importing or launching the real Tk UI."""
import ast
import builtins
from contextlib import contextmanager
import copy
import importlib.util
import io
import os
from pathlib import Path
import shutil
import sys
import tempfile
import threading
import types
import unittest
from unittest.mock import Mock, patch

PROJECT_DIR = Path(__file__).absolute().parent.parent
TESTS_DIR = PROJECT_DIR / "tests"
UI_PATH = PROJECT_DIR / "ui.py"
MAIN_PATH = PROJECT_DIR / "main.py"
sys.path.insert(0, str(PROJECT_DIR))
import ui_safe


@contextmanager
def checked_temp_data():
    parent = TESTS_DIR.resolve()
    target = Path(tempfile.mkdtemp(prefix="_runtime_safety_", dir=str(parent))).resolve()
    if target.parent != parent or not target.name.startswith("_runtime_safety_"):
        raise AssertionError("Unexpected temporary directory target")
    try:
        yield target
    finally:
        # Verify the resolved absolute deletion target before cleanup.
        resolved = target.resolve()
        if resolved != target or resolved.parent != parent or not resolved.name.startswith("_runtime_safety_"):
            raise AssertionError("Refusing unexpected cleanup target")
        shutil.rmtree(str(resolved))


def load_main(config):
    spec = importlib.util.spec_from_file_location("_cutplan_main_safety", str(MAIN_PATH))
    module = importlib.util.module_from_spec(spec)
    with patch.dict(sys.modules, {"config_store": config}):
        spec.loader.exec_module(module)
    return module


def ui_method_node(name):
    tree = ast.parse(UI_PATH.read_text(encoding="utf-8-sig"), filename=str(UI_PATH))
    owner = next(n for n in tree.body if isinstance(n, ast.ClassDef) and n.name == "RadanApp")
    return copy.deepcopy(next(n for n in owner.body if isinstance(n, ast.FunctionDef) and n.name == name))


def ui_method(name, **globals_):
    node = ui_method_node(name)
    module = ast.Module(body=[node], type_ignores=[])
    namespace = dict(globals_)
    exec(compile(module, str(UI_PATH), "exec"), namespace)
    return namespace[name]


def fake_os(isdir=True, exists=True):
    path = types.SimpleNamespace(join=os.path.join, basename=os.path.basename,
                                 dirname=os.path.dirname, abspath=os.path.abspath,
                                 normcase=os.path.normcase, normpath=os.path.normpath,
                                 commonpath=os.path.commonpath, sep=os.sep,
                                 isdir=Mock(return_value=isdir), exists=Mock(return_value=exists))
    return types.SimpleNamespace(path=path, sep=os.sep,
                                 makedirs=Mock(side_effect=AssertionError("Unexpected mkdir")),
                                 walk=Mock(side_effect=AssertionError("Unexpected real walk")),
                                 scandir=Mock(side_effect=AssertionError("Unexpected enumeration")),
                                 listdir=Mock(side_effect=AssertionError("Unexpected enumeration")))


class MainSafetyTests(unittest.TestCase):
    def test_dependency_dll_failure_is_detected_without_a_real_tk_popup(self):
        config = types.SimpleNamespace(DATA_DIR=str(TESTS_DIR))
        module = load_main(config)
        tk = types.SimpleNamespace(Tk=Mock(side_effect=AssertionError("Real Tk popup forbidden")))
        def dependency(name):
            if name == "fitz":
                raise OSError("DLL load failed: api-ms-win-core-sysinfo-l1-2-0.dll")
            return object()
        with patch.dict(sys.modules, {"config_store": config, "tkinter": tk}), \
             patch.object(module.importlib, "import_module", side_effect=dependency) as imports, \
             patch.object(module, "_fatal") as fatal, patch.object(module.logging, "exception"):
            result = module._check_dependencies()
        self.assertFalse(result)
        self.assertEqual([c.args[0] for c in imports.call_args_list],
                         ["fitz", "PIL.Image", "PIL.ImageTk", "openpyxl", "tkinter"])
        fatal.assert_called_once()
        self.assertIn("api-ms-win-core-sysinfo-l1-2-0.dll", fatal.call_args.args[0])
        tk.Tk.assert_not_called()

    def test_all_dependencies_import_successfully_without_loading_ui(self):
        module = load_main(types.SimpleNamespace(DATA_DIR=str(TESTS_DIR)))
        with patch.object(module.importlib, "import_module", return_value=object()) as imports, \
             patch.object(module, "_fatal") as fatal:
            self.assertTrue(module._check_dependencies())
        self.assertEqual(imports.call_count, 5)
        fatal.assert_not_called()

    def test_unhandled_error_log_uses_stub_data_dir_not_python_installation(self):
        with checked_temp_data() as data:
            config = types.SimpleNamespace(DATA_DIR=str(data))
            module = load_main(config)
            expected = data / "ошибка.log"
            python_executable = TESTS_DIR / "__python_installation_mock__" / "python.exe"
            actual_open, actual_makedirs = builtins.open, os.makedirs
            writes, directories = [], []
            def guarded_open(path, mode="r", *args, **kwargs):
                self.assertEqual(Path(path).absolute(), expected)
                self.assertEqual(mode, "w")
                writes.append(Path(path).absolute())
                return actual_open(path, mode, *args, **kwargs)
            def guarded_makedirs(path, *args, **kwargs):
                self.assertEqual(Path(path).absolute(), data)
                directories.append(Path(path).absolute())
                return actual_makedirs(path, *args, **kwargs)
            try:
                raise RuntimeError("runtime safety log probe")
            except RuntimeError:
                error = sys.exc_info()
            with patch.dict(sys.modules, {"config_store": config}), \
                 patch.object(module.sys, "executable", str(python_executable)), \
                 patch.object(builtins, "open", side_effect=guarded_open), \
                 patch.object(module.os, "makedirs", side_effect=guarded_makedirs):
                module._log_unhandled(*error)
            self.assertEqual(writes, [expected])
            self.assertEqual(directories, [data])
            with actual_open(str(expected), encoding="utf-8") as stream:
                self.assertIn("runtime safety log probe", stream.read())
            self.assertFalse(python_executable.parent.exists())


class ThreadSafetyTests(unittest.TestCase):
    def test_worker_never_touches_tk_and_closed_queue_reports_failure(self):
        ui_safe._dispatcher.stop()
        widget = types.SimpleNamespace(after=Mock(side_effect=AssertionError("tk from worker")),
                                       winfo_exists=Mock(return_value=True))
        callback, results, errors = Mock(), [], []
        def worker():
            try:
                results.append(ui_safe.ui_call(widget, callback, "payload"))
            except Exception as error:
                errors.append(error)
        with patch.object(ui_safe.logging, "warning"):
            thread = threading.Thread(target=worker)
            thread.start()
            thread.join(timeout=5)
        self.assertFalse(thread.is_alive())
        self.assertEqual(errors, [])
        self.assertEqual(results, [False])
        callback.assert_not_called()
        widget.after.assert_not_called()
        widget.winfo_exists.assert_not_called()
        ui_safe._dispatcher = ui_safe._Dispatcher()

    def test_worker_result_is_delivered_only_by_main_thread_drain(self):
        ui_safe._dispatcher.stop()
        ui_safe._dispatcher = ui_safe._Dispatcher()
        widget = types.SimpleNamespace(after=Mock(return_value=None), winfo_exists=Mock(return_value=True))
        ui_safe.drain_pending(widget)
        delivered = []
        def worker():
            ui_safe.ui_call(widget, delivered.append, 'payload')
        thread = threading.Thread(target=worker)
        thread.start(); thread.join(timeout=5)
        self.assertEqual(delivered, [])
        self.assertEqual(len(ui_safe._dispatcher.queue), 1)
        ui_safe.drain_pending(widget)
        self.assertEqual(delivered, ['payload'])
        self.assertEqual(list(ui_safe._dispatcher.queue), [])


class UiStructureSafetyTests(unittest.TestCase):
    def test_orientation_columns_headers_widths_and_rows_all_have_eleven_values(self):
        owner = object()
        cols = ui_method("orient_rules_tree_cols")(owner)
        heads = ui_method("orient_rules_tree_heads")(owner)
        widths = ui_method("orient_rules_tree_widths")(owner)
        self.assertEqual(len(cols), 11)
        self.assertEqual(len(set(cols)), 11)
        self.assertEqual(cols[1], "align")
        self.assertEqual(len(heads), len(cols))
        self.assertEqual(len(widths), len(cols))
        values = ui_method("_rule_values")
        for rule in ({}, {"enabled": False, "align": "short_x", "value": 6, "note": "probe"}):
            row = values(owner, rule, "orient")
            self.assertEqual(len(row), len(cols))
            self.assertEqual(row[1], rule.get("align", "long_x"))

    def test_conflict_dialog_uses_self_not_an_absent_self_root(self):
        node = ui_method_node("show_local_conflicts")
        forbidden = [n for n in ast.walk(node) if isinstance(n, ast.Attribute)
                     and isinstance(n.value, ast.Name) and n.value.id == "self" and n.attr == "root"]
        self.assertEqual(forbidden, [])
        dialog = next(n for n in ast.walk(node) if isinstance(n, ast.Call)
                      and isinstance(n.func, ast.Attribute) and n.func.attr == "Toplevel")
        self.assertIsInstance(dialog.args[0], ast.Name)
        self.assertEqual(dialog.args[0].id, "self")

    def test_listing_template_presets_does_not_require_makedirs(self):
        filesystem = fake_os()
        template_dir = str(PROJECT_DIR / "__template_mock_only__")
        preset = os.path.join(template_dir, "preset.rns")
        glob = types.SimpleNamespace(glob=Mock(return_value=[preset]))
        config = types.SimpleNamespace(TEMPLATES_DIR=template_dir)
        owner = types.SimpleNamespace(preset_combo={}, cfg={}, load_template_file=Mock())
        method = ui_method("scan_template_presets", os=filesystem, glob=glob, config_store=config)
        method(owner)
        self.assertEqual(owner.preset_combo["values"], ["preset.rns"])
        filesystem.makedirs.assert_not_called()
        glob.glob.assert_called_once_with(os.path.join(template_dir, "*.rns"))
        owner.load_template_file.assert_not_called()

    def test_gather_geometry_never_walks_parent_or_configured_server(self):
        base = str(PROJECT_DIR)
        local = str(PROJECT_DIR.parent / "test")
        configured_server = str(PROJECT_DIR / "__server_mock_only__")
        allowed = {base, local}
        filesystem = fake_os()
        calls = []
        def walk(root):
            self.assertIn(root, allowed, "Local check broadened beyond explicit roots")
            calls.append(root)
            if root == base:
                return iter([(base, [], ["source.sym", "source.rns"])])
            return iter([(local, [], [])])
        logic = types.SimpleNamespace(safe_walk=Mock(side_effect=walk),
                                      geometry=Mock(return_value={"long": 200, "short": 30, "area": 6000}))
        source = "<Part><Symbol>%s</Symbol><Orient>5</Orient></Part>" % os.path.join(base, "source.sym")
        generator = types.SimpleNamespace(read_rns=Mock(return_value=(source, "utf-8")))
        owner = types.SimpleNamespace(base_copy_dir=types.SimpleNamespace(get=Mock(return_value=base)),
                                      local_sym_dir=types.SimpleNamespace(get=Mock(return_value=local)),
                                      search_drive=types.SimpleNamespace(get=Mock(return_value=configured_server)))
        method = ui_method("_gather_rns_geometry", os=filesystem, rns_generator=generator, rns_logic=logic)
        result = method(owner)
        self.assertEqual(result, [(200, 30, 6000, 5)])
        self.assertEqual(set(calls), allowed)
        self.assertNotIn(os.path.dirname(base), calls)
        self.assertNotIn(configured_server, calls)
        owner.search_drive.get.assert_not_called()
        filesystem.walk.assert_not_called()
        filesystem.scandir.assert_not_called()
        filesystem.listdir.assert_not_called()
        filesystem.path.exists.assert_not_called()  # fallback candidates deliberately not exercised
        logic.geometry.assert_called_once_with(os.path.join(base, "source.sym"))

    def test_gather_fallback_and_xml_symbol_remain_inside_current_rns_directory(self):
        base = str(PROJECT_DIR)
        name = "part & x.sym"
        current = os.path.join(base, name)
        auxiliary = os.path.join(base, "вспомогательные", name)
        filesystem = fake_os()
        attempted = []
        def exists(path):
            self.assertIn(path, {current, auxiliary}, "Fallback escaped the current RNS directory")
            attempted.append(path)
            return path == auxiliary
        filesystem.path.exists.side_effect = exists
        logic = types.SimpleNamespace(safe_walk=Mock(return_value=iter(())),
                                      geometry=Mock(return_value={"long": 200, "short": 30, "area": 6000}))
        logic.safe_walk.side_effect = lambda root: iter([(base, [], ["source.rns"])])
        source = "<Part><Symbol>part &amp; x.sym</Symbol><Orient>5</Orient></Part>"
        generator = types.SimpleNamespace(read_rns=Mock(return_value=(source, "utf-8")))
        owner = types.SimpleNamespace(base_copy_dir=types.SimpleNamespace(get=Mock(return_value=base)),
                                      local_sym_dir=types.SimpleNamespace(get=Mock(return_value="")),
                                      search_drive=types.SimpleNamespace(get=Mock(return_value="__unused_server__")))
        method = ui_method("_gather_rns_geometry", os=filesystem, rns_generator=generator, rns_logic=logic)
        self.assertEqual(method(owner), [(200, 30, 6000, 5)])
        self.assertEqual(attempted, [current, auxiliary])
        logic.geometry.assert_called_once_with(auxiliary)
        generator.read_rns.assert_called_once_with(os.path.join(base, "source.rns"))
        owner.search_drive.get.assert_not_called()
        filesystem.walk.assert_not_called()
        filesystem.scandir.assert_not_called()


if __name__ == "__main__":
    unittest.main()
