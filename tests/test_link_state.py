"""Isolated link/index and atomic-save regressions; no real LR/config reads."""
import ast
import builtins
from contextlib import contextmanager, ExitStack
import copy
import importlib.util
import json
import os
from pathlib import Path
import shutil
import sys
import tempfile
import types
import unittest
from unittest.mock import Mock, patch

PROJECT_DIR = Path(__file__).absolute().parent.parent
TESTS_DIR = PROJECT_DIR / "tests"
FIXTURE_DIR = PROJECT_DIR.parent / "test"
sys.path.insert(0, str(PROJECT_DIR))
PATHS = tuple(str(FIXTURE_DIR / ("LR 190.120.00.02512 %d.sym" % n)) for n in range(1, 10))


@contextmanager
def checked_data():
    parent = TESTS_DIR.resolve()
    target = Path(tempfile.mkdtemp(prefix="_link_safety_", dir=str(parent))).resolve()
    if target.parent != parent or not target.name.startswith("_link_safety_"):
        raise AssertionError("Unexpected data directory")
    try:
        yield target
    finally:
        resolved = target.resolve()
        if resolved != target or resolved.parent != parent or not resolved.name.startswith("_link_safety_"):
            raise AssertionError("Refusing unexpected cleanup target")
        shutil.rmtree(str(resolved))


@contextmanager
def isolated_modules(data):
    config = types.ModuleType("config_store")
    config.DATA_DIR = str(data)
    config.INDEX_FILE = str(data / "files_index.json")
    config.ensure_dirs = Mock()
    config._atomic_write = Mock(return_value=None)
    modules = types.SimpleNamespace(config=config)
    # Replace configuration before any production import; restore all modules after.
    with patch.dict(sys.modules, {"config_store": config}):
        for name in ("sym_names", "file_index", "sym_links"):
            spec = importlib.util.spec_from_file_location(name, str(PROJECT_DIR / (name + ".py")))
            module = importlib.util.module_from_spec(spec)
            sys.modules[name] = module
            spec.loader.exec_module(module)
            setattr(modules, name, module)
        yield modules


def extracted_atomic(namespace):
    path = PROJECT_DIR / "config_store.py"
    tree = ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))
    node = copy.deepcopy(next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "_atomic_write"))
    scope = dict(namespace)
    exec(compile(ast.Module(body=[node], type_ignores=[]), str(path), "exec"), scope)
    return scope["_atomic_write"]


class IsolatedTest(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        self.data = self.stack.enter_context(checked_data())
        self.modules = self.stack.enter_context(isolated_modules(self.data))
        self.names = self.modules.sym_names
        self.links = self.modules.sym_links
        self.index = self.modules.file_index
        self.stack.enter_context(patch.object(self.names.logging, "error"))
        self.stack.enter_context(patch.object(self.names.logging, "warning"))

    def memory(self, initial=None, save_result=True):
        self.persisted = copy.deepcopy(initial or {})
        def save(links):
            if save_result:
                self.persisted.clear()
                self.persisted.update(copy.deepcopy(links))
            return save_result
        self.stack.enter_context(patch.object(self.links, "load_links", side_effect=lambda: copy.deepcopy(self.persisted)))
        self.stack.enter_context(patch.object(self.links, "_save", side_effect=save))


class AtomicSaveTests(IsolatedTest):
    def atomic(self, failure=None):
        target = Path(self.names.NAMES_FILE).absolute()
        created = []
        def temporary(**kwargs):
            self.assertEqual(Path(kwargs["dir"]).resolve(), self.data)
            handle = tempfile.NamedTemporaryFile(**kwargs)
            path = Path(handle.name).resolve()
            self.assertEqual(path.parent, self.data)
            self.assertTrue(path.name.startswith(".cutplan-json-"))
            created.append(path)
            return handle
        def remove(path):
            path = Path(path).resolve()
            self.assertEqual(path.parent, self.data)
            self.assertTrue(path.name.startswith(".cutplan-json-"))
            os.remove(str(path))
        def replace(source, destination):
            source, destination = Path(source).resolve(), Path(destination).absolute()
            self.assertEqual(source.parent, self.data)
            self.assertTrue(source.name.startswith(".cutplan-json-"))
            self.assertEqual(destination, target)
            if failure == "replace":
                raise OSError("injected replace failure")
            os.replace(str(source), str(destination))
        def fsync(fd):
            if failure == "fsync":
                raise OSError("injected fsync failure")
            os.fsync(fd)
        def backup(source, destination):
            self.assertEqual(Path(source).absolute(), target)
            self.assertEqual(Path(destination).absolute(), Path(str(target) + ".bak"))
            shutil.copy2(source, destination)
        filesystem = types.SimpleNamespace(path=os.path, fsync=fsync, replace=replace, remove=remove)
        namespace = {"os": filesystem, "json": json, "logging": types.SimpleNamespace(warning=Mock()),
                     "shutil": types.SimpleNamespace(copy2=backup),
                     "tempfile": types.SimpleNamespace(NamedTemporaryFile=temporary),
                     "ensure_dirs": self.modules.config.ensure_dirs}
        return extracted_atomic(namespace), created

    def test_old_json_bytes_survive_serialize_fsync_and_replace_failures(self):
        path = Path(self.names.NAMES_FILE)
        before = b'{"version": 2, "links": {"KEEP|": {"server_name": "old"}}}\n'
        for failure in ("serialize", "fsync", "replace"):
            with self.subTest(failure=failure):
                path.write_bytes(before)
                atomic, created = self.atomic(failure)
                self.modules.config._atomic_write = atomic
                data = self.names.empty_store()
                data["links"] = {"NEW|": {"server_name": "new"}}
                if failure == "serialize":
                    data["bad"] = object()
                self.assertFalse(self.names._save_raw(data))
                self.assertEqual(path.read_bytes(), before)
                self.assertTrue(created)
                self.assertTrue(all(not temporary.exists() for temporary in created))

    def test_successful_atomic_save_reports_true_and_replaces_json(self):
        path = Path(self.names.NAMES_FILE)
        before = b'{"links": {"OLD|": {"server_name": "old"}}}\n'
        path.write_bytes(before)
        atomic, created = self.atomic()
        self.modules.config._atomic_write = atomic
        data = self.names.empty_store()
        data["links"] = {"NEW|": {"server_name": "new"}}
        self.assertTrue(self.names._save_raw(data))
        self.assertEqual(json.loads(path.read_text(encoding="utf-8")), data)
        self.assertEqual(Path(str(path) + ".bak").read_bytes(), before)
        self.assertTrue(all(not temporary.exists() for temporary in created))

    def test_save_links_and_wrapper_propagate_save_boolean(self):
        for success in (False, True):
            with self.subTest(success=success), \
                 patch.object(self.names, "_load_raw", return_value=self.names.empty_store()), \
                 patch.object(self.names, "_save_raw", return_value=success) as save:
                self.assertIs(self.names.save_links({"CODE|": {"server_name": "name"}}), success)
                self.assertIn("CODE|", save.call_args.args[0]["links"])
            with patch.object(self.names, "save_links", return_value=success):
                self.assertIs(self.links._save({}), success)


class MigrationTests(IsolatedTest):
    def test_failed_or_unknown_save_does_not_delete_legacy_json(self):
        path = Path(self.links.LEGACY_FILE)
        raw = json.dumps({"links": {"OLD|": {"server_name": "old"}}}).encode("utf-8")
        for outcome in (False, None, OSError("save failed")):
            with self.subTest(outcome=outcome):
                path.write_bytes(raw)
                kwargs = {"side_effect": outcome} if isinstance(outcome, Exception) else {"return_value": outcome}
                with patch.object(self.names, "load_links", return_value={"KEEP|": {"server_name": "keep"}}), \
                     patch.object(self.names, "save_links", **kwargs) as save:
                    self.links._migrate()
                self.assertEqual(path.read_bytes(), raw)
                self.assertIn("KEEP|", save.call_args.args[0])
                self.assertIn("OLD|", save.call_args.args[0])

    def test_unknown_or_corrupt_legacy_format_is_retained_without_save(self):
        path = Path(self.links.LEGACY_FILE)
        for raw in (b'[]', b'{"other": {}}', b'{"links": []}', b'{invalid'):
            with self.subTest(raw=raw):
                path.write_bytes(raw)
                with patch.object(self.names, "save_links") as save:
                    self.links._migrate()
                self.assertEqual(path.read_bytes(), raw)
                save.assert_not_called()

    def test_successful_migration_deletes_only_verified_legacy_file(self):
        path = Path(self.links.LEGACY_FILE).resolve()
        path.write_text(json.dumps({"links": {"OLD|": {"server_name": "old"}}}), encoding="utf-8")
        actual_remove = os.remove
        def remove(target):
            self.assertEqual(Path(target).resolve(), path)
            actual_remove(target)
        with patch.object(self.names, "load_links", return_value={}), \
             patch.object(self.names, "save_links", return_value=True), \
             patch.object(self.links.os, "remove", side_effect=remove) as removed:
            self.links._migrate()
        removed.assert_called_once_with(str(path))
        self.assertFalse(path.exists())


class LinkMemoryTests(IsolatedTest):
    def test_changed_name_requires_exact_new_confirmation_never_guesses_path(self):
        self.memory()
        first = self.links.remember("order", "first", PATHS[0])
        self.assertEqual(first["server_path"], PATHS[0])
        # A name-only repeat cannot overwrite a confirmed variant with a guessed path.
        changed = self.links.remember("order", "second", "")
        self.assertIsNone(changed)
        self.assertEqual(self.links.lookup("order")["server_path"], PATHS[0])
        self.links.remember("order", "second", PATHS[1])
        same = self.links.remember("order", "SECOND", PATHS[1])
        self.assertEqual(same["server_path"], PATHS[1])
        variants = {self.links._path_key(v["server_path"]) for v in self.links.lookup_variants("order")}
        self.assertEqual(variants, {self.links._path_key(PATHS[0]), self.links._path_key(PATHS[1])})

    def test_automatic_source_never_writes_manual_path(self):
        self.memory()
        self.assertIsNone(self.links.remember("order", "other", PATHS[1], source=self.links.SOURCE_AUTO))
        self.assertEqual(self.persisted, {})
        self.assertIsNone(self.links.lookup("order"))

    def test_failed_remember_preserves_persisted_mapping(self):
        key = self.links.make_key("order")
        original = {key: {"server_name": "manual", "server_path": PATHS[0], "source": "manual", "hits": 1}}
        self.memory(original, save_result=False)
        self.assertIsNone(self.links.remember("order", "new", PATHS[1]))
        self.assertEqual(self.persisted, original)

    def test_failed_forget_preserves_mapping_and_reports_failure(self):
        key = self.links.make_key("order")
        original = {key: {"server_name": "manual", "server_path": PATHS[0], "source": "manual"}}
        self.memory(original, save_result=False)
        self.assertFalse(self.links.forget("order"))
        self.assertEqual(self.persisted, original)

    def test_unresolved_items_clear_all_caches_and_restore_excel_name(self):
        self.memory()
        item = {"excel_name": "order", "part_name": "old", "server_name": "old",
                "server_path": PATHS[0], "found_path": PATHS[1], "link_source": "manual"}
        self.assertEqual(self.links.apply_to_items([item]), 1)
        self.assertEqual(item["part_name"], "order")
        self.assertIsNone(item["server_name"])
        for key in ("server_path", "found_path", "link_source"):
            self.assertNotIn(key, item)

    def test_resolve_respects_current_cache_and_retains_conflicting_variants(self):
        self.memory()
        index = {"first": [PATHS[0]], "second": [PATHS[1]]}
        available = lambda path: True
        self.links.remember("order", "first", PATHS[0])
        self.assertEqual(self.links.resolve("order", index, probe=available)["server_path"], PATHS[0])
        self.links.remember("order", "second", PATHS[1])
        # Two exact confirmations are a conflict. resolve() reports no single
        # choice (None), while the confirmed variants are both retained.
        self.assertIsNone(self.links.resolve("order", index, probe=available))
        self.assertTrue(self.links.lookup("order")["ambiguous"])
        self.assertIsNone(self.links.remember("order", "third", ""))
        self.assertEqual(len(self.links.lookup_variants("order")), 2)


class IndexAndLocalTests(IsolatedTest):
    def test_nine_variants_resolve_in_legacy_and_canonical_indexes_without_io(self):
        self.memory()
        legacy, canonical = {}, self.index._CanonicalIndex()
        for path in PATHS:
            name = os.path.splitext(os.path.basename(path))[0]
            legacy[self.links.naming.clean_part_name(name).lower()] = [path]
            canonical[self.index.index_key(name)] = [path]
        with patch.object(builtins, "open", side_effect=AssertionError("Unexpected file read")), \
             patch.object(os, "walk", side_effect=AssertionError("Unexpected walk")), \
             patch.object(os, "scandir", side_effect=AssertionError("Unexpected scan")):
            for supplied in (legacy, canonical):
                for path in PATHS:
                    name = os.path.splitext(os.path.basename(path))[0]
                    with self.subTest(name=name, canonical=supplied is canonical):
                        self.assertEqual(self.index.find_candidates(supplied, name), [path])
                        self.assertEqual(self.links.resolve(name, supplied)["server_path"], path)

    def test_local_lookup_nine_exact_variants_and_ambiguous_base(self):
        code = "190.120.00.02512"
        local = {self.names.canon_code(code).lower(): list(PATHS)}
        with patch.object(builtins, "open", side_effect=AssertionError("Unexpected file read")), \
             patch.object(os, "scandir", side_effect=AssertionError("Unexpected scan")):
            for path in PATHS:
                name = os.path.splitext(os.path.basename(path))[0]
                for query in (name, name + ".sym", self.links.naming.clean_part_name(name)):
                    self.assertEqual(self.links.local_lookup(query, local)["server_path"], path)
            self.assertIsNone(self.links.local_lookup(code, local))
            self.assertEqual(self.links.local_lookup(code, {code: [PATHS[0]]})["server_path"], PATHS[0])

    def test_canonical_collision_prefers_exact_separate_stems(self):
        spaced = PATHS[0]
        joined = str(FIXTURE_DIR / "LR 190.120.00.025121.sym")
        index = self.index._CanonicalIndex({self.index.index_key("190.120.00.02512 1"): [joined, spaced]})
        self.memory()
        available = lambda path: True
        for query, expected in (("190.120.00.02512 1", spaced), ("190.120.00.025121", joined)):
            self.assertEqual(self.index.find_best(index, query, ""), expected)
            self.assertEqual(self.links.resolve(query, index, probe=available)["server_path"], expected)


def generation_prefix(globals_):
    path = PROJECT_DIR / "ui.py"
    tree = ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))
    owner = next(n for n in tree.body if isinstance(n, ast.ClassDef) and n.name == "RadanApp")
    node = copy.deepcopy(next(n for n in owner.body if isinstance(n, ast.FunctionDef) and n.name == "generate_rns"))
    stop = next(i for i, n in enumerate(node.body) if isinstance(n, ast.Assign)
                and any(isinstance(t, ast.Name) and t.id == "parts_xml" for t in n.targets))
    node.body = node.body[:stop] + [ast.Return(value=ast.Tuple(elts=[ast.Name(id="parts", ctx=ast.Load()),
                                                                  ast.Name(id="missing", ctx=ast.Load())], ctx=ast.Load()))]
    module = ast.fix_missing_locations(ast.Module(body=[node], type_ignores=[]))
    namespace = dict(globals_)
    exec(compile(module, str(path), "exec"), namespace)
    return namespace["generate_rns"]


class LocalGenerationTests(unittest.TestCase):
    def scenario(self, copied=True, stale=False, source_available=True):
        import rns_release
        server = PATHS[0]
        dest = str(PROJECT_DIR / '__local_generation_mock__')
        local = os.path.join(dest, os.path.basename(server))
        existing = {local} if copied else set()
        if source_available:
            existing.add(server)
        item = {'excel_name': 'order', 'part_name': 'part', 'qty': '1', 'qty_valid': True,
                'server_path': server, 'found_path': server,
                'resolution_state': 'unavailable' if stale else 'available',
                'resolution_result': {'status': 'unavailable' if stale else 'available',
                                      'path': '' if stale else server, 'message': 'unavailable'}}
        attrs = {'material': 'SOURCE-TEST', 'thickness': '99', 'thickness_units': 'unknown',
                 'orient': '6', 'priority': '2', 'strategy': '', 'long_side': 200, 'short_side': 30}
        parser = Mock(return_value=attrs)
        logic = Mock(side_effect=lambda path, cfg, data: data)
        sheet = {'family': 'fe37', 'thick': '1', 'sheet_x': 2500, 'sheet_y': 1250,
                 'sheet_size_found': True, 'sheet_size_text': '2500x1250'}
        plan = rns_release.prepare_release([item], 'production', sheet,
                                          'server' if stale else 'local', dest, {},
                                          parser, logic, probe=lambda path: path in existing)
        return plan, parser, logic, local

    def test_local_mode_uses_original_even_when_copy_exists(self):
        plan, parser, logic, local = self.scenario()
        self.assertEqual(plan['blocked'], [])
        self.assertEqual(plan['parts'][0]['sym_path'], PATHS[0])
        self.assertNotEqual(plan['parts'][0]['sym_path'], local)
        self.assertEqual(parser.call_args[0][0], PATHS[0])
        self.assertEqual(logic.call_args[0][0], PATHS[0])
        self.assertEqual(plan['parts'][0]['thickness'], '1')

    def test_local_mode_does_not_require_output_copy(self):
        plan, parser, logic, local = self.scenario(copied=False)
        self.assertEqual(plan['blocked'], [])
        self.assertEqual(plan['parts'][0]['sym_path'], PATHS[0])
        parser.assert_called_once()
        logic.assert_called_once()

    def test_copy_cannot_rescue_unavailable_original(self):
        plan, parser, logic, local = self.scenario(copied=True, source_available=False)
        self.assertTrue(plan['blocked'])
        self.assertEqual(plan['parts'], [])
        parser.assert_not_called()
        logic.assert_not_called()

    def test_unavailable_resolution_never_reuses_stale_server_path(self):
        plan, parser, logic, local = self.scenario(stale=True)
        self.assertTrue(plan['blocked'])
        self.assertEqual(plan['parts'], [])
        parser.assert_not_called()
        logic.assert_not_called()



if __name__ == "__main__":
    unittest.main()
