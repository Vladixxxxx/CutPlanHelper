"""File-safety regressions: only temporary paths and a mocked directory walk.

config_store is replaced before loading file_index. UI completion methods are
compiled from AST without importing ui or constructing any Tk widgets.
"""
import ast
import importlib.util
import json
import logging
import os
from pathlib import Path
import sys
import tempfile
import threading
import types
import unittest
from unittest import mock

APP_ROOT = Path(__file__).resolve().parents[1]
if str(APP_ROOT) not in sys.path:
    sys.path.insert(0, str(APP_ROOT))

import rns_generator


def load_index_module(index_path):
    cfg = types.ModuleType('config_store')
    cfg.INDEX_FILE = str(index_path)
    cfg.DATA_DIR = os.path.dirname(str(index_path))
    cfg.ensure_dirs = mock.Mock(side_effect=AssertionError('real config I/O forbidden'))
    names_spec = importlib.util.spec_from_file_location(
        '_test_file_safety_names', str(APP_ROOT / 'sym_names.py'))
    names = importlib.util.module_from_spec(names_spec)
    spec = importlib.util.spec_from_file_location(
        '_test_file_safety_index', str(APP_ROOT / 'file_index.py'))
    module = importlib.util.module_from_spec(spec)
    with mock.patch.dict(sys.modules, {'config_store': cfg}):
        names_spec.loader.exec_module(names)
        with mock.patch.dict(sys.modules, {'sym_names': names}):
            spec.loader.exec_module(module)
    cfg.ensure_dirs.assert_not_called()
    return module


def load_ui_method(name, index_module, messagebox, ui_call=None):
    source_path = APP_ROOT / 'ui.py'
    tree = ast.parse(source_path.read_text(encoding='utf-8'))
    app_class = next(n for n in tree.body
                     if isinstance(n, ast.ClassDef) and n.name == 'RadanApp')
    method = next(n for n in app_class.body
                  if isinstance(n, ast.FunctionDef) and n.name == name)
    namespace = {
        'file_index': index_module,
        'logging': logging,
        'messagebox': messagebox,
        'ui_style': types.SimpleNamespace(C_WARNING='warning'),
        'ui_call': ui_call,
    }
    code = compile(ast.Module(body=[method], type_ignores=[]),
                   str(source_path), 'exec')
    exec(code, namespace)
    return namespace[name]


class RnsWriteSafetyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='cph-rns-test-')
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / 'source.rns'
        self.original = b'<RadanSchedule>ORIGINAL</RadanSchedule>'
        self.path.write_bytes(self.original)

    def assert_source_untouched(self):
        self.assertEqual(self.path.read_bytes(), self.original)
        self.assertEqual(sorted(os.listdir(self.temp.name)), ['source.rns'])

    def test_encoding_error_keeps_source(self):
        with self.assertRaises(UnicodeEncodeError):
            rns_generator.write_rns(str(self.path), '\U0001f600', 'cp1251')
        self.assert_source_untouched()

    def test_replace_error_keeps_source_and_cleans_temp(self):
        with mock.patch.object(rns_generator.os, 'replace',
                               side_effect=PermissionError('locked')):
            with self.assertRaises(PermissionError):
                rns_generator.write_rns(str(self.path), 'NEW', 'utf-8')
        self.assert_source_untouched()

    def test_flush_error_keeps_source_and_cleans_temp(self):
        with mock.patch.object(rns_generator.os, 'fsync',
                               side_effect=OSError('disk failure')):
            with self.assertRaises(OSError):
                rns_generator.write_rns(str(self.path), 'NEW', 'utf-8')
        self.assert_source_untouched()

    def test_success_replaces_exact_bytes_without_temp(self):
        text = '<RadanSchedule>Новый</RadanSchedule>'
        rns_generator.write_rns(str(self.path), text, 'cp1251')
        self.assertEqual(self.path.read_bytes(), text.encode('cp1251'))
        self.assertEqual(sorted(os.listdir(self.temp.name)), ['source.rns'])

    def test_utf8_without_bom_roundtrip_does_not_add_bom(self):
        text = '<RadanSchedule>Тест</RadanSchedule>'
        raw = text.encode('utf-8')
        self.path.write_bytes(raw)
        decoded, encoding = rns_generator.read_rns(str(self.path))
        self.assertEqual(decoded, text)
        self.assertEqual(encoding, 'utf-8')
        rns_generator.write_rns(str(self.path), decoded, encoding)
        self.assertEqual(self.path.read_bytes(), raw)

    def test_utf8_with_bom_roundtrip_preserves_bom(self):
        text = '<RadanSchedule>Тест</RadanSchedule>'
        raw = text.encode('utf-8-sig')
        self.path.write_bytes(raw)
        decoded, encoding = rns_generator.read_rns(str(self.path))
        self.assertEqual(decoded, text)
        self.assertEqual(encoding, 'utf-8-sig')
        rns_generator.write_rns(str(self.path), decoded, encoding)
        self.assertEqual(self.path.read_bytes(), raw)

    def test_success_creates_new_file(self):
        path = Path(self.temp.name) / 'new.rns'
        rns_generator.write_rns(str(path), 'NEW', 'utf-8-sig')
        self.assertEqual(path.read_bytes(), 'NEW'.encode('utf-8-sig'))
        self.assertEqual(self.path.read_bytes(), self.original)


class IndexSafetyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='cph-index-test-')
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / 'index.json'
        self.old = {'old': ['old.sym']}
        self.path.write_text(json.dumps(self.old), encoding='utf-8')
        self.original = self.path.read_bytes()
        self.index = load_index_module(self.path)
        self.scan_root = os.path.join(self.temp.name, 'synthetic-root')

    def assert_old_index_untouched(self):
        self.assertEqual(self.path.read_bytes(), self.original)
        self.assertEqual(sorted(os.listdir(self.temp.name)), ['index.json'])

    def test_presignalled_cancel_never_walks(self):
        stop = threading.Event()
        stop.set()
        with mock.patch.object(self.index.os, 'walk') as walk:
            with self.assertRaises(self.index.ScanCancelled):
                self.index.scan_server(self.scan_root, stop_event=stop)
            walk.assert_not_called()
        self.assert_old_index_untouched()

    def test_cancel_after_partial_result_is_not_success(self):
        stop = threading.Event()

        def fake_walk(path, onerror):
            self.assertEqual(path, self.scan_root)
            yield path, [], ['LR 10.sym']
            stop.set()
            yield path, [], ['LR 20.sym']

        with mock.patch.object(self.index.os, 'walk', side_effect=fake_walk):
            with self.assertRaises(self.index.ScanCancelled):
                self.index.scan_server(self.scan_root, stop_event=stop)
        self.assert_old_index_untouched()

    def test_cancel_during_last_progress_is_not_success(self):
        stop = threading.Event()
        files = ['LR %d.sym' % n for n in range(200)]
        with mock.patch.object(self.index.os, 'walk',
                               return_value=[(self.scan_root, [], files)]):
            with self.assertRaises(self.index.ScanCancelled):
                self.index.scan_server(
                    self.scan_root, stop_event=stop,
                    progress=lambda seen, names: stop.set())
        self.assert_old_index_untouched()

    def test_unreadable_subtree_does_not_return_partial_result(self):
        def fake_walk(path, onerror):
            yield path, [], ['LR 10.sym']
            onerror(PermissionError('unreadable synthetic subtree'))

        with mock.patch.object(self.index.os, 'walk', side_effect=fake_walk):
            with self.assertLogs(level='WARNING'):
                with self.assertRaises(PermissionError):
                    self.index.scan_server(self.scan_root)
        self.assert_old_index_untouched()

    def test_success_returns_complete_synthetic_index(self):
        child = os.path.join(self.scan_root, 'child')
        synthetic = [(self.scan_root, ['child'], ['LR 10.sym', 'ignore.txt']),
                     (child, [], ['LR 20.SYM'])]
        with mock.patch.object(self.index.os, 'walk', return_value=synthetic):
            result = self.index.scan_server(self.scan_root)
        self.assertEqual(result, {
            '10': [os.path.join(self.scan_root, 'LR 10.sym')],
            '20': [os.path.join(child, 'LR 20.SYM')],
        })
        self.assert_old_index_untouched()

    def test_serialization_error_keeps_old_index(self):
        with self.assertLogs(level='ERROR'):
            self.assertFalse(self.index.save_index({'bad': [object()]}))
        self.assert_old_index_untouched()

    def test_replace_error_keeps_old_index(self):
        with mock.patch.object(self.index.os, 'replace',
                               side_effect=PermissionError('locked')):
            with self.assertLogs(level='ERROR'):
                self.assertFalse(self.index.save_index({'new': ['new.sym']}))
        self.assert_old_index_untouched()

    def test_success_saves_complete_json_atomically(self):
        new = {'new': ['new.sym'], 'кириллица': ['деталь.sym']}
        self.assertTrue(self.index.save_index(new))
        self.assertEqual(json.loads(self.path.read_text(encoding='utf-8')), new)
        self.assertEqual(sorted(os.listdir(self.temp.name)), ['index.json'])


class IndexCanonicalKeyTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='cph-canonical-index-test-')
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / 'index.json'
        self.index = load_index_module(self.path)

    def test_nine_name_variants_use_one_canonical_key(self):
        variants = [
            'LR 10 suffix 1', 'LR 10 suffix1',
            'LS 10 suffix 1 (note)', 'LR_10suffix1',
            'LR-10suffix1.sym', '10 SUFFIX 1',
            '10suffix1.sym', '10\tsuffix\t1',
            'LR 10 suffix 1; extra',
        ]
        for name in variants:
            with self.subTest(name=name):
                self.assertEqual(self.index.index_key(name), '10suffix1')

    def test_load_migrates_legacy_spaced_key_without_writing_source(self):
        raw = {'10 suffix 1': 'synthetic-path.sym'}
        self.path.write_text(json.dumps(raw), encoding='utf-8')
        original = self.path.read_bytes()
        loaded = self.index.load_index()
        self.assertEqual(loaded, {'10suffix1': ['synthetic-path.sym']})
        self.assertEqual(self.path.read_bytes(), original)
        self.assertEqual(self.index.find_best(loaded, 'LR 10suffix1', ''),
                         'synthetic-path.sym')

    def test_load_merges_collisions_and_deduplicates_without_losing_paths(self):
        raw = {'LR 10 suffix 1': ['one.sym', 'shared.sym', 'one.sym'],
               '10suffix1': ['shared.sym', 'three.sym']}
        self.path.write_text(json.dumps(raw), encoding='utf-8')
        loaded = self.index.load_index()
        self.assertEqual(loaded, {
            '10suffix1': ['one.sym', 'shared.sym', 'three.sym'],
        })
        self.assertIsInstance(loaded, dict)

    def test_find_best_accepts_legacy_key_and_prefers_material_folder(self):
        other = os.path.join(self.temp.name, 'other', 'part.sym')
        preferred = os.path.join(self.temp.name, '1.8', 'part.sym')
        raw = {'10 suffix 1': [other, preferred]}
        self.assertEqual(self.index.find_best(raw, 'LR 10suffix1', '1.8'),
                         preferred)

    def test_raw_canonical_and_legacy_collisions_merge_in_candidates(self):
        raw = {'10suffix1': ['new.sym', 'shared.sym'],
               '10 suffix 1': ['legacy.sym', 'shared.sym']}
        self.assertEqual(self.index.find_candidates(raw, 'LR 10 suffix1'),
                         ['new.sym', 'shared.sym', 'legacy.sym'])

    def test_mocked_scan_merges_spaced_suffix_names(self):
        root = os.path.join(self.temp.name, 'synthetic-root')
        files = ['LR 10 suffix 1.sym', 'LR 10 suffix1.SYM']
        with mock.patch.object(self.index.os, 'walk', return_value=[(root, [], files)]):
            loaded = self.index.scan_server(root)
        self.assertEqual(loaded, {
            '10suffix1': [os.path.join(root, f) for f in files],
        })

    def test_normalized_missing_lookup_does_not_scan_all_keys(self):
        self.path.write_text(json.dumps({'10 suffix 1': ['one.sym']}),
                             encoding='utf-8')
        loaded = self.index.load_index()
        with mock.patch.object(self.index, 'index_key',
                               wraps=self.index.index_key) as key:
            self.assertEqual(self.index.find_candidates(loaded, 'missing'), [])
            self.assertEqual(key.call_count, 1)


class IndexCompletionTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='cph-ui-method-test-')
        self.addCleanup(self.temp.cleanup)
        self.index = load_index_module(Path(self.temp.name) / 'index.json')
        self.messagebox = mock.Mock()
        self.old = {'old': ['old.sym']}
        self.new = {'new': ['new.sym']}
        self.app = types.SimpleNamespace(
            global_file_index=self.old,
            index_scanning=True,
            index_stop=threading.Event(),
            btn_update_index=mock.Mock(),
            index_status_var=mock.Mock(),
        )
        self.done = load_ui_method('_update_index_done', self.index,
                                   self.messagebox)
        self.app._update_index_done = types.MethodType(self.done, self.app)
        self.app._index_progress = mock.Mock()

    def assert_old_in_memory(self):
        self.assertIs(self.app.global_file_index, self.old)
        self.assertFalse(self.app.index_scanning)

    def test_explicit_cancel_keeps_old_index(self):
        with mock.patch.object(self.index, 'save_index') as save:
            self.done(self.app, None, None, cancelled=True)
            save.assert_not_called()
        self.assert_old_in_memory()
        self.messagebox.showinfo.assert_not_called()

    def test_late_stop_keeps_old_index(self):
        self.app.index_stop.set()
        with mock.patch.object(self.index, 'save_index') as save:
            self.done(self.app, self.new, None)
            save.assert_not_called()
        self.assert_old_in_memory()

    def test_walk_error_keeps_old_index(self):
        with mock.patch.object(self.index, 'save_index') as save:
            self.done(self.app, None, 'unreadable subtree')
            save.assert_not_called()
        self.assert_old_in_memory()
        self.messagebox.showerror.assert_called_once()

    def test_save_error_keeps_old_index(self):
        with mock.patch.object(self.index, 'save_index', return_value=False):
            self.done(self.app, self.new, None)
        self.assert_old_in_memory()
        self.messagebox.showerror.assert_called_once()

    def test_commit_memory_only_after_successful_save(self):
        expected = {'old': ['old.sym'], 'new': ['new.sym']}

        def save(new):
            self.assertIs(self.app.global_file_index, self.old)
            self.assertEqual(new, expected)
            self.assertIsNot(new, self.old)
            self.assertIsNot(new, self.new)
            return True

        with mock.patch.object(self.index, 'save_index', side_effect=save):
            self.done(self.app, self.new, None)
        self.assertEqual(self.app.global_file_index, expected)
        self.assertEqual(self.old, {'old': ['old.sym']})
        self.messagebox.showinfo.assert_called_once()

    def test_worker_cancel_reaches_noncommitting_completion(self):
        def immediate_ui_call(widget, callback, *args):
            callback(*args)
            return True

        worker = load_ui_method('_update_index_thread', self.index,
                                self.messagebox, immediate_ui_call)
        with mock.patch.object(self.index, 'scan_server',
                               side_effect=self.index.ScanCancelled('cancel')):
            with mock.patch.object(self.index, 'save_index') as save:
                worker(self.app, 'synthetic-root')
                save.assert_not_called()
        self.assert_old_in_memory()


if __name__ == '__main__':
    unittest.main()
