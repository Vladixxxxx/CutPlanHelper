"""Cumulative SYM catalog tests: fake paths/mocked walks, never source SYM reads.

The config dependency is stubbed before importing the index and name modules.
Even a direct test run cannot load or change the user's JSON data or templates.
"""
import copy
import importlib.util
import json
import os
from pathlib import Path
import sys
import threading
import types
import unittest
from unittest import mock


ROOT = Path(__file__).absolute().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


def load_catalog_modules():
    config = types.ModuleType('config_store')
    config.DATA_DIR = os.environ.get(
        'CUTPLAN_DATA_DIR', str(ROOT / 'qa' / 'temp' / 'test_sym_catalog' / 'data'))
    config.INDEX_FILE = os.path.join(config.DATA_DIR, 'files_index.json')
    names_spec = importlib.util.spec_from_file_location(
        '_sym_catalog_test_names', str(ROOT / 'sym_names.py'))
    names = importlib.util.module_from_spec(names_spec)
    index_spec = importlib.util.spec_from_file_location(
        '_sym_catalog_test_index', str(ROOT / 'file_index.py'))
    index = importlib.util.module_from_spec(index_spec)
    with mock.patch.dict(sys.modules, {'config_store': config}):
        names_spec.loader.exec_module(names)
        with mock.patch.dict(sys.modules, {'sym_names': names}):
            index_spec.loader.exec_module(index)
    return index, names


index, names = load_catalog_modules()


class SymCatalogTests(unittest.TestCase):
    OLD = r'C:\__synthetic_catalog__\old\LR 10.sym'
    NEW = r'C:\__synthetic_catalog__\new\LR 20.sym'

    def test_merge_accumulates_new_keys_and_returns_canonical_index(self):
        result = index.merge_index({'LR 10': [self.OLD]}, {'LR 20': [self.NEW]})
        self.assertIsInstance(result, index._CanonicalIndex)
        self.assertEqual(result, {'10': [self.OLD], '20': [self.NEW]})
        self.assertEqual(index.count_files(result), 2)

    def test_later_snapshot_does_not_remove_previously_seen_paths(self):
        first = index.merge_index({}, {'10': [self.OLD], '20': [self.NEW]})
        smaller_snapshot = {'20': [self.NEW]}
        second = index.merge_index(first, smaller_snapshot)
        third = index.merge_index(second, smaller_snapshot)
        self.assertEqual(second, first)
        self.assertEqual(third, first)
        self.assertIsNot(second, first)
        self.assertIsNot(third['10'], first['10'])

    def test_empty_snapshot_preserves_existing_catalog(self):
        old = {'LR 10': self.OLD}
        self.assertEqual(index.merge_index(old, {}), {'10': [self.OLD]})
        self.assertEqual(index.merge_index(old, None), {'10': [self.OLD]})
        self.assertEqual(index.merge_index(None, None), {})

    def test_legacy_keys_and_string_list_values_are_canonicalized(self):
        extra = r'C:\__synthetic_catalog__\other\LR 10 suffix1.SYM'
        existing = {'LR 10 suffix 1 (note)': self.OLD}
        incoming = {'LS 10suffix1': [self.OLD, extra, None, 42],
                    'lr_10suffix1.sym': [extra]}
        self.assertEqual(index.merge_index(existing, incoming),
                         {'10suffix1': [self.OLD, extra]})

    def test_same_code_and_filename_in_different_paths_remain_separate(self):
        first = r'C:\__synthetic_catalog__\first\LR 10.sym'
        second = r'C:\__synthetic_catalog__\second\LR 10.sym'
        result = index.merge_index({'10': [first]}, {'LR 10': [second]})
        self.assertEqual(result, {'10': [first, second]})
        self.assertEqual(index.count_files(result), 2)
        rows = index.catalog_rows(result)
        self.assertEqual([row['file_name'] for row in rows], ['LR 10.sym'] * 2)
        self.assertEqual({row['path'] for row in rows}, {first, second})

    def test_windows_case_and_slashes_deduplicate_keep_first_spelling(self):
        variant = 'c:/__SYNTHETIC_CATALOG__/OLD/lr 10.SYM'
        result = index.merge_index({'10': [self.OLD, variant]},
                                   {'LR 10': [variant, self.OLD]})
        self.assertEqual(result, {'10': [self.OLD]})
        self.assertEqual(index.catalog_rows(result)[0]['path'], self.OLD)

    def test_windows_dot_segments_deduplicate_without_realpath(self):
        variant = r'C:\__synthetic_catalog__\old\unused\..\LR 10.sym'
        result = index.merge_index({'10': [self.OLD]}, {'10': [variant]})
        self.assertEqual(result['10'], [self.OLD])

    def test_alias_associations_are_kept_but_flat_view_counts_path_once(self):
        variant = 'c:/__synthetic_catalog__/OLD/lr 10.SYM'
        result = index.merge_index({'10': [self.OLD]}, {'alias': [variant]})
        self.assertEqual(result, {'10': [self.OLD], 'alias': [variant]})
        self.assertEqual(index.count_files(result), 1)
        self.assertEqual([row['path'] for row in index.catalog_rows(result)], [self.OLD])

    def test_merge_never_mutates_inputs_or_shares_their_lists(self):
        existing = {'LR 10': [self.OLD]}
        incoming = {'10': [self.NEW], 'LR 20': self.NEW}
        old_copy = copy.deepcopy(existing)
        new_copy = copy.deepcopy(incoming)
        result = index.merge_index(existing, incoming)
        result['10'].append('result-only.sym')
        result['20'].clear()
        self.assertEqual(existing, old_copy)
        self.assertEqual(incoming, new_copy)
        self.assertIsNot(result['10'], existing['LR 10'])
        self.assertIsNot(result['10'], incoming['10'])

    def test_empty_and_non_string_paths_are_not_catalog_files(self):
        raw = {'empty': [], 'bad': [None, False, 42, ''], 'unsupported': 7}
        self.assertEqual(index.count_files(raw), 0)
        self.assertEqual(index.catalog_rows(raw), [])
        self.assertEqual(index.count_files(None), 0)
        self.assertEqual(index.catalog_rows(None), [])
        self.assertEqual(index.merge_index({}, raw),
                         {'empty': [], 'bad': [], 'unsupported': []})

    def test_count_accepts_raw_legacy_keys_and_deduplicates_globally(self):
        variant = 'c:/__synthetic_catalog__/old/LR 10.SYM'
        raw = {'LR 10': self.OLD, '10': [variant, self.OLD],
               'other': [self.NEW], 'invalid': None}
        self.assertEqual(index.count_files(raw), 2)

    def test_catalog_rows_use_filename_metadata_only(self):
        path = 'C:/__synthetic_catalog__/nested/LR 10 suffix 1.SYM'
        self.assertEqual(index.catalog_rows({'10suffix1': path}), [{
            'path': path,
            'file_name': 'LR 10 suffix 1.SYM',
            'stem': 'LR 10 suffix 1',
            'inner_name': '',
        }])
        row = index.catalog_rows({'10suffix1': path})[0]
        self.assertNotIn('material', row)
        self.assertNotIn('thickness', row)

    def test_catalog_sort_order_is_stable_across_key_insertion_orders(self):
        first = {'20': [self.NEW], '10': [self.OLD]}
        reversed_keys = {'10': [self.OLD], '20': [self.NEW]}
        expected_paths = sorted([self.NEW, self.OLD], key=index._windows_path_key)
        self.assertEqual(index.catalog_rows(first), index.catalog_rows(reversed_keys))
        self.assertEqual([row['path'] for row in index.catalog_rows(first)], expected_paths)
        self.assertEqual(first, {'20': [self.NEW], '10': [self.OLD]})

    def test_catalog_rows_are_compatible_with_name_table(self):
        rows = index.catalog_rows({'10': [self.OLD], '20': [self.NEW]})
        with mock.patch.object(names, 'load_entries', return_value={}):
            table = names.build_table(rows)
        self.assertEqual([row['code'] for row in table], ['10', '20'])
        self.assertEqual({row['path'] for row in table}, {self.OLD, self.NEW})
        self.assertTrue(all(row['inner_name'] == '' for row in table))
        self.assertTrue(all(row['correct_name'] == '' for row in table))

    def test_pure_apis_do_not_open_or_probe_any_sym_path(self):
        forbidden = AssertionError('SYM reads and filesystem probes are forbidden')
        with mock.patch('builtins.open', side_effect=forbidden), \
             mock.patch.object(index.os, 'walk', side_effect=forbidden), \
             mock.patch.object(index.os, 'listdir', side_effect=forbidden), \
             mock.patch.object(index.os, 'scandir', side_effect=forbidden), \
             mock.patch.object(index.os, 'stat', side_effect=forbidden), \
             mock.patch.object(index.os, 'lstat', side_effect=forbidden), \
             mock.patch.object(index.os.path, 'exists', side_effect=forbidden), \
             mock.patch.object(index.os.path, 'isfile', side_effect=forbidden), \
             mock.patch.object(index.os.path, 'isdir', side_effect=forbidden), \
             mock.patch.object(index.os.path, 'realpath', side_effect=forbidden):
            result = index.merge_index({'10': self.OLD}, {'20': [self.NEW]})
            self.assertEqual(index.count_files(result), 2)
            self.assertEqual(len(index.catalog_rows(result)), 2)

    def test_mocked_repeated_scans_return_snapshots_and_merge_accumulates(self):
        root = os.path.join(os.path.dirname(index.INDEX_FILE), 'synthetic-scan')
        first_walk = [(root, [], ['LR 10.sym', 'ignore.txt'])]
        second_walk = [(root, [], ['LR 20.SYM'])]
        with mock.patch('builtins.open', side_effect=AssertionError('No source reads')), \
             mock.patch.object(index.os, 'walk', return_value=first_walk) as walk:
            first = index.scan_server(root)
            walk.assert_called_once()
            self.assertEqual(walk.call_args[0][0], root)
        with mock.patch('builtins.open', side_effect=AssertionError('No source reads')), \
             mock.patch.object(index.os, 'walk', return_value=second_walk):
            second = index.scan_server(root)
            repeated = index.scan_server(root)
        self.assertEqual(set(first), {'10'})
        self.assertEqual(set(second), {'20'})
        catalog = index.merge_index(first, second)
        self.assertEqual(index.count_files(catalog), 2)
        self.assertEqual(index.merge_index(catalog, repeated), catalog)

    def test_presignalled_cancellation_never_walks_or_saves(self):
        stop = threading.Event()
        stop.set()
        with mock.patch.object(index.os, 'walk') as walk, \
             mock.patch.object(index, 'save_index') as save:
            with self.assertRaises(index.ScanCancelled):
                index.scan_server('synthetic-only', stop_event=stop)
        walk.assert_not_called()
        save.assert_not_called()

    def test_partial_cancelled_scan_is_not_a_committable_snapshot(self):
        stop = threading.Event()
        old = {'10': [self.OLD]}
        original = copy.deepcopy(old)

        def fake_walk(root, onerror):
            self.assertEqual(root, 'synthetic-only')
            yield root, [], ['LR 20.sym']
            stop.set()

        with mock.patch('builtins.open', side_effect=AssertionError('No source reads')), \
             mock.patch.object(index.os, 'walk', side_effect=fake_walk), \
             mock.patch.object(index, 'save_index') as save:
            with self.assertRaises(index.ScanCancelled):
                index.scan_server('synthetic-only', stop_event=stop)
        self.assertEqual(old, original)
        save.assert_not_called()

    def test_json_format_and_atomic_replace_are_preserved_without_real_io(self):
        catalog = index.merge_index({'10': self.OLD}, {'20': [self.NEW]})
        handle = mock.MagicMock()
        handle.__enter__.return_value = handle
        handle.name = index.INDEX_FILE + '.synthetic.tmp'
        handle.fileno.return_value = 123
        with mock.patch.object(index.tempfile, 'NamedTemporaryFile', return_value=handle), \
             mock.patch.object(index.os, 'fsync') as fsync, \
             mock.patch.object(index.os, 'replace') as replace, \
             mock.patch.object(index.os.path, 'exists', return_value=False):
            self.assertTrue(index.save_index(catalog))
        serialized = ''.join(call[0][0] for call in handle.write.call_args_list)
        self.assertEqual(json.loads(serialized), {'10': [self.OLD], '20': [self.NEW]})
        handle.flush.assert_called_once()
        fsync.assert_called_once_with(123)
        replace.assert_called_once_with(handle.name, index.INDEX_FILE)


if __name__ == '__main__':
    unittest.main()
