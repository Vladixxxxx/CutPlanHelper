"""Exact manual memory regressions: isolated modules and in-memory JSON only."""
import builtins
from contextlib import ExitStack
import copy
import importlib.util
import json
import os
from pathlib import Path
import sys
import types
import unittest
from unittest.mock import Mock, mock_open, patch

ROOT = Path(__file__).absolute().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
A = r'C:\__memory_synthetic__\a\LR 200.1.sym'
B = r'C:\__memory_synthetic__\b\LR 300.1.sym'
NOTICE = 'LR 190.1 (01-123-24)'


class ConfirmedMemoryTests(unittest.TestCase):
    def setUp(self):
        self.stack = ExitStack()
        self.addCleanup(self.stack.close)
        data_dir = os.environ.get('CUTPLAN_DATA_DIR', str(ROOT / 'qa' / 'agent_sym' / 'data'))
        config = types.ModuleType('config_store')
        config.DATA_DIR = data_dir
        config.INDEX_FILE = os.path.join(data_dir, 'files_index.json')
        config._atomic_write = Mock(side_effect=AssertionError('real persistence forbidden'))
        self.stack.enter_context(patch.dict(sys.modules, {'config_store': config}))
        for name in ('sym_names', 'file_index', 'sym_links', 'sym_resolution'):
            spec = importlib.util.spec_from_file_location(name, str(ROOT / (name + '.py')))
            module = importlib.util.module_from_spec(spec)
            sys.modules[name] = module
            spec.loader.exec_module(module)
            setattr(self, name, module)
        self.names, self.links, self.resolver = self.sym_names, self.sym_links, self.sym_resolution
        self.persisted = {'version': 99, 'entries': {}, 'aliases': {}, 'order': [], 'links': {},
                          'future_flags': {'keep': [1, {'nested': True}]}}
        self.save_success = True
        self.stack.enter_context(patch.object(self.names, '_load_raw', side_effect=lambda strict=False: copy.deepcopy(self.persisted)))
        def save(data):
            if self.save_success:
                self.persisted = copy.deepcopy(data)
            return self.save_success
        self.save = self.stack.enter_context(patch.object(self.names, '_save_raw', side_effect=save))
        self.stack.enter_context(patch.object(self.links.os.path, 'exists', return_value=False))
        self.stack.enter_context(patch.object(builtins, 'open', side_effect=AssertionError('content/data read forbidden')))
        self.stack.enter_context(patch.object(os, 'walk', side_effect=AssertionError('scan forbidden')))
        self.stack.enter_context(patch.object(os, 'scandir', side_effect=AssertionError('scan forbidden')))

    def confirm(self, original=NOTICE, path=A, name='LR 200.1'):
        return self.links.remember(original, name, server_path=path, source=self.links.SOURCE_MANUAL)

    def test_round_square_and_nc_notices_have_identical_pair_keys(self):
        equivalent = ('LR 190.1 (01-123-24)', 'LR 190.1 [01-123-24]', 'LR 190.1_01-123-24_',
                      'lr 190,1 ( 01 - 123 - 24 ).sym')
        self.assertEqual({self.links.make_key(name) for name in equivalent}, {'190.1|01-123-24'})
        self.assertEqual({self.names.memory_key(name) for name in equivalent}, {'190.1|01-123-24'})
        self.assertEqual({self.names.canon_code(name) for name in equivalent}, {'190.1'})
        self.confirm()
        for name in equivalent:
            self.assertEqual(self.links.lookup(name)['server_path'], A)

    def test_same_lr_different_notice_independent_and_no_code_only_aliases(self):
        self.confirm()
        self.confirm('LR 190.1 [02-123-24]', B, 'LR 300.1')
        self.assertEqual(self.links.lookup(NOTICE)['server_path'], A)
        self.assertEqual(self.links.lookup('190.1_02-123-24_')['server_path'], B)
        self.assertIsNone(self.links.lookup('190.1'))
        self.assertEqual(self.persisted['aliases'], {})
        self.assertEqual(self.persisted['entries'], {})

    def test_conflicting_confirmations_keep_variants_and_do_not_last_overwrite(self):
        first = self.confirm()
        selected = self.confirm(path=B, name='LR 300.1')
        self.assertEqual(first['server_path'], A)
        self.assertEqual(selected['server_path'], B)  # caller verification contract
        future = self.links.lookup(NOTICE)
        self.assertEqual(future['server_path'], '')
        self.assertEqual(future['server_name'], '')
        self.assertTrue(future['ambiguous'])
        self.assertEqual({v['server_path'] for v in self.links.lookup_variants(NOTICE)}, {A, B})
        result = self.resolver.resolve_symbol(NOTICE, {}, links=self.links.load_links(), probe=lambda path: path == A)
        self.assertEqual(result['status'], 'ambiguous')
        self.assertEqual(result['path'], '')
        self.assertEqual(len(result['candidates']), 2)

    def test_explicit_row_preferred_path_resolves_variant_without_mutating_memory(self):
        self.confirm()
        self.confirm(path=B, name='LR 300.1')
        before = copy.deepcopy(self.persisted)
        result = self.resolver.resolve_symbol(NOTICE, {}, links=self.links.load_links(),
                                              preferred_path=B, preferred_name='LR 300.1', probe=lambda path: True)
        self.assertEqual((result['status'], result['path']), ('available', B))
        self.assertEqual(self.persisted, before)

    def test_same_windows_path_deduplicated_case_slash_spellings(self):
        self.confirm()
        self.confirm(path=A.upper().replace('\\', '/'))
        self.assertEqual(len(self.links.lookup_variants(NOTICE)), 1)
        self.assertFalse(self.links.lookup(NOTICE)['ambiguous'])

    def test_single_stale_confirmed_path_never_falls_back(self):
        self.confirm()
        result = self.resolver.resolve_symbol(NOTICE, {'190.1': [B]}, links=self.links.load_links(),
                                              probe=lambda path: path == B)
        self.assertEqual((result['status'], result['path']), ('unavailable', A))
        self.assertTrue(any(candidate['path'] == A and not candidate['available'] for candidate in result['candidates']))

    def test_unnotified_mapping_never_confirms_another_notice(self):
        self.confirm('190.1')
        self.assertIsNone(self.links.lookup(NOTICE))
        result = self.resolver.resolve_symbol(NOTICE, {}, links=self.links.load_links(), probe=Mock())
        self.assertEqual(result['status'], 'missing')

    def test_only_manual_exact_sym_path_can_create_new_memory(self):
        for source in ('auto', 'index', 'execution', 'inner', 'guess', 'confirmed', 'local', 'sym_base'):
            self.assertIsNone(self.links.remember(NOTICE, 'LR 200.1', A, source=source))
        for path in ('', r'C:\fake\part.txt', r'C:\fake\part.zip'):
            self.assertIsNone(self.links.remember(NOTICE, 'LR 200.1', path))
        self.save.assert_not_called()
        self.assertEqual(self.persisted['links'], {})
        self.assertEqual(self.links.from_index({'190.1': [A]}), 0)
        self.assertEqual(self.links.from_sym_table([{'code': '190.1', 'stem': 'LR 190.1', 'path': A}]), 0)
        self.save.assert_not_called()

    def test_legacy_automatic_sources_are_hints_not_confirmation(self):
        for source in ('auto', 'inner', 'guess', 'sym_base', 'local', 'unknown-old-source'):
            entry = {'server_name': 'LR 190.1', 'server_path': A, 'source': source}
            snapshot = {self.links.make_key(NOTICE): entry}
            result = self.resolver.resolve_symbol(NOTICE, {'190.1': [A, B]}, links=snapshot, probe=lambda path: True)
            self.assertEqual(result['status'], 'ambiguous')
            self.assertEqual(self.links.lookup_variants(NOTICE, links=snapshot), [])
        self.save.assert_not_called()

    def test_legacy_manual_record_readable_without_promoting_fields(self):
        key = self.links.make_key(NOTICE)
        legacy = {'excel_name': NOTICE, 'server_name': 'LR 200.1', 'server_path': A,
                  'source': 'manual', 'future_variant_meta': {'keep': True}}
        self.persisted['links'][key] = copy.deepcopy(legacy)
        before = copy.deepcopy(self.persisted)
        self.assertEqual(self.links.lookup(NOTICE)['server_path'], A)
        self.assertEqual(self.resolver.resolve_symbol(NOTICE, {}, links=self.links.load_links(), probe=lambda path: True)['path'], A)
        self.assertEqual(self.persisted, before)
        self.save.assert_not_called()

    def test_equivalent_legacy_key_collisions_union_variants_not_first_record(self):
        self.persisted['links'] = {
            '190.1|01-123-24': {'source': 'manual', 'server_name': 'LR 200.1', 'server_path': A},
            'LR 190.1|01 - 123 - 24': {'source': 'manual', 'server_name': 'LR 300.1', 'server_path': B}}
        self.assertEqual(len(self.links.lookup_variants(NOTICE)), 2)
        result = self.resolver.resolve_symbol(NOTICE, {}, links=self.links.load_links(), probe=lambda path: True)
        self.assertEqual(result['status'], 'ambiguous')

    def test_unknown_json_and_variant_fields_survive_confirmation_and_copying(self):
        key = self.links.make_key(NOTICE)
        self.persisted['links'][key] = {'source': 'manual', 'server_name': 'LR 200.1', 'server_path': A,
                                      'future_link_meta': [1, 2], 'future_variant_meta': {'keep': True}}
        self.confirm()
        self.confirm(path=B, name='LR 300.1')
        self.assertEqual(self.persisted['version'], 99)
        self.assertEqual(self.persisted['future_flags'], {'keep': [1, {'nested': True}]})
        stored = self.persisted['links'][key]
        self.assertEqual(stored['future_link_meta'], [1, 2])
        self.assertEqual(stored['variants'][0]['future_variant_meta'], {'keep': True})
        result = self.links.lookup_variants(NOTICE)
        result[0]['future_variant_meta']['keep'] = False
        self.assertTrue(self.persisted['links'][key]['variants'][0]['future_variant_meta']['keep'])

    def test_failed_remember_and_forget_report_failure_keep_original_snapshot(self):
        self.confirm()
        before = copy.deepcopy(self.persisted)
        self.save_success = False
        self.assertIsNone(self.confirm(path=B, name='LR 300.1'))
        self.assertFalse(self.links.forget(NOTICE))
        self.assertEqual(self.persisted, before)

    def test_forget_one_variant_keeps_other_and_other_notice(self):
        self.confirm()
        self.confirm(path=B, name='LR 300.1')
        self.confirm('190.1 (02-123-24)', B, 'LR 300.1')
        self.assertTrue(self.links.forget(NOTICE, server_path=B))
        self.assertEqual(self.links.lookup(NOTICE)['server_path'], A)
        self.assertEqual(self.links.lookup('190.1 [02-123-24]')['server_path'], B)

    def test_name_descriptions_notice_safe_no_automatic_learning_or_bare_alias(self):
        self.names.remember_name(NOTICE, 'revision one')
        self.names.remember_name('190.1 [02-123-24]', 'revision two')
        self.assertEqual(self.names.get_entry(NOTICE)['correct_name'], 'revision one')
        self.assertEqual(self.names.get_entry('190.1_02-123-24_')['correct_name'], 'revision two')
        before = copy.deepcopy(self.persisted)
        for source in ('auto', 'inner', 'guess', 'confirmed'):
            self.names.remember_name('new-code', 'guessed', source=source)
        self.assertTrue(self.names.remember_alias(NOTICE, '200.1'))
        self.assertEqual(self.persisted, before)
        self.names.apply_memory([{'path': A, 'file_name': 'LR 200.1.sym', 'stem': 'LR 200.1', 'inner_name': 'LR 300.1'}])
        self.assertEqual(self.persisted, before)

    def test_atomic_forget_record_removes_three_components_for_exact_notice_only(self):
        self.confirm()
        self.names.remember_name(NOTICE, 'revision one')
        other = '190.1 (02-123-24)'
        self.confirm(other, B, 'LR 300.1')
        self.names.remember_name(other, 'revision two')
        self.persisted['aliases']['190.1'] = 'old-global-alias'
        self.assertTrue(self.names.forget_record(NOTICE))
        self.assertIsNone(self.names.get_entry(NOTICE))
        self.assertIsNone(self.links.lookup(NOTICE))
        self.assertEqual(self.links.lookup(other)['server_path'], B)
        self.assertEqual(self.names.get_entry(other)['correct_name'], 'revision two')
        self.assertEqual(self.persisted['aliases']['190.1'], 'old-global-alias')

    def test_read_only_legacy_overlay_then_forget_does_not_resurrect_record(self):
        key, other_key = self.links.make_key(NOTICE), self.links.make_key('190.1 (02-123-24)')
        legacy = {'links': {
            key: {'source': 'manual', 'server_name': 'LR 200.1', 'server_path': A},
            other_key: {'source': 'manual', 'server_name': 'LR 300.1', 'server_path': B}},
            'unknown_legacy_field': ['untouched']}
        opened = mock_open(read_data=json.dumps(legacy))
        before = copy.deepcopy(self.persisted)
        with patch.object(self.links.os.path, 'exists', side_effect=lambda path: path == self.links.LEGACY_FILE), \
             patch.object(builtins, 'open', opened), \
             patch.object(self.links.os, 'remove', side_effect=AssertionError('legacy deletion forbidden')) as remove:
            self.assertEqual(set(self.links.load_links()), {key, other_key})
            self.assertEqual(self.persisted, before)
            self.save.assert_not_called()
            self.assertTrue(self.links.forget(NOTICE))
            count_after_save = opened.call_count
            current = self.links.load_links()
            self.assertNotIn(key, current)
            self.assertEqual(current[other_key]['server_path'], B)
            self.assertTrue(self.persisted['links_snapshot_complete'])
            self.assertEqual(opened.call_count, count_after_save)
            remove.assert_not_called()
        self.assertTrue(all(call.args[1] == 'r' for call in opened.call_args_list))

    def test_atomic_forget_record_merges_legacy_without_losing_other_pair(self):
        key, other_key = self.links.make_key(NOTICE), self.links.make_key('190.1 (02-123-24)')
        legacy = {'links': {
            key: {'source': 'manual', 'server_name': 'LR 200.1', 'server_path': A},
            other_key: {'source': 'manual', 'server_name': 'LR 300.1', 'server_path': B,
                        'future_link_meta': {'keep': True}}}}
        self.persisted['entries'][self.names.memory_key(NOTICE)] = {'correct_name': 'old description', 'source': 'manual'}
        with patch.object(self.links.os.path, 'exists', side_effect=lambda path: path == self.links.LEGACY_FILE), \
             patch.object(builtins, 'open', mock_open(read_data=json.dumps(legacy))):
            self.assertTrue(self.names.forget_record(NOTICE))
            self.assertNotIn(key, self.links.load_links())
            self.assertEqual(self.links.load_links()[other_key]['future_link_meta'], {'keep': True})
            self.assertIsNone(self.names.get_entry(NOTICE))
        self.assertEqual(self.persisted['future_flags'], {'keep': [1, {'nested': True}]})

    def test_failed_legacy_forget_does_not_mark_snapshot_complete(self):
        key = self.links.make_key(NOTICE)
        legacy = {'links': {key: {'source': 'manual', 'server_name': 'LR 200.1', 'server_path': A}}}
        before = copy.deepcopy(self.persisted)
        self.save_success = False
        with patch.object(self.links.os.path, 'exists', side_effect=lambda path: path == self.links.LEGACY_FILE), \
             patch.object(builtins, 'open', mock_open(read_data=json.dumps(legacy))):
            self.assertFalse(self.links.forget(NOTICE))
            self.assertEqual(self.persisted, before)
            self.assertEqual(self.links.load_links()[key]['server_path'], A)

    def test_resolver_snapshot_cache_pure_and_metadata_probe_cached_locally(self):
        self.confirm()
        snapshot = self.links.load_links()
        before, cache = copy.deepcopy(snapshot), {}
        probe = Mock(return_value=True)
        self.resolver.resolve_symbol(NOTICE, {}, links=snapshot, probe=probe, cache=cache)
        result = self.resolver.resolve_symbol(NOTICE, {}, links=snapshot, probe=probe, cache=cache)
        result['candidates'][0]['available'] = False
        self.assertEqual(snapshot, before)
        probe.assert_called_once_with(A)
        self.assertEqual(len(cache), 1)


if __name__ == '__main__':
    unittest.main()
