"""SYM metadata resolver regressions: synthetic Windows paths and pure API stubs.

No production module initialization, user JSON, real SYM files or folder scans.
"""
import ast
import builtins
import copy
import ntpath
import os
from pathlib import Path
import re
import stat
import sys
import types
import unittest
from unittest.mock import Mock, patch

ROOT = Path(__file__).absolute().parent.parent
SOURCE = ROOT / 'sym_resolution.py'
A = r'C:\catalog\a\LR 190.1.sym'
B = r'C:\catalog\b\LR 190.1.sym'
C = r'C:\catalog\c\LR 190.1.sym'


def extract(filename, functions, assignments=(), classes=(), namespace=None):
    namespace = namespace if namespace is not None else {}
    tree = ast.parse((ROOT / filename).read_text(encoding='utf-8-sig'), filename=str(ROOT / filename))
    nodes = []
    for node in tree.body:
        if isinstance(node, ast.FunctionDef) and node.name in functions:
            nodes.append(node)
        elif isinstance(node, ast.ClassDef) and node.name in classes:
            nodes.append(node)
        elif isinstance(node, ast.Assign) and any(isinstance(target, ast.Name) and target.id in assignments for target in node.targets):
            nodes.append(node)
    exec(compile(ast.Module(body=nodes, type_ignores=[]), str(ROOT / filename), 'exec'), namespace)
    return namespace


def load_resolver():
    forbidden = Mock(side_effect=AssertionError('Unexpected storage/content read or scan'))
    naming = types.ModuleType('naming')
    naming.__dict__.update({'re': re})
    extract('naming.py', ('normalize_designation_letters', 'is_lettered_code', 'clean_part_name', 'strip_bracket_note', 'digits_code'),
            assignments=('CODE_DIGITS_RE',), namespace=naming.__dict__)
    names_scope = {'re': re, 'clean_part_name': naming.clean_part_name, 'strip_bracket_note': naming.strip_bracket_note}
    extract('sym_names.py', ('canon_code',), namespace=names_scope)
    index = types.ModuleType('file_index')
    index.__dict__.update({'canon_code': names_scope['canon_code']})
    extract('file_index.py', ('index_key', '_path_list', '_merge_paths', 'find_candidates'),
            classes=('_CanonicalIndex',), namespace=index.__dict__)
    links = types.ModuleType('sym_links')
    links.__dict__.update({'re': re, 'canon_code': names_scope['canon_code'],
                           'clean_part_name': naming.clean_part_name, 'load_links': forbidden})
    extract('sym_links.py', ('split_extra', 'make_key', 'sibling_key', 'inherit_execution'),
            assignments=('EXTRA_RE', 'EXEC_RE'), namespace=links.__dict__)
    links.inherit_execution = Mock(wraps=links.inherit_execution)
    module = types.ModuleType('_isolated_sym_resolution')
    tree = ast.parse(SOURCE.read_text(encoding='utf-8-sig'), filename=str(SOURCE))
    with patch.dict(sys.modules, {'naming': naming, 'file_index': index, 'sym_links': links}):
        exec(compile(tree, str(SOURCE), 'exec'), module.__dict__)
    return module, links, index, forbidden


class ResolverTests(unittest.TestCase):
    def setUp(self):
        self.config_before = sys.modules.get('config_store')
        self.module, self.links, self.index_module, self.forbidden = load_resolver()
        self.resolve = self.module.resolve_symbol
        self.probe = Mock(return_value=True)

    def tearDown(self):
        self.forbidden.assert_not_called()
        self.assertIs(sys.modules.get('config_store'), self.config_before)

    def stored(self, path=A, source='manual', server_name='LR 190.1', excel_name='190.1'):
        return {self.links.make_key(excel_name): {'server_name': server_name,
                                                'server_path': path, 'source': source}}

    def test_missing_means_no_records_and_has_exact_label(self):
        result = self.resolve('190.1', {}, probe=self.probe)
        self.assertEqual(result['status'], 'missing')
        self.assertEqual(result['label'], 'Не найден')
        self.assertEqual(result['path'], '')
        self.assertEqual(result['candidates'], [])
        self.probe.assert_not_called()
        self.assertIsNotNone(self.links.inherit_execution.call_args.args[1])

    def test_one_available_candidate_uses_real_filename_stem_and_index_source(self):
        result = self.resolve('190.1', {'190.1': A}, probe=self.probe)
        self.assertEqual(result['status'], 'available')
        self.assertEqual(result['label'], 'Файл найден и доступен')
        self.assertEqual(result['name'], 'LR 190.1')
        self.assertEqual(result['path'], A)
        self.assertEqual(result['source'], 'index')
        self.assertEqual(result['candidates'], [{'path': A, 'name': 'LR 190.1', 'available': True, 'error': ''}])

    def test_multiple_same_stems_at_different_paths_are_ambiguous_not_first(self):
        result = self.resolve('190.1', {'190.1': [B, A]}, probe=self.probe)
        self.assertEqual(result['status'], 'ambiguous')
        self.assertEqual(result['label'], 'Несколько вариантов')
        self.assertEqual(result['path'], '')
        self.assertEqual({row['path'] for row in result['candidates']}, {A, B})

    def test_raw_legacy_and_canonical_keys_merge_all_candidates_without_mutation(self):
        index = {'190.1': [A], 'LR 190.1 (note)': [B, A]}
        before = copy.deepcopy(index)
        result = self.resolve('LR 190.1', index, probe=self.probe)
        self.assertEqual(result['status'], 'ambiguous')
        self.assertEqual(len(result['candidates']), 2)
        self.assertEqual(index, before)
        canonical = self.index_module._CanonicalIndex({'190.1': [A, B]})
        self.assertEqual(self.resolve('190.1', canonical, probe=self.probe)['status'], 'ambiguous')

    def test_metadata_failures_do_not_abort_batch_and_one_available_wins(self):
        def probe(path):
            if path == A:
                raise FileNotFoundError('lost')
            if path == B:
                raise PermissionError('denied')
            return True
        result = self.resolve('190.1', {'190.1': [A, B, C]}, probe=probe)
        self.assertEqual(result['status'], 'available')
        self.assertEqual(result['path'], C)
        self.assertIn('FileNotFoundError', result['candidates'][0]['error'])
        self.assertIn('PermissionError', result['candidates'][1]['error'])

    def test_known_records_all_unavailable_have_exact_label_and_no_multi_path_guess(self):
        result = self.resolve('190.1', {'190.1': [A, B]}, probe=Mock(side_effect=OSError('offline')))
        self.assertEqual(result['status'], 'unavailable')
        self.assertEqual(result['label'], 'Есть запись, но файл недоступен')
        self.assertEqual(result['path'], '')
        self.assertTrue(all(not row['available'] and 'OSError' in row['error'] for row in result['candidates']))
        single = self.resolve('190.1', {'190.1': A}, probe=Mock(return_value=False))
        self.assertEqual(single['path'], A)
        self.assertEqual(single['status'], 'unavailable')

    def test_global_and_legacy_local_string_or_list_paths_form_one_catalog_pool(self):
        for local_value in (B, [B]):
            with self.subTest(local_value=local_value):
                result = self.resolve('190.1', {'190.1': A}, {'190.1': local_value}, probe=self.probe)
                self.assertEqual(result['status'], 'ambiguous')
                self.assertEqual({row['path'] for row in result['candidates']}, {A, B})
        result = self.resolve('190.1', {}, {'190.1': B}, probe=self.probe)
        self.assertEqual(result['source'], 'local')

    def test_windows_case_slash_and_alias_duplicates_do_not_create_ambiguity(self):
        alias = A.replace('\\', '/').upper()
        result = self.resolve('190.1', {'190.1': [A, alias]}, {'LR 190.1': alias}, probe=self.probe)
        self.assertEqual(result['status'], 'available')
        self.assertEqual(result['path'], A)
        self.assertEqual(len(result['candidates']), 1)
        self.probe.assert_called_once_with(A)

    def test_exact_separate_stems_prefer_exact_over_canonical_collisions(self):
        spaced = r'C:\catalog\LR 190.1 1.sym'
        joined = r'C:\catalog\LR 190.11.sym'
        index = {'190.11': [joined, spaced]}
        for query, expected in (('190.1 1', spaced), ('190.11', joined)):
            with self.subTest(query=query):
                result = self.resolve(query, index, probe=self.probe)
                self.assertEqual(result['status'], 'available')
                self.assertEqual(result['path'], expected)
                self.assertEqual(len(result['candidates']), 1)

    def test_local_legacy_digits_group_preserves_numbered_filename_selection(self):
        first = r'C:\extra\LR 190.1 1.sym'
        second = r'C:\extra\LR 190.1 2.sym'
        local = {'190.1': [first, second]}
        result = self.resolve('190.1 2', {}, local, probe=self.probe)
        self.assertEqual(result['path'], second)
        self.assertEqual(result['status'], 'available')
        self.assertEqual(self.resolve('190.1', {}, local, probe=self.probe)['status'], 'ambiguous')

    def test_bracket_note_link_key_matches_and_unnotified_lookup_stays_separate(self):
        exact_path = r'C:\catalog\LR 190.1 (01-22).sym'
        links = self.stored(exact_path, excel_name='190.1 (01-22)')
        result = self.resolve('LR 190.1 (01-22)', {'190.1': [A, exact_path]}, links=links, probe=self.probe)
        self.assertEqual(result['path'], exact_path)
        self.assertEqual(result['source'], 'manual')
        # Same notice in square brackets is the same pair.
        same = self.resolve('190.1 [01-22]', {'190.1': [A]}, links=links, probe=self.probe)
        self.assertEqual(same['path'], exact_path)
        # A different revision never silently inherits the confirmed notice path.
        other = self.resolve('190.1 [02-22]', {'190.1': [A, B]}, links=links, probe=self.probe)
        self.assertEqual(other['status'], 'ambiguous')

    def test_only_manual_exact_confirmation_blocks_fallback(self):
        manual = self.resolve('190.1', {'190.1': [A, B]}, links=self.stored(source='manual'),
                              probe=lambda path: path == B)
        self.assertEqual(manual['status'], 'unavailable')
        self.assertEqual(manual['path'], A)
        for source in ('local', 'sym_base', 'legacy-custom', ''):
            with self.subTest(source=source):
                hinted = self.resolve('190.1', {'190.1': [A, B]}, links=self.stored(source=source),
                                      probe=lambda path: path == B)
                self.assertEqual(hinted['status'], 'available')
                self.assertEqual(hinted['path'], B)

    def test_confirmed_path_can_be_available_even_when_catalog_is_ambiguous(self):
        result = self.resolve('190.1', {'190.1': [A, B]}, links=self.stored(A), probe=self.probe)
        self.assertEqual(result['status'], 'available')
        self.assertEqual(result['path'], A)
        self.assertEqual(len(result['candidates']), 2)

    def test_explicit_preferred_path_overrides_old_mapping_and_is_checked_itself(self):
        explicit = r'C:\manual\LR 190.1.sym'
        result = self.resolve('190.1', {'190.1': [A, B]}, links=self.stored(A),
                              preferred_path=explicit, probe=lambda path: path != explicit)
        self.assertEqual(result['status'], 'unavailable')
        self.assertEqual(result['path'], explicit)
        self.assertEqual(result['source'], 'manual')
        self.assertEqual({row['path'] for row in result['candidates']}, {explicit, A, B})

    def test_automatic_links_cannot_hide_multiple_current_available_paths(self):
        for source in ('index', 'auto', 'execution'):
            with self.subTest(source=source):
                result = self.resolve('190.1', {'190.1': [A, B]}, links=self.stored(A, source), probe=self.probe)
                self.assertEqual(result['status'], 'ambiguous')
                self.assertEqual(result['path'], '')
                alternate = self.resolve('190.1', {'190.1': [A, B]}, links=self.stored(A, source),
                                         probe=lambda path: path == B)
                self.assertEqual(alternate['status'], 'available')
                self.assertEqual(alternate['path'], B)

    def test_automatic_stale_other_or_parent_path_is_not_used_as_confirmation(self):
        child = r'C:\catalog\LR 190.1-01.sym'
        for source in ('index', 'auto', 'execution'):
            with self.subTest(source=source):
                links = self.stored(A, source=source, server_name='LR 190.1-01', excel_name='190.1-01')
                probe = Mock(return_value=True)
                unresolved = self.resolve('190.1-01', {}, links=links, probe=probe)
                self.assertEqual(unresolved['status'], 'unavailable')
                self.assertEqual(unresolved['path'], '')
                probe.assert_not_called()
                resolved = self.resolve('190.1-01', {'190.1-01': child}, links=links, probe=probe)
                self.assertEqual(resolved['path'], child)
                probe.assert_called_once_with(child)
        compatible = self.resolve('190.1', {}, links=self.stored(A, source='auto'), probe=self.probe)
        self.assertEqual(compatible['status'], 'available')
        self.assertEqual(compatible['path'], A)

    def test_name_hints_find_additional_records_but_do_not_blindly_select_a_hint(self):
        other = r'C:\catalog\LR 200.1.sym'
        links = self.stored('', source='auto', server_name='LR 200.1')
        result = self.resolve('190.1', {'190.1': A, '200.1': other}, links=links, probe=self.probe)
        self.assertEqual(result['status'], 'ambiguous')
        self.assertEqual(result['path'], '')
        hinted = self.resolve('missing', {'200.1': other}, preferred_name='LR 200.1', probe=self.probe)
        self.assertEqual(hinted['path'], other)

    def test_name_only_stored_mapping_without_file_record_is_unavailable(self):
        result = self.resolve('190.1', {}, links=self.stored('', server_name='LR 200.1'), probe=self.probe)
        self.assertEqual(result['status'], 'unavailable')
        self.assertEqual(result['path'], '')
        self.assertEqual(result['name'], 'LR 200.1')
        self.assertEqual(result['candidates'], [])
        self.probe.assert_not_called()

    def test_inheritance_is_name_only_and_never_reuses_parent_file_path(self):
        parent_path = r'C:\catalog\LR 200.1.sym'
        child_path = r'C:\catalog\LR 200.1-01.sym'
        links = self.stored(parent_path, server_name='LR 200.1')
        result = self.resolve('190.1-01', {'200.1-01': child_path}, links=links, probe=self.probe)
        self.assertEqual(result['status'], 'available')
        self.assertEqual(result['path'], child_path)
        self.probe.assert_called_once_with(child_path)
        self.links.inherit_execution.assert_called_with('190.1-01', links)
        missing = self.resolve('190.1-01', {}, links=links, probe=self.probe)
        self.assertEqual(missing['status'], 'missing')
        self.assertEqual(missing['name'], 'LR 200.1-01')
        self.assertEqual(missing['source'], 'execution')

    def test_default_probe_uses_stat_and_rejects_directories_without_open(self):
        forbidden = Mock(side_effect=AssertionError('Unexpected content open'))
        with patch.object(builtins, 'open', forbidden), \
             patch.object(self.module.os, 'stat', return_value=types.SimpleNamespace(st_mode=stat.S_IFREG | 0o600)) as metadata:
            result = self.resolve('190.1', {'190.1': A})
        self.assertEqual(result['status'], 'available')
        metadata.assert_called_once_with(A)
        forbidden.assert_not_called()
        with patch.object(self.module.os, 'stat', return_value=types.SimpleNamespace(st_mode=stat.S_IFDIR | 0o700)):
            directory = self.resolve('190.1', {'190.1': A})
        self.assertEqual(directory['status'], 'unavailable')
        self.assertIn('обычным', directory['candidates'][0]['error'])

    def test_non_sym_extensions_are_never_available_even_with_positive_probe(self):
        for extension in ('.txt', '.zip', '.pdf'):
            probe = Mock(return_value=True)
            result = self.resolve('190.1', {'190.1': A[:-4] + extension}, probe=probe)
            self.assertEqual(result['status'], 'unavailable')
            probe.assert_not_called()

    def test_stat_failures_are_per_candidate_errors_not_batch_exceptions(self):
        for failure in (FileNotFoundError('missing'), PermissionError('denied'), OSError('offline'), RuntimeError('probe broken')):
            with self.subTest(failure=failure), patch.object(self.module.os, 'stat', side_effect=failure):
                result = self.resolve('190.1', {'190.1': A})
                self.assertEqual(result['status'], 'unavailable')
                self.assertIn(type(failure).__name__, result['candidates'][0]['error'])

    def test_injectable_probe_shapes_are_normalized_without_unsafe_truthiness(self):
        for raw in (True, {'available': True, 'error': 'ignore for available'}, (True, ''), types.SimpleNamespace(st_mode=stat.S_IFREG)):
            with self.subTest(raw=raw):
                result = self.resolve('190.1', {'190.1': A}, probe=Mock(return_value=raw))
                self.assertEqual(result['status'], 'available')
                self.assertEqual(result['candidates'][0]['error'], '')
        for raw in (None, 'true', 1, {'available': 'false'}, (False, 'denied'), False):
            with self.subTest(raw=raw):
                result = self.resolve('190.1', {'190.1': A}, probe=Mock(return_value=raw))
                self.assertEqual(result['status'], 'unavailable')
                self.assertTrue(result['candidates'][0]['error'])

    def test_cache_is_batch_local_windows_normalized_and_return_values_are_detached(self):
        cache = {}
        first = self.resolve('190.1', {'190.1': A}, probe=self.probe, cache=cache)
        key = ntpath.normcase(ntpath.normpath(A))
        self.assertEqual(cache, {key: {'available': True, 'error': ''}})
        first['candidates'][0]['available'] = False
        first['candidates'][0]['error'] = 'do not poison cache'
        alias = A.replace('\\', '/').upper()
        second = self.resolve('190.1', {'190.1': alias}, probe=self.probe, cache=cache)
        self.assertEqual(second['status'], 'available')
        self.assertEqual(second['candidates'][0]['error'], '')
        self.probe.assert_called_once()
        self.probe.return_value = False
        fresh = self.resolve('190.1', {'190.1': A}, probe=self.probe, cache={})
        self.assertEqual(fresh['status'], 'unavailable')
        self.assertEqual(self.probe.call_count, 2)

    def test_no_cache_is_persisted_between_calls_and_readonly_cache_is_supported(self):
        probe = Mock(side_effect=[True, False])
        self.assertEqual(self.resolve('190.1', {'190.1': A}, probe=probe)['status'], 'available')
        self.assertEqual(self.resolve('190.1', {'190.1': A}, probe=probe)['status'], 'unavailable')
        cache = types.MappingProxyType({ntpath.normcase(A): {'available': True, 'error': ''}})
        forbidden = Mock(side_effect=AssertionError('Must reuse supplied cache'))
        self.assertEqual(self.resolve('190.1', {'190.1': A}, probe=forbidden, cache=cache)['status'], 'available')
        forbidden.assert_not_called()

    def test_all_business_snapshots_stay_immutable_including_wrapped_links(self):
        index, local, links = {'190.1': [A, B]}, {'190.1': [B, C]}, self.stored(A)
        wrapped = {'version': 2, 'links': links}
        before = copy.deepcopy((index, local, wrapped))
        result = self.resolve('190.1', index, local, wrapped, preferred_path=C, probe=self.probe, cache={})
        result['candidates'][0]['path'] = 'changed result only'
        self.assertEqual((index, local, wrapped), before)
        self.assertEqual(wrapped['links'], links)

    def test_calls_never_open_scan_migrate_or_load_user_data(self):
        forbidden = Mock(side_effect=AssertionError('Unexpected content/storage access'))
        with patch.object(builtins, 'open', forbidden), patch.object(os, 'walk', forbidden), patch.object(os, 'scandir', forbidden):
            self.resolve('190.1', {'190.1': [A, B]}, links=self.stored(A), probe=self.probe)
        forbidden.assert_not_called()
        tree = ast.parse(SOURCE.read_text(encoding='utf-8-sig'))
        calls = {node.func.attr for node in ast.walk(tree) if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)}
        self.assertFalse(calls & {'load_links', '_migrate', 'scan_server', 'scan_sym_folder', 'parse_sym_attributes', 'save_config', 'open'})
        self.assertFalse(any(isinstance(node, ast.Import) and any(alias.name == 'config_store' for alias in node.names) for node in ast.walk(tree)))


if __name__ == '__main__':
    unittest.main()
