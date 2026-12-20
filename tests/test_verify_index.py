"""Token lookup regressions; all paths are strings, no server reads."""
import importlib.util
import os
from pathlib import Path
import sys
import types
import unittest
from unittest.mock import patch

ROOT = Path(__file__).absolute().parent.parent
sys.path.insert(0, str(ROOT))
spec = importlib.util.spec_from_file_location('_verify_tokens_test', str(ROOT / 'verify.py'))
verify = importlib.util.module_from_spec(spec)
with patch.dict(sys.modules, {'config_store': types.SimpleNamespace()}):
    spec.loader.exec_module(verify)

class TokenSetTests(unittest.TestCase):
    def test_no_index_keeps_no_check_mode(self):
        self.assertIsNone(verify.build_token_set({}))

    def test_legacy_lr_key(self):
        self.assertEqual(verify.build_token_set({'lr 100 (note)': []}), {'100'})

    def test_canonical_index_uses_file_names(self):
        paths = [r'F:\__mock_server__\1.0\LR 100.sym', r'F:\__mock_server__\2.0\LR 200.sym']
        self.assertEqual(verify.build_token_set({'100': paths[:1], '200': paths[1:]}), {'100', '200'})

    def test_legacy_string_value(self):
        self.assertEqual(verify.build_token_set({'100': r'F:\__mock_server__\LR 100.sym'}), {'100'})

    def test_ls_file_is_not_a_lr_file(self):
        self.assertEqual(verify.build_token_set({'100': [r'F:\__mock_server__\LS 100.sym']}), set())

    def test_numbered_examples_share_the_drawing_token(self):
        paths = ['LR 190.120.00.02512 %d.sym' % n for n in range(1, 10)]
        self.assertEqual(verify.build_token_set({'190.120.00.02512': paths}), {'190.120.00.02512'})

    def test_no_filesystem_probes(self):
        with patch.object(os, 'walk', side_effect=AssertionError('No walks')), \
             patch.object(os, 'listdir', side_effect=AssertionError('No listing')), \
             patch.object(os.path, 'exists', side_effect=AssertionError('No stat')):
            self.assertEqual(verify.build_token_set({'100': ['LR 100.sym']}), {'100'})

if __name__ == '__main__':
    unittest.main()
