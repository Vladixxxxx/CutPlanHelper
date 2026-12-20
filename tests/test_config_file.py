"""Settings-file safety: BOM, damaged JSON and unreadable scan roots."""
import json
import tempfile
import types
import unittest
from unittest import mock

import config_store


class ConfigFileTests(unittest.TestCase):
    def test_utf8_bom_settings_are_read_not_ignored(self):
        with tempfile.TemporaryDirectory(prefix='cutplan-config-') as folder:
            path = folder + '/config.json'
            with open(path, 'w', encoding='utf-8-sig') as handle:
                json.dump({'project_name': 'zapusk 932', 'search_drive': '\\\\srv\\lr',
                           'sym_auto_update': False}, handle)
            with mock.patch.object(config_store, 'CONFIG_FILE', path):
                cfg = config_store.load_config()
                stored, error = config_store.read_config_file()
        self.assertEqual(cfg['project_name'], 'zapusk 932')
        self.assertEqual(cfg['search_drive'], '\\\\srv\\lr')
        self.assertFalse(cfg['sym_auto_update'])
        self.assertEqual(stored['project_name'], 'zapusk 932')
        self.assertEqual(error, '')

    def test_damaged_settings_are_reported_and_never_silently_replaced(self):
        with tempfile.TemporaryDirectory(prefix='cutplan-config-') as folder:
            path = folder + '/config.json'
            with open(path, 'w', encoding='utf-8') as handle:
                handle.write('{ this is broken')
            with mock.patch.object(config_store, 'CONFIG_FILE', path):
                cfg = config_store.load_config()
                stored, error = config_store.read_config_file()
        self.assertEqual(stored, None)
        self.assertTrue(error)
        self.assertEqual(cfg['project_name'], config_store.DEFAULT_CONFIG['project_name'])

    def test_missing_file_is_not_an_error(self):
        with tempfile.TemporaryDirectory(prefix='cutplan-config-') as folder:
            with mock.patch.object(config_store, 'CONFIG_FILE', folder + '/none.json'):
                stored, error = config_store.read_config_file()
        self.assertEqual((stored, error), ({}, ''))

    def test_legacy_settings_migrate_to_agreed_modes(self):
        with tempfile.TemporaryDirectory(prefix='cutplan-config-') as folder:
            path = folder + '/config.json'
            with open(path, 'w', encoding='utf-8') as handle:
                json.dump({'sym_auto_update_interval': 60, 'orient_rules': [{'value': 7}]}, handle)
            with mock.patch.object(config_store, 'CONFIG_FILE', path):
                cfg = config_store.load_config()
        self.assertEqual(cfg['sym_auto_update_interval'], 21600)
        self.assertEqual(cfg['orientation_mode'], 'long_side')
        self.assertEqual(cfg['priority_mode'], 'group_relative')
        self.assertEqual(cfg['orient_rules'], [{'value': 7}])
