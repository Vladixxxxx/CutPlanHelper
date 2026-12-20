"""Do not confuse a Win11 smoke test with native Windows 7 SP1 x64 execution."""
import types
import unittest
from unittest import mock

import runtime_checks


class HostEnvironmentTests(unittest.TestCase):
    def detect(self, actual=(6, 1, 7601), reported=(6, 1, 7601), product_type=1, pointer_size=8):
        version = types.SimpleNamespace(major=reported[0], minor=reported[1], build=reported[2],
                                        platform_version=actual, product_type=product_type)
        with mock.patch.object(runtime_checks.os, 'name', 'nt'), \
                mock.patch.object(runtime_checks.sys, 'getwindowsversion', return_value=version, create=True), \
                mock.patch.object(runtime_checks.struct, 'calcsize', return_value=pointer_size):
            return runtime_checks.host_environment()

    def test_windows7_sp1_x64_is_recorded_as_native_target(self):
        report = self.detect()
        self.assertEqual(report['windows_platform_version'], [6, 1, 7601])
        self.assertIs(report['native_windows7_sp1_x64'], True)

    def test_windows7_without_sp1_is_not_the_supported_target(self):
        self.assertIs(self.detect(actual=(6, 1, 7600))['native_windows7_sp1_x64'], False)

    def test_actual_win11_not_manifest_compatibility_version_controls_result(self):
        report = self.detect(actual=(10, 0, 26200), reported=(6, 1, 7601))
        self.assertEqual(report['windows_platform_version'], [10, 0, 26200])
        self.assertIs(report['native_windows7_sp1_x64'], False)

    def test_32_bit_process_is_not_win7_x64_validation(self):
        self.assertIs(self.detect(pointer_size=4)['native_windows7_sp1_x64'], False)

    def test_server2008_r2_is_not_reported_as_windows7(self):
        self.assertIs(self.detect(product_type=3)['native_windows7_sp1_x64'], False)

    def test_non_windows_host_is_not_a_windows7_test(self):
        with mock.patch.object(runtime_checks.os, 'name', 'posix'):
            report = runtime_checks.host_environment()
        self.assertIsNone(report['windows_platform_version'])
        self.assertIs(report['native_windows7_sp1_x64'], False)


if __name__ == '__main__':
    unittest.main()
