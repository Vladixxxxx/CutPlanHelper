"""Headless SYM/RNS regressions; no UI, config roots or recursive scans."""
import builtins
import hashlib
import ntpath
import os
from pathlib import Path
import sys
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET

PROJECT_DIR = Path(__file__).absolute().parent.parent
FIXTURE_DIR = PROJECT_DIR.parent / "test"
sys.path.insert(0, str(PROJECT_DIR))

import rns_generator
import rns_logic
import sym_parser

SYM_PATHS = tuple(FIXTURE_DIR / ("LR 190.120.00.02512 %d.sym" % n)
                  for n in range(1, 10))
RNS_PATH = FIXTURE_DIR / "test.rns"
RNS_ORIENTS = ("1", "2", "3", "5", "6", "7", "8", "7", "7")
SYM_SHA256 = "aa0a3a032b7c45e017d267ec4ae19782e25e5474157d22e4505fc239b364dec4"
NS = {"c": "http://www.radan.com/ns/rcd", "r": "http://www.radan.com/ns/rns"}


def sym_text(orientation="7", x=1000, y=30, material="FE37", strategy=""):
    orient = ('<Attr num="122" name="Orientation" value="%s"/>' % orientation
              if orientation is not None else "")
    return ("<RadanAttributes>"
            '<Attr num="119" name="Material" value="%s"/>'
            '<Attr num="120" name="Thickness" value="1"/>'
            "%s"
            '<Attr num="165" name="Bounding box X" value="%s"/>'
            '<Attr num="166" name="Bounding box Y" value="%s"/>'
            '<Attr num="146" name="Strategy" value="%s"/>'
            "</RadanAttributes>") % (material, orient, x, y, strategy)


def parse_text(text, defaults=None):
    with patch.object(sym_parser, "read_sym_text", return_value=text):
        return sym_parser.parse_sym_attributes("__in_memory__.sym", defaults)


def geometry(x=200, y=30, area=None):
    long_side, short_side = max(x, y), min(x, y)
    return {"box_x": x, "box_y": y, "long": long_side, "short": short_side,
            "area": x * y if area is None else area,
            "ratio": long_side / short_side, "color": "FE37", "material": "FE37"}


class ParserTests(unittest.TestCase):
    def test_explicit_orientation_is_not_replaced_by_geometry(self):
        for code in map(str, range(1, 10)):
            for x, y in ((1000, 30), (30, 1000), (30, 30)):
                with self.subTest(code=code, x=x, y=y):
                    data = parse_text(sym_text(code, x, y))
                    self.assertEqual(data["orient"], code)

    def test_priority_remains_the_caller_default(self):
        for priority in map(str, range(1, 10)):
            defaults = {"orient": "3", "priority": priority}
            before = dict(defaults)
            with self.subTest(priority=priority):
                data = parse_text(sym_text("6"), defaults)
                self.assertEqual(data["orient"], "6")
                self.assertEqual(data["priority"], priority)
                self.assertEqual(defaults, before)

    def test_missing_or_empty_orientation_preserves_defaults(self):
        for orient in (None, ""):
            with self.subTest(orient=orient):
                data = parse_text(sym_text(orient), {"orient": "2", "priority": "3"})
                self.assertEqual(data["orient"], "2")
                self.assertEqual(data["priority"], "3")

    def test_builtin_defaults_are_conservative(self):
        data = parse_text(sym_text(None, 1000, 30))
        self.assertEqual(data["orient"], "7")
        self.assertEqual(data["priority"], "5")
        self.assertEqual(data["long_side"], 1000)
        self.assertEqual(data["short_side"], 30)
        self.assertEqual(data["area_mm2"], 30000)

    def test_unreadable_file_preserves_defaults(self):
        with patch.object(sym_parser, "read_sym_text", return_value=""):
            data = sym_parser.parse_sym_attributes("__in_memory__.sym",
                                                   {"orient": "2", "priority": "3"})
        self.assertEqual(data["orient"], "2")
        self.assertEqual(data["priority"], "3")
        self.assertIn("_error", data)

    def test_xml_entities_decode_once_and_roundtrip_semantically(self):
        for material in ("A&amp;B", "A&#38;B", "A&#x26;B"):
            with self.subTest(material=material):
                data = parse_text(sym_text("7", material=material,
                                           strategy="Laser &quot;foil&quot;"))
                self.assertEqual(data["material"], "A&B")
                self.assertEqual(data["strategy"], 'Laser "foil"')
                part = {"sym_path": "part.sym", "qty": "1", "material": data["material"],
                        "thickness": data["thickness"], "strategy": data["strategy"],
                        "orient": data["orient"], "priority": data["priority"]}
                root = ET.fromstring(rns_generator.build_parts_xml([part]))
                self.assertEqual(root.findtext("Part/Material"), "A&B")
                self.assertEqual(root.findtext("Part/Strategy"), 'Laser "foil"')
        data = parse_text(sym_text(material="A&amp;amp;B"))
        self.assertEqual(data["material"], "A&amp;B")


class RuleTests(unittest.TestCase):
    def rule_cfg(self, code=5, align="long_x"):
        return {"orient_rules": [{"enabled": True, "align": align, "long_min": 200,
                                  "short_max": 40, "ratio_min": 5, "value": code}],
                "forms_enabled": False}

    def test_native_axes_mapping_for_5_and_6(self):
        for code, align, expected in ((5, "long_x", (5, 6)),
                                      (5, "short_x", (6, 5)),
                                      (6, "long_x", (6, 5)),
                                      (6, "short_x", (5, 6))):
            for dims, value in zip(((200, 30), (30, 200)), expected):
                with self.subTest(code=code, align=align, dims=dims):
                    self.assertEqual(rns_logic.orient_code(geometry(*dims),
                                                           self.rule_cfg(code, align)), value)

    def test_default_long_x_mapping_without_an_align_field(self):
        self.assertEqual(rns_logic.orient_code(geometry(200, 30), {}), 5)
        self.assertEqual(rns_logic.orient_code(geometry(30, 200), {}), 6)

    def test_other_orientation_codes_are_literal(self):
        for code in (1, 2, 3, 4, 7, 8, 9):
            for align in ("long_x", "short_x"):
                for dims in ((200, 30), (30, 200)):
                    with self.subTest(code=code, align=align, dims=dims):
                        self.assertEqual(rns_logic.orient_code(geometry(*dims),
                                                               self.rule_cfg(code, align)), code)

    def test_unknown_native_axes_do_not_trigger_mapping(self):
        for code in (5, 6):
            for align in ("long_x", "short_x"):
                geo = geometry()
                del geo["box_x"]
                del geo["box_y"]
                self.assertEqual(rns_logic.orient_code(geo, self.rule_cfg(code, align)), code)
                for axes in ((0, 30), (30, 0), (30, 30)):
                    geo.update(box_x=axes[0], box_y=axes[1])
                    self.assertEqual(rns_logic.orient_code(geo, self.rule_cfg(code, align)), code)

    def test_forms_disabled_empty_or_disabled_rules_use_literal_default(self):
        for rules in ([], [{"enabled": False, "value": 1}]):
            cfg = {"orient_rules": rules, "forms_enabled": False, "orient_default": 2}
            self.assertEqual(rns_logic.orient_code(geometry(), cfg), 2)
        self.assertEqual(rns_logic.orient_code(None, {"orient_default": 3}), 3)

    def test_forms_rules_match_sorted_shape_then_map_axes(self):
        for align, expected in (("long_x", (5, 6)), ("short_x", (6, 5))):
            cfg = {"orient_rules": [], "forms_enabled": True,
                   "forms_rules": [{"enabled": True, "align": align,
                                    "long_min": 200, "short_max": 40,
                                    "ratio_min": 5, "orient": 5}]}
            for dims, value in zip(((200, 30), (30, 200)), expected):
                self.assertEqual(rns_logic.orient_code(geometry(*dims), cfg), value)

    def test_priority_reverse_changes_only_calculated_rule_values(self):
        for area, value in ((100, 1), (10000, 3), (50000, 5), (100000, 7), (300000, 9)):
            geo = geometry(area=area)
            self.assertEqual(rns_logic.priority_code(geo, {"prio_reverse": False}), value)
            self.assertEqual(rns_logic.priority_code(geo, {"prio_reverse": True}), 10 - value)
        cfg = {"prio_reverse": True, "prio_rules": [], "prio_default": 3}
        self.assertEqual(rns_logic.priority_code(geometry(), cfg), 3)
        self.assertEqual(rns_logic.priority_code(None, cfg), 3)

    def test_disabled_boolean_rules_are_skipped_for_priority_and_forms(self):
        self.assertEqual(rns_logic._num(False, 1), 0)
        self.assertEqual(rns_logic._num(True, 0), 1)
        cfg = {"prio_rules": [{"enabled": False, "value": 1}], "prio_default": 3}
        self.assertEqual(rns_logic.priority_code(geometry(), cfg), 3)
        cfg = {"orient_rules": [], "forms_enabled": True,
               "forms_rules": [{"enabled": False, "orient": 5}], "orient_default": 2}
        self.assertEqual(rns_logic.orient_code(geometry(), cfg), 2)

    def test_priority_range_boundary_keeps_first_match_policy(self):
        self.assertEqual(rns_logic.priority_code(geometry(area=5000), {}), 1)
        self.assertEqual(rns_logic.priority_code(geometry(area=5000.1), {}), 3)

    def test_disabled_apply_does_not_read_or_enumerate_any_file(self):
        base = {"orient": "8", "priority": "2", "material": "FE37"}
        with patch.object(rns_logic, "geometry") as load_geo, \
             patch.object(builtins, "open", side_effect=AssertionError("unexpected file access")), \
             patch.object(os, "scandir", side_effect=AssertionError("unexpected enumeration")):
            result = rns_logic.apply(None, {"orient_enabled": False, "prio_enabled": False}, base)
        load_geo.assert_not_called()
        self.assertEqual(result, base)
        self.assertIsNot(result, base)

    def test_apply_with_no_geometry_does_not_replace_explicit_values(self):
        base = {"orient": "8", "priority": "2"}
        with patch.object(rns_logic, "geometry", return_value=None):
            self.assertEqual(rns_logic.apply(None, {}, base), base)

    def test_apply_each_flag_keeps_the_other_explicit_value(self):
        base = {"orient": "8", "priority": "2"}
        with patch.object(rns_logic, "geometry", return_value=geometry()):
            only_priority = rns_logic.apply(None, {"orient_enabled": False}, base)
            only_orient = rns_logic.apply(None, {"prio_enabled": False}, base)
        self.assertEqual(only_priority["orient"], "8")
        self.assertEqual(only_priority["priority"], "3")
        self.assertEqual(only_orient["orient"], "5")
        self.assertEqual(only_orient["priority"], "2")
        self.assertEqual(base, {"orient": "8", "priority": "2"})


class FixtureTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        required = SYM_PATHS + (RNS_PATH,)
        if not all(path.is_file() for path in required):
            raise unittest.SkipTest("Nine explicit SYM/RNS fixtures are required in ../test")
        cls.original_bytes = {path: path.read_bytes() for path in required}
        cls.rns_text, cls.rns_encoding = rns_generator.read_rns(str(RNS_PATH))
        cls.parts = ET.fromstring(cls.rns_text).findall("r:Parts/r:Part", NS)

    def test_nine_sym_files_are_identical_but_rns_values_are_independent(self):
        self.assertEqual(len(self.parts), 9)
        for i, (path, part) in enumerate(zip(SYM_PATHS, self.parts), 1):
            with self.subTest(example=i):
                raw = self.original_bytes[path]
                self.assertEqual(hashlib.sha256(raw).hexdigest(), SYM_SHA256)
                attrs = ET.fromstring(raw).findall("c:RadanAttributes/c:Group/c:Attr", NS)
                orient = next(a for a in attrs if a.get("num") == "122")
                self.assertEqual(orient.get("value"), "7")
                self.assertFalse(any("prior" in (a.get("name") or "").lower() for a in attrs))
                self.assertEqual(ntpath.basename(part.findtext("r:Symbol", namespaces=NS)), path.name)
                self.assertEqual(part.findtext("r:Orient", namespaces=NS), RNS_ORIENTS[i - 1])
                self.assertEqual(part.findtext("r:Priority", namespaces=NS), str(i))

    def test_all_nine_parser_values_and_disabled_apply_are_conservative(self):
        for i, path in enumerate(SYM_PATHS, 1):
            with self.subTest(example=i):
                data = sym_parser.parse_sym_attributes(str(path), {"priority": str(i)})
                self.assertEqual(data["orient"], "7")
                self.assertEqual(data["priority"], str(i))
                schedule_values = {"orient": RNS_ORIENTS[i - 1], "priority": str(i)}
                unchanged = rns_logic.apply(str(path), {"orient_enabled": False,
                                                       "prio_enabled": False}, schedule_values)
                self.assertEqual(unchanged, schedule_values)

    def test_geometry_preserves_native_axes_and_contour_area_with_bbox_fallback(self):
        geo = rns_logic.geometry(str(SYM_PATHS[0]))
        self.assertAlmostEqual(geo["box_x"], 830.9995135)
        self.assertAlmostEqual(geo["box_y"], 256.70304)
        self.assertEqual(geo["long"], 831)
        self.assertEqual(geo["short"], 256.7)
        # Contour Area (attr 162) is used for grouping; bbox remains available.
        self.assertAlmostEqual(geo["area"], 173811.4199)
        self.assertAlmostEqual(geo["box_x"] * geo["box_y"], 213320.1, places=0)
        self.assertEqual(geo["area_source"], "contour")

    def test_nine_schedule_pairs_roundtrip_without_inference_from_sym(self):
        model = []
        for part in self.parts:
            def text(tag):
                return part.findtext("r:" + tag, default="", namespaces=NS)
            model.append({"sym_path": text("Symbol"), "qty": text("Number"),
                          "orient": text("Orient"), "priority": text("Priority"),
                          "material": text("Material"), "thickness": text("Thickness"),
                          "strategy": text("Strategy")})
        rebuilt = rns_generator.replace_parts(self.rns_text, rns_generator.build_parts_xml(model))
        after = ET.fromstring(rebuilt).findall("r:Parts/r:Part", NS)
        self.assertEqual(len(after), 9)
        for i, part in enumerate(after, 1):
            self.assertEqual(part.findtext("r:Orient", namespaces=NS), RNS_ORIENTS[i - 1])
            self.assertEqual(part.findtext("r:Priority", namespaces=NS), str(i))

    def test_fixture_reads_use_only_explicit_inputs_and_do_not_write_or_scan(self):
        allowed = {os.path.normcase(os.path.abspath(str(p))) for p in SYM_PATHS + (RNS_PATH,)}
        actual_open = builtins.open
        opened = []
        def guarded_open(path, mode="r", *args, **kwargs):
            key = os.path.normcase(os.path.abspath(os.fsdecode(path)))
            self.assertIn(key, allowed)
            self.assertFalse(any(flag in mode for flag in "wax+"), "fixture write attempted")
            opened.append(key)
            return actual_open(path, mode, *args, **kwargs)
        with patch.object(builtins, "open", side_effect=guarded_open), \
             patch.object(os, "scandir", side_effect=AssertionError("unexpected enumeration")), \
             patch.object(os, "listdir", side_effect=AssertionError("unexpected enumeration")):
            for path in SYM_PATHS:
                sym_parser.parse_sym_attributes(str(path))
                rns_logic.geometry(str(path))
            rns_generator.read_rns(str(RNS_PATH))
        self.assertEqual(set(opened), allowed)
        for path, before in self.original_bytes.items():
            self.assertEqual(path.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
