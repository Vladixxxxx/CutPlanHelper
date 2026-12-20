"""Native RNS sheet-size regressions using synthetic XML and checked temp files only.

Production configuration, real RNS/SYM files and network paths are never imported/read.
"""
import ast
import builtins
from contextlib import contextmanager
from decimal import Decimal
import inspect
from pathlib import Path
import shutil
import tempfile
import types
import unittest
from unittest.mock import Mock, patch
import xml.etree.ElementTree as ET

PROJECT_DIR = Path(__file__).absolute().parent.parent
TESTS_DIR = PROJECT_DIR / "tests"
SOURCE_PATH = PROJECT_DIR / "rns_generator.py"
NS = "http://www.radan.com/ns/rns"


def load_generator():
    tree = ast.parse(SOURCE_PATH.read_text(encoding="utf-8-sig"), filename=str(SOURCE_PATH))
    # Standard-library imports only; keep the public I/O APIs for temp roundtrips.
    tree.body = [node for node in tree.body
                 if not (isinstance(node, ast.ImportFrom) and node.module == "naming")]
    scope = {"long_path": lambda path: path}
    exec(compile(tree, str(SOURCE_PATH), "exec"), scope)
    return scope


@contextmanager
def checked_temp_data():
    parent = TESTS_DIR.resolve()
    target = Path(tempfile.mkdtemp(prefix="_rns_dimensions_", dir=str(parent))).resolve()
    if target.parent != parent or not target.name.startswith("_rns_dimensions_"):
        raise AssertionError("Unexpected temporary directory")
    try:
        yield target
    finally:
        resolved = target.resolve()
        if resolved != target or resolved.parent != parent or not resolved.name.startswith("_rns_dimensions_"):
            raise AssertionError("Refusing unexpected cleanup target")
        shutil.rmtree(str(resolved))


def schedule(mode="default", x="2500", y="1250", stock=""):
    prefix = "r:" if mode == "prefixed" else ""
    declaration = ' xmlns:r="%s"' % NS if prefix else (' xmlns="%s"' % NS if mode == "default" else "")
    return '''<?xml version="1.0" encoding="UTF-8"?>
<!-- keep fake <SheetSource source="multi"><SheetX>2500</SheetX></SheetSource> -->
<{p}RadanSchedule{declaration} xmlns:other="urn:unrelated">
  <{p}JobDetails note="a > b">
    <{p}Units>mm</{p}Units>
    <{p}JobName>Старый проект 2500</{p}JobName>
    <{p}NestFolder>mock-project/1250</{p}NestFolder>
    <{p}Strategy>5.0/N2/Standard</{p}Strategy>
    <{p}ClampStripWidth>25</{p}ClampStripWidth>
    <{p}UseProjectSheets>n</{p}UseProjectSheets>
    <{p}SheetSource source = 'single' note="keep > quote">
      <{p}Sheet marker="keep">
        <{p}Material>FE37-1.3kW</{p}Material>
        <{p}Thickness>0.6</{p}Thickness>
        <{p}ThickUnits>mm</{p}ThickUnits>
        <{p}SheetX keep="yes"> \r\n {x}\t </{p}SheetX>
        <{p}SheetY>{y}</{p}SheetY>
        <{p}SheetUnits>mm</{p}SheetUnits>
        <{p}StockID>{stock}</{p}StockID>
      </{p}Sheet>
    </{p}SheetSource>
    <{p}UseRemnants>n</{p}UseRemnants>
    <{p}RemnantSaveFolder>mock-remnants</{p}RemnantSaveFolder>
  </{p}JobDetails>
  <{p}Parts count="1"><{p}Part><{p}Symbol>mock-symbol.sym</{p}Symbol><{p}Number>5</{p}Number></{p}Part></{p}Parts>
  <{p}Results><{p}SheetX>999</{p}SheetX><other:SheetX>2500</other:SheetX><{p}SheetY>888</{p}SheetY></{p}Results>
  <{p}Payload><![CDATA[<SheetSource source="project"><SheetX>2500</SheetX></SheetSource>]]></{p}Payload>
  <?keep <SheetX>2500</SheetX> ?>
</{p}RadanSchedule>
'''.format(p=prefix, declaration=declaration, x=x, y=y, stock=stock)


def expected_sizes(text, x="3000", y="1500", mode="default", old_x="2500", old_y="1250"):
    prefix = "r:" if mode == "prefixed" else ""
    before_x = '<%sSheetX keep="yes"> \r\n %s\t </%sSheetX>' % (prefix, old_x, prefix)
    after_x = '<%sSheetX keep="yes"> \r\n %s\t </%sSheetX>' % (prefix, x, prefix)
    before_y = '<%sSheetY>%s</%sSheetY>' % (prefix, old_y, prefix)
    after_y = '<%sSheetY>%s</%sSheetY>' % (prefix, y, prefix)
    if text.count(before_x) != 1 or text.count(before_y) != 1:
        raise AssertionError("Ambiguous test fixture")
    return text.replace(before_x, after_x, 1).replace(before_y, after_y, 1)


def parsed_dimensions(text):
    root = ET.fromstring(text)
    namespace = '{%s}' % NS if root.tag.startswith('{') else ''
    sheet = root.find(namespace + 'JobDetails/' + namespace + 'SheetSource/' + namespace + 'Sheet')
    return (Decimal(sheet.find(namespace + 'SheetX').text.strip()),
            Decimal(sheet.find(namespace + 'SheetY').text.strip()))


class SheetDimensionTests(unittest.TestCase):
    def setUp(self):
        self.scope = load_generator()
        self.update = self.scope["update_sheet_dimensions"]

    def test_default_namespace_only_two_values_change_and_all_other_text_is_exact(self):
        content = schedule()
        result = self.update(content, 3000, 1500)
        self.assertEqual(result, expected_sizes(content))
        self.assertEqual(parsed_dimensions(result), (Decimal(3000), Decimal(1500)))
        self.assertIn('<other:SheetX>2500</other:SheetX>', result)
        self.assertIn('<SheetX>999</SheetX>', result)

    def test_prefixed_namespace_preserves_prefixes_quotes_whitespace_and_declaration(self):
        content = schedule("prefixed")
        result = self.update(content, 3000, 1500)
        self.assertEqual(result, expected_sizes(content, mode="prefixed"))
        self.assertNotIn('ns0:', result)
        self.assertEqual(parsed_dimensions(result), (Decimal(3000), Decimal(1500)))

    def test_no_namespace_synthetic_schedule_is_supported(self):
        content = schedule("none")
        self.assertEqual(self.update(content, 3000, 1500), expected_sizes(content, mode="none"))

    def test_order_of_supplied_axes_is_preserved_not_swapped(self):
        content = schedule()
        result = self.update(content, 1250, 2500)
        self.assertEqual(result, expected_sizes(content, "1250", "2500"))
        self.assertEqual(parsed_dimensions(result), (Decimal(1250), Decimal(2500)))

    def test_unchanged_numeric_pair_returns_original_text_object(self):
        content = schedule(x="2.5e3", y="1250.000")
        self.assertIs(self.update(content, Decimal("2500.00"), 1250.0), content)

    def test_precision_has_no_context_rounding_exponent_or_float_artifacts(self):
        content = schedule()
        values = [(Decimal("3000.123456789012345678901234567890"), "3000.12345678901234567890123456789"),
                  (0.1, "0.1"), ("1e-6", "0.000001"), (123456789012345678901234567890, "123456789012345678901234567890")]
        for value, expected in values:
            with self.subTest(value=value):
                self.assertEqual(self.update(content, value, "1500.50"), expected_sizes(content, expected, "1500.5"))

    def test_bad_input_numbers_on_either_axis_raise_value_error(self):
        bad = [None, True, False, 0, -1, -0.0, float("nan"), float("inf"), -float("inf"),
               Decimal("NaN"), Decimal("sNaN"), Decimal("Infinity"), "", "bad", "1,5", "2500mm", [], {}, object()]
        for value in bad:
            for axis in (0, 1):
                with self.subTest(value=value, axis=axis):
                    pair = [3000, 1500]
                    pair[axis] = value
                    with self.assertRaises(ValueError):
                        self.update(schedule(), *pair)

    def test_bad_existing_numbers_and_non_leaf_dimensions_are_rejected(self):
        for value in ("0", "-1", "NaN", "Infinity", "true", "", "1,5", "<Value>2500</Value>"):
            for axis in ("x", "y"):
                with self.subTest(value=value, axis=axis), self.assertRaises(ValueError):
                    self.update(schedule(**{axis: value}), 3000, 1500)

    def test_input_and_xml_units_are_validated_without_conversion(self):
        for unit in ("in", "cm", "MM", None, True, 1):
            with self.subTest(input_unit=unit), self.assertRaises(ValueError):
                self.update(schedule(), 3000, 1500, units=unit)
        for tag in ("Units", "SheetUnits"):
            for unit in ("in", "cm", "MM", ""):
                content = schedule().replace('<%s>mm</%s>' % (tag, tag), '<%s>%s</%s>' % (tag, unit, tag))
                with self.subTest(tag=tag, unit=unit), self.assertRaises(ValueError):
                    self.update(content, 3000, 1500)

    def test_unknown_namespace_and_wrong_namespace_required_field_are_rejected(self):
        bad = [schedule().replace(NS, "urn:foreign"),
               schedule().replace('<SheetUnits>mm</SheetUnits>', '<other:SheetUnits>mm</other:SheetUnits>'),
               schedule().replace('<SheetY>1250</SheetY>', '<other:SheetY>1250</other:SheetY>'),
               schedule().replace('RadanSchedule', 'OtherSchedule')]
        for content in bad:
            with self.subTest(content=content[:100]), self.assertRaises(ValueError):
                self.update(content, 3000, 1500)

    def test_multi_project_shape_and_missing_source_are_rejected(self):
        for source in ("multi", "project", "shapes", "drawing", "", " single "):
            content = schedule().replace("source = 'single'", "source = '%s'" % source)
            with self.subTest(source=source), self.assertRaises(ValueError):
                self.update(content, 3000, 1500)
        for content in (schedule().replace("source = 'single'", ''),
                        schedule().replace('<UseProjectSheets>n</UseProjectSheets>', '<UseProjectSheets>y</UseProjectSheets>')):
            with self.assertRaises(ValueError):
                self.update(content, 3000, 1500)

    def test_missing_or_duplicate_native_fields_and_sheets_are_rejected(self):
        content = schedule()
        mutations = [content.replace('<SheetY>1250</SheetY>', ''),
                     content.replace('<SheetY>1250</SheetY>', '<SheetY>1250</SheetY><SheetY>5</SheetY>'),
                     content.replace('<SheetY>1250</SheetY>', '<SheetY>1250</SheetY><other:SheetY>5</other:SheetY>'),
                     content.replace('<SheetUnits>mm</SheetUnits>', ''),
                     content.replace('<SheetUnits>mm</SheetUnits>', '<SheetUnits>mm</SheetUnits><SheetUnits>mm</SheetUnits>'),
                     content.replace('<Units>mm</Units>', ''),
                     content.replace('<Units>mm</Units>', '<Units>mm</Units><Units>mm</Units>'),
                     content.replace('</Sheet>', '</Sheet><Sheet/>'),
                     content.replace('</SheetSource>', '</SheetSource><SheetSource source="single"><Sheet/></SheetSource>'),
                     content.replace('</JobDetails>', '</JobDetails><JobDetails/>')]
        for value in mutations:
            with self.subTest(value=value[:100]), self.assertRaises(ValueError):
                self.update(value, 3000, 1500)

    def test_nonempty_stock_id_blocks_change_but_numeric_noop_is_safe(self):
        content = schedule(stock="STOCK-1", x="2500.00", y="1250.0")
        self.assertIs(self.update(content, 2500, Decimal("1250")), content)
        with self.assertRaises(ValueError):
            self.update(content, 3000, 1500)

    def test_selfclosing_dimensions_can_be_filled_with_attributes_and_prefix_retained(self):
        content = schedule("prefixed")
        before_x = '<r:SheetX keep="yes"> \r\n 2500\t </r:SheetX>'
        content = content.replace(before_x, '<r:SheetX keep="yes" />').replace('<r:SheetY>1250</r:SheetY>', '<r:SheetY/>')
        expected = content.replace('<r:SheetX keep="yes" />', '<r:SheetX keep="yes" >3000</r:SheetX>').replace('<r:SheetY/>', '<r:SheetY>1500</r:SheetY>')
        self.assertEqual(self.update(content, 3000, 1500), expected)
        self.assertEqual(parsed_dimensions(expected), (Decimal(3000), Decimal(1500)))
        with self.assertRaises(ValueError):
            self.update(content.replace('<r:StockID></r:StockID>', '<r:StockID>ID</r:StockID>'), 3000, 1500)

    def test_comments_cdata_and_processing_instructions_inside_values_survive(self):
        fragments = [("25<!-- keep <SheetX>777</SheetX> -->00", "3000<!-- keep <SheetX>777</SheetX> -->"),
                     ("25<?keep <SheetX>777</SheetX> ?>00", "3000<?keep <SheetX>777</SheetX> ?>"),
                     ("<![CDATA[2500]]>", "<![CDATA[3000]]>")]
        for old_x, new_x in fragments:
            content = schedule(x=old_x, y="<![CDATA[1250]]>")
            expected = expected_sizes(content, new_x, "<![CDATA[1500]]>", old_x=old_x, old_y="<![CDATA[1250]]>")
            with self.subTest(old_x=old_x):
                self.assertEqual(self.update(content, 3000, 1500), expected)

    def test_numeric_entities_are_noop_preserved_or_updated_in_target_only(self):
        content = schedule(x="&#50;500")
        self.assertIs(self.update(content, 2500, 1250), content)
        self.assertEqual(self.update(content, 3000, 1500), expected_sizes(content, old_x="&#50;500"))

    def test_malformed_xml_and_dtd_are_rejected_before_any_file_access(self):
        content = schedule()
        bad = ["", content.replace('</Sheet>', '</Wrong>'), content.replace('</RadanSchedule>', ''),
               content.replace('<JobName>', '<JobName>\x01'), '<RadanSchedule><!-- unfinished',
               '<RadanSchedule><![CDATA[unfinished', '<RadanSchedule><?unfinished',
               '<!DOCTYPE RadanSchedule SYSTEM "file:///mock-only.dtd">' + content[content.index('<RadanSchedule'):],
               '<!DOCTYPE RadanSchedule [<!ENTITY x "size">]>' + content[content.index('<RadanSchedule'):]]
        forbidden = Mock(side_effect=AssertionError("Unexpected I/O"))
        with patch.object(builtins, 'open', forbidden), patch.object(self.scope['ET'], 'parse', forbidden):
            for value in bad:
                with self.subTest(value=value[:80]), self.assertRaises(ValueError):
                    self.update(value, 3000, 1500)
        forbidden.assert_not_called()

    def test_helper_does_not_call_io_apis_and_never_serializes_entire_xml(self):
        content = schedule()
        forbidden = Mock(side_effect=AssertionError("Unexpected I/O or serialization"))
        self.scope['open'] = forbidden
        self.scope['os'] = types.SimpleNamespace(path=forbidden, open=forbidden)
        self.scope['tempfile'] = forbidden
        self.scope['long_path'] = forbidden
        self.scope['read_rns'] = forbidden
        self.scope['write_rns'] = forbidden
        with patch.object(self.scope['ET'], 'parse', forbidden), patch.object(self.scope['ET'], 'tostring', forbidden):
            self.assertEqual(self.update(content, 3000, 1500), expected_sizes(content))
        forbidden.assert_not_called()

    def test_encoding_roundtrip_preserves_utf8_cp1251_bom_and_all_other_bytes(self):
        cases = [('utf-8', 'UTF-8'), ('utf-8-sig', 'UTF-8'),
                 ('cp1251', 'UTF-8'), ('cp1251', 'windows-1251')]
        with checked_temp_data() as data:
            for index, (encoding, declaration) in enumerate(cases):
                content = schedule().replace('encoding="UTF-8"', 'encoding="%s"' % declaration)
                path = data / ('synthetic-%d.rns' % index)
                before = content.encode(encoding)
                path.write_bytes(before)
                decoded, detected = self.scope['read_rns'](str(path))
                self.assertEqual(decoded, content)
                self.assertEqual(detected, encoding)
                updated = self.update(decoded, 3000, 1500)
                self.scope['write_rns'](str(path), updated, detected)
                with self.subTest(encoding=encoding, declaration=declaration):
                    self.assertEqual(path.read_bytes(), expected_sizes(content).encode(encoding))
            self.assertEqual(sorted(path.name for path in data.iterdir()),
                             ['synthetic-0.rns', 'synthetic-1.rns', 'synthetic-2.rns', 'synthetic-3.rns'])

    def test_existing_public_api_signatures_and_parts_content_are_unchanged(self):
        expected = {'read_rns': ('path',), 'write_rns': ('path', 'text', 'enc'),
                    'build_parts_xml': ('parts',), 'replace_parts': ('content', 'parts_xml')}
        for name, parameters in expected.items():
            self.assertEqual(tuple(inspect.signature(self.scope[name]).parameters), parameters)
        content = schedule()
        part = {'sym_path': 'mock-path.sym', 'qty': 3, 'material': 'FE37', 'thickness': 1,
                'orient': 7, 'strategy': '5.0/N2/Standard'}
        parts = self.scope['build_parts_xml']([part])
        replaced = self.scope['replace_parts'](content, parts)
        updated = self.update(replaced, 3000, 1500)
        self.assertIn(parts, updated)
        self.assertEqual(updated, expected_sizes(replaced))

    def test_optional_empty_stock_and_absent_project_flag_do_not_get_added(self):
        content = schedule().replace('<StockID></StockID>', '').replace('<UseProjectSheets>n</UseProjectSheets>', '')
        self.assertEqual(self.update(content, 3000, 1500), expected_sizes(content))


if __name__ == '__main__':
    unittest.main()
