"""DRG source precedence: synthetic cards only, no real projects or server access."""
import os
from pathlib import Path
import sys
import tempfile
import unittest
from xml.sax.saxutils import escape, quoteattr

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT), str(ROOT / 'tests')]
_ISOLATION = tempfile.TemporaryDirectory(prefix='cph-drg-import-', dir=str(ROOT / 'tests'))
os.environ.setdefault('CUTPLAN_DATA_DIR', os.path.join(_ISOLATION.name, 'data'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', os.path.join(_ISOLATION.name, 'templates'))

import verify
import verify_grouped
import test_verify_grouped as fixtures


SYMBOL = r'\\synthetic-no-server\parts\LR 10.1 (01-001-24).sym'


def quotation(records):
    body = ''.join('<Symbol name=%s count=%s/>' % (quoteattr(name), quoteattr(str(qty)))
                   for name, qty in records)
    return '<QuotationInfo><Info name="*.sym файлы">%s</Info></QuotationInfo>' % body


def order_text(records):
    text = '\n'.join('NOTE Количество деталей: %s = %s' % (name, qty) for name, qty in records)
    return '<OrderText>%s</OrderText>' % escape(text)


def card(body):
    return ('<RadanCompoundDocument xmlns="http://www.radan.com/ns/rcd">'
            '%s</RadanCompoundDocument>') % body


class DrgSourcePrecedenceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix='drg-card-', dir=_ISOLATION.name)
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / 'card.drg'

    def write(self, body):
        self.path.write_text(card(body), encoding='utf-8')
        return str(self.path)

    def quantities(self, body):
        path = self.write(body)
        old = verify.parse_drg_file(path)
        grouped = verify_grouped._parse_drg(path)
        return ([part['qty'] for part in old['parts']],
                [part['qty'] for part in grouped['parts']])

    def test_quotation_and_order_text_are_two_representations_not_two_cards(self):
        for qty in (1, 2, 11):
            for quotation_first in (True, False):
                with self.subTest(qty=qty, quotation_first=quotation_first):
                    info = quotation([('LR 10.1 (01-001-24)', qty)])
                    order = order_text([(SYMBOL, qty)])
                    body = info + order if quotation_first else order + info
                    self.assertEqual(self.quantities(body), ([qty], [qty]))

    def test_structured_parts_take_priority_and_sheet_multiplier_applies_once(self):
        body = ('<NumberSheets>3</NumberSheets><Parts><Part><FilePath>%s</FilePath>'
                '<NumOff>2</NumOff></Part></Parts>') % escape(SYMBOL)
        body += quotation([('LR 10.1 (01-001-24)', 2)]) + order_text([(SYMBOL, 6)])
        self.assertEqual(self.quantities(body), ([6], [6]))

    def test_order_text_is_fallback_only_when_quotation_has_no_symbols(self):
        body = '<QuotationInfo><Info name="*.sym файлы"/></QuotationInfo>'
        body += order_text([(SYMBOL, 4)])
        self.assertEqual(self.quantities(body), ([4], [4]))

    def test_legacy_total_counts_are_not_multiplied_by_number_sheets(self):
        for body in (quotation([('LR 10.1 (01-001-24)', 6)]), order_text([(SYMBOL, 6)])):
            with self.subTest(body=body):
                self.assertEqual(self.quantities('<NumberSheets>3</NumberSheets>' + body),
                                 ([6], [6]))

    def test_order_text_keeps_large_integral_counts_exact(self):
        quantity = 9007199254740993
        self.assertEqual(self.quantities(order_text([(SYMBOL, quantity)])),
                         ([quantity], [quantity]))

    def test_records_in_the_selected_source_are_not_blindly_deduplicated(self):
        body = quotation([('LR 10.1 (01-001-24)', 2), ('LR 10.1 (01-001-24)', 3)])
        body += order_text([(SYMBOL, 5)])
        self.assertEqual(self.quantities(body), ([2, 3], [2, 3]))

    def test_quotation_source_is_selected_as_a_whole_not_merged_with_order(self):
        body = quotation([('LR 10.1 (01-001-24)', 2)])
        body += order_text([(SYMBOL, 2), (r'C:\synthetic\LR 99.1.sym', 4)])
        self.assertEqual(self.quantities(body), ([2], [2]))

    def test_invalid_primary_quotation_count_does_not_fall_back_to_valid_order(self):
        for value in ('', '0', '-1', '1.5', 'NaN', 'True'):
            with self.subTest(value=value):
                path = self.write(quotation([('LR 10.1 (01-001-24)', value)]) +
                                  order_text([(SYMBOL, 1)]))
                with self.assertRaisesRegex(ValueError, 'DRG count'):
                    verify_grouped._parse_drg(path)

    def test_ignored_quotation_does_not_switch_to_secondary_order_source(self):
        path = self.write(quotation([('LR 10.1 (01-001-24)', 1)]) +
                          order_text([(r'C:\synthetic\LR 99.1.sym', 4)]))
        ignored = {verify_grouped._norm_name(SYMBOL)}
        parsed = verify_grouped._parse_drg(path, ignored)
        self.assertTrue(parsed['excluded'])
        self.assertEqual(parsed['parts'], [])

    def test_excluded_invalid_counts_do_not_raise_or_reappear_from_order_text(self):
        path = self.write(quotation([('LR 10.1 (01-001-24)', 'NaN')]) +
                          order_text([(SYMBOL, 1)]))
        ignored = {verify_grouped._norm_name(SYMBOL)}
        parsed = verify_grouped._parse_drg(path, ignored)
        self.assertTrue(parsed['excluded'])
        self.assertEqual(parsed['parts'], [])


class DrgComparisonRegressionTests(unittest.TestCase):
    def project(self, quantity):
        fixture = fixtures.GroupedVerifyTests()
        fixture.setUp()
        self.addCleanup(fixture.doCleanups)
        symbol = fixture.symbol('LR 10.1 (01-001-24)')
        fixture.add_group('a', 'Лист х/к 1,0х1250х2500',
                          [fixtures.item('10.1 (01-001-24)', str(quantity), 10, symbol)])
        fixture.excel = fixture.write()
        fixture.rns(fixture.key('a'), [(symbol, quantity)])
        return fixture, symbol

    def legacy(self, fixture, name, symbol, quantity):
        path = fixture.root / name
        path.write_text(card(quotation([('LR 10.1 (01-001-24)', quantity)]) +
                             order_text([(symbol, quantity)])), encoding='utf-8')

    def compare(self, fixture):
        return verify_grouped.compare_project(str(fixture.root), fixture.excel)

    def test_matching_legacy_card_no_longer_produces_false_red_row(self):
        fixture, symbol = self.project(2)
        self.legacy(fixture, 'legacy.drg', symbol, 2)
        result = self.compare(fixture)
        self.assertEqual(result['errors'], [])
        self.assertEqual(result['summary']['error'], 0)
        row = result['rows'][0]
        self.assertEqual((row['excel'], row['rns'], row['drg'], row['diff']), (2, 2, 2, 0))
        self.assertEqual((row['status'], row['level']), ('OK', 'ok'))
        self.assertEqual(result['drg_info'][0]['parts'], 1)

    def test_two_distinct_legacy_cards_remain_a_real_red_excess(self):
        fixture, symbol = self.project(1)
        self.legacy(fixture, 'first.drg', symbol, 1)
        self.legacy(fixture, 'second.drg', symbol, 1)
        result = self.compare(fixture)
        self.assertEqual(result['errors'], [])
        self.assertEqual(result['summary']['drg_files'], 2)
        row = result['rows'][0]
        self.assertEqual((row['excel'], row['rns'], row['drg'], row['diff']), (1, 1, 2, 1))
        self.assertEqual((row['status'], row['level']), ('Расхождение', 'error'))
        self.assertIn('first.drg', row['sources'])
        self.assertIn('second.drg', row['sources'])

    def test_true_legacy_shortage_is_not_hidden(self):
        fixture, symbol = self.project(2)
        self.legacy(fixture, 'shortage.drg', symbol, 1)
        result = self.compare(fixture)
        row = result['rows'][0]
        self.assertEqual((row['excel'], row['rns'], row['drg'], row['diff']), (2, 2, 1, -1))
        self.assertEqual((row['status'], row['level']), ('Расхождение', 'error'))


if __name__ == '__main__':
    unittest.main()
