"""One-job print preparation with actual temporary PDFs; no real printer calls."""
import hashlib
import os
from pathlib import Path
import sys
import tempfile
import threading
import unittest
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
_ISOLATION = tempfile.TemporaryDirectory(prefix='cph-print-bundle-import-')
os.environ.setdefault('CUTPLAN_DATA_DIR', str(Path(_ISOLATION.name) / 'data'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', str(Path(_ISOLATION.name) / 'templates'))
import fitz
import pdf_editor
import print_adapter


def make_pdf(path, texts):
    with fitz.open() as doc:
        for text in texts:
            page = doc.new_page(width=595, height=842)
            if text:
                page.insert_text((30, 60), text)
        doc.save(str(path))
    return str(path)


class PrintBundleTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory(prefix='cph-print-bundle-')
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.backend = mock.Mock()
        self.backend.choose_printer.return_value = {'printer': 'INJECTED NO DEVICE'}
        self.submitted = []
        def submit(path, selection, stop):
            with fitz.open(path) as doc:
                self.submitted.append((path, [p.get_text('text').strip() for p in doc]))
                return {'pages': doc.page_count, 'job_id': 123}
        self.backend.submit_pdf.side_effect = submit

    def test_all_files_merge_first_blank_pages_removed_order_preserved_one_job(self):
        a = make_pdf(self.root / 'a.pdf', ['A', None])
        b = make_pdf(self.root / 'b.pdf', ['B1', None, 'B2'])
        before = {p: hashlib.sha256(Path(p).read_bytes()).hexdigest() for p in (a, b)}
        phases, progress = [], []
        result = print_adapter.print_pdf_files([b, a, b], backend=self.backend,
            progress=lambda done, total: progress.append((done, total)), status=phases.append)
        self.assertEqual(result['failed'], [])
        self.assertEqual(len(result['sent']), 1)
        self.assertEqual(result['prepared'], {'source_files': [b, a], 'source_pages': 5,
            'pages': 3, 'removed_blank_pages': 2})
        self.assertEqual(self.submitted[0][1], ['B1', 'B2', 'A'])
        self.assertFalse(Path(self.submitted[0][0]).exists())
        self.assertFalse(Path(self.submitted[0][0]).parent.exists())
        self.assertEqual(progress, [(1, 2), (2, 2)])
        self.assertIn('ОДНОГО', phases[-1])
        self.backend.submit_pdf.assert_called_once()
        self.backend.close_selection.assert_called_once()
        self.assertEqual(before, {p: hashlib.sha256(Path(p).read_bytes()).hexdigest() for p in (a, b)})

    def test_corrupt_second_source_never_submits_a_partial_first_file(self):
        a = make_pdf(self.root / 'a.pdf', ['A'])
        b = self.root / 'bad.pdf'
        b.write_bytes(b'THIS IS NOT A PDF')
        result = print_adapter.print_pdf_files([a, str(b)], backend=self.backend)
        self.assertEqual(result['sent'], [])
        self.assertTrue(result['failed'])
        self.assertEqual(result['skipped'], [a, str(b)])
        self.backend.submit_pdf.assert_not_called()
        self.backend.close_selection.assert_called_once()

    def test_missing_source_never_submits_an_otherwise_valid_batch(self):
        a = make_pdf(self.root / 'a.pdf', ['A'])
        result = print_adapter.print_pdf_files([a, str(self.root / 'missing.pdf')], backend=self.backend)
        self.assertEqual(result['sent'], [])
        self.assertTrue(result['failed'])
        self.backend.submit_pdf.assert_not_called()

    def test_all_empty_pages_produce_no_print_job(self):
        a = make_pdf(self.root / 'a.pdf', [None, None])
        result = print_adapter.print_pdf_files([a], backend=self.backend)
        self.assertEqual(result['sent'], [])
        self.assertIn('нет непустых страниц', result['failed'][0]['error'])
        self.backend.submit_pdf.assert_not_called()
        self.backend.close_selection.assert_called_once()

    def test_cancel_during_preparation_stops_before_any_submission(self):
        a = make_pdf(self.root / 'a.pdf', ['A'])
        b = make_pdf(self.root / 'b.pdf', ['B'])
        stop = threading.Event()
        result = print_adapter.print_pdf_files([a, b], backend=self.backend, stop_event=stop,
            progress=lambda done, total: stop.set())
        self.assertTrue(result['cancelled'])
        self.assertEqual(result['sent'], [])
        self.assertEqual(result['failed'], [])
        self.assertEqual(result['skipped'], [a, b])
        self.backend.submit_pdf.assert_not_called()
        self.backend.close_selection.assert_called_once()

    def test_source_changed_after_copy_is_detected_before_print(self):
        a = make_pdf(self.root / 'a.pdf', ['A'])
        def changed(done, total):
            make_pdf(a, ['REPLACEMENT'])
        result = print_adapter.print_pdf_files([a], backend=self.backend, progress=changed)
        self.assertEqual(result['sent'], [])
        self.assertIn('изменился', result['failed'][0]['error'])
        self.backend.submit_pdf.assert_not_called()

    def test_printer_cancel_does_not_even_prepare_or_submit(self):
        self.backend.choose_printer.return_value = None
        with mock.patch.object(print_adapter, 'prepare_print_document', side_effect=AssertionError('not reached')):
            result = print_adapter.print_pdf_files(['not-needed.pdf'], backend=self.backend)
        self.assertTrue(result['cancelled'])
        self.backend.submit_pdf.assert_not_called()

    def test_queue_failure_cleans_private_pdf_and_owned_selection(self):
        a = make_pdf(self.root / 'a.pdf', ['A'])
        seen = []
        def failed(path, selection, stop):
            seen.append(path)
            raise RuntimeError('INJECTED QUEUE FAILURE')
        self.backend.submit_pdf.side_effect = failed
        result = print_adapter.print_pdf_files([a], backend=self.backend)
        self.assertEqual(result['sent'], [])
        self.assertIn('QUEUE FAILURE', result['failed'][0]['error'])
        self.assertFalse(Path(seen[0]).exists())
        self.backend.close_selection.assert_called_once()

    def test_password_protected_pdf_is_rejected_before_submission(self):
        a = self.root / 'locked.pdf'
        with fitz.open() as doc:
            doc.new_page().insert_text((30, 60), 'PRIVATE')
            doc.save(str(a), encryption=fitz.PDF_ENCRYPT_AES_256, owner_pw='owner', user_pw='user')
        result = print_adapter.print_pdf_files([str(a)], backend=self.backend)
        self.assertEqual(result['sent'], [])
        self.assertIn('паролем', result['failed'][0]['error'])
        self.backend.submit_pdf.assert_not_called()

    def test_confirmed_browser_only_margin_page_is_removed_but_continuation_kept(self):
        a = self.root / 'browser.pdf'
        with fitz.open() as doc:
            for _ in range(3):
                doc.new_page(width=595, height=842)
            doc[0].insert_text((30, 70), 'Drawing Name first card')
            for index in (1, 2):
                page = doc[index]
                page.draw_rect(page.rect, color=None, fill=(1, 1, 1))
                page.insert_text((25, 12), 'Page 2 of 2', fontsize=5)
                page.insert_text((180, 12), 'P10 zapusk 942 -1.0n', fontsize=5)
                page.insert_text((25, 835), '10.11.2026', fontsize=4)
                page.insert_text((180, 835), 'mhtml:file://C:/Temp/radan/setupsheet', fontsize=4)
            doc[2].insert_text((30, 70), 'LS A 480.024.00.04221 1')
            doc.save(str(a))
        result = print_adapter.print_pdf_files([str(a)], backend=self.backend)
        self.assertEqual(result['failed'], [])
        self.assertEqual(result['prepared']['pages'], 2)
        self.assertEqual(result['prepared']['removed_blank_pages'], 1)
        self.assertIn('LS A 480.024.00.04221', self.submitted[0][1][1])

    def test_sparse_vectors_and_numeric_text_are_not_deleted(self):
        a = self.root / 'sparse.pdf'
        with fitz.open() as doc:
            for _ in range(3):
                doc.new_page(width=200, height=200)
            doc[0].draw_line((10, 10), (11, 11), width=0.01, color=(0.99, 0.99, 0.99))
            doc[1].insert_text((20, 20), '42', fontsize=5)
            doc.save(str(a))
        result = print_adapter.print_pdf_files([str(a)], backend=self.backend)
        self.assertEqual(result['prepared']['pages'], 2)
        self.assertEqual(result['prepared']['removed_blank_pages'], 1)

    def test_whitelisted_footer_text_in_body_is_still_content(self):
        with fitz.open() as doc:
            page = doc.new_page(width=595, height=842)
            page.insert_text((30, 400), 'Page 2 of 2')
            self.assertFalse(pdf_editor.is_page_blank(page))

    def test_unknown_margin_text_is_never_deleted(self):
        with fitz.open() as doc:
            page = doc.new_page(width=595, height=842)
            page.insert_text((30, 12), 'Page 2 of 2', fontsize=5)
            page.insert_text((180, 12), 'IMPORTANT', fontsize=5)
            self.assertFalse(pdf_editor.is_page_blank(page))


if __name__ == '__main__':
    unittest.main()
