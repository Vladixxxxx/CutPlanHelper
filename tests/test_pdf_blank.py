"""Conservative PDF blank-page checks using only synthetic in-memory/temp PDFs."""
import os
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest import mock

APP_ROOT = Path(__file__).resolve().parents[1]
if str(APP_ROOT) not in sys.path:
    sys.path.insert(0, str(APP_ROOT))

import fitz
import pdf_editor


def black_pixmap():
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 4, 4), False)
    pix.clear_with(0)
    return pix


class PdfBlankSafetyTests(unittest.TestCase):
    def setUp(self):
        self.doc = fitz.open()
        self.addCleanup(self.doc.close)
        self.page = self.doc.new_page(width=200, height=200)

    def test_truly_white_empty_page_is_blank(self):
        self.assertTrue(pdf_editor.is_page_blank(self.page))

    def test_one_thin_vector_line_is_not_blank(self):
        self.page.draw_line(fitz.Point(10, 10), fitz.Point(190, 190), width=0.1)
        self.assertFalse(pdf_editor.is_page_blank(self.page))

    def test_filled_vector_shape_is_not_blank(self):
        self.page.draw_rect(fitz.Rect(20, 20, 180, 180), fill=(0, 0, 0))
        self.assertFalse(pdf_editor.is_page_blank(self.page))

    def test_sparse_text_is_not_blank(self):
        self.page.insert_text(fitz.Point(20, 20), 'IMPORTANT', fontsize=8)
        self.assertFalse(pdf_editor.is_page_blank(self.page))

    def test_numeric_text_is_not_discarded_as_footer(self):
        self.page.insert_text(fitz.Point(20, 20), '1', fontsize=8)
        self.assertFalse(pdf_editor.is_page_blank(self.page))

    def test_image_only_page_is_not_blank(self):
        self.page.insert_image(fitz.Rect(20, 20, 180, 180), pixmap=black_pixmap())
        self.assertFalse(pdf_editor.is_page_blank(self.page))

    def test_annotation_is_not_blank(self):
        annot = self.page.add_rect_annot(fitz.Rect(20, 20, 180, 180))
        annot.update()
        self.assertFalse(pdf_editor.is_page_blank(self.page))

    def test_extraction_failure_keeps_page(self):
        page = mock.Mock()
        page.get_images.return_value = []
        page.get_drawings.side_effect = RuntimeError('synthetic extraction error')
        with self.assertLogs(level='WARNING'):
            self.assertFalse(pdf_editor.is_page_blank(page))
        page.get_pixmap.assert_not_called()

    def test_render_failure_keeps_page(self):
        page = mock.Mock()
        page.get_images.return_value = []
        page.get_drawings.return_value = []
        page.get_text.return_value = ''
        page.first_annot = None
        page.get_pixmap.side_effect = RuntimeError('synthetic render error')
        with self.assertLogs(level='WARNING'):
            self.assertFalse(pdf_editor.is_page_blank(page))

    def test_raster_fallback_rejects_even_a_faint_mark(self):
        page = mock.Mock()
        page.get_images.return_value = []
        page.get_drawings.return_value = []
        page.get_text.return_value = ''
        page.first_annot = None
        page.get_pixmap.return_value = types.SimpleNamespace(
            width=2, height=1, samples=bytes([255, 254]))
        self.assertFalse(pdf_editor.is_page_blank(page, pixel_threshold=200))

    def test_empty_raster_is_not_evidence_of_blankness(self):
        page = mock.Mock()
        page.get_images.return_value = []
        page.get_drawings.return_value = []
        page.get_text.return_value = ''
        page.first_annot = None
        page.get_pixmap.return_value = types.SimpleNamespace(
            width=0, height=0, samples=b'')
        self.assertFalse(pdf_editor.is_page_blank(page))

    def test_overlay_keeps_content_pages_and_removes_only_empty_page(self):
        with tempfile.TemporaryDirectory(prefix='cph-pdf-test-') as temp:
            source = os.path.join(temp, 'source.pdf')
            target = os.path.join(temp, 'result.pdf')
            with fitz.open() as doc:
                for _ in range(5):
                    doc.new_page(width=200, height=200)
                doc[0].insert_text(fitz.Point(20, 20), 'FIRST')
                doc[1].draw_line(fitz.Point(10, 10), fitz.Point(190, 190))
                doc[2].insert_text(fitz.Point(20, 20), 'Quantity 10')
                doc[3].insert_image(fitz.Rect(20, 20, 180, 180),
                                    pixmap=black_pixmap())
                doc.save(source)
            before = Path(source).read_bytes()

            # Restrict this test to MuPDF's built-in fonts. The production
            # fallback must not read the machine's Windows Fonts directory.
            original_insert_font = fitz.Page.insert_font

            def builtin_font_only(page, *args, **kwargs):
                if kwargs.get('fontfile'):
                    raise RuntimeError('external fonts disabled in test')
                return original_insert_font(page, *args, **kwargs)

            with mock.patch.object(fitz.Page, 'insert_font', new=builtin_font_only):
                success, msg = pdf_editor.overlay_parameters_on_pdf(
                    source, target, {'num_sheets': '1', 'suffix': 'sheet'}, [],
                    font_path=None, remove_blank=True)
            self.assertTrue(success, msg)
            self.assertEqual(Path(source).read_bytes(), before)
            with fitz.open(target) as result:
                self.assertEqual(result.page_count, 4)
                self.assertTrue(result[1].get_drawings())
                self.assertIn('Quantity 10', result[2].get_text())
                self.assertTrue(result[3].get_images(full=True))


if __name__ == '__main__':
    unittest.main()
