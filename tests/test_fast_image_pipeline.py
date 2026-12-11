"""Fast rendering regression tests: cache, dimensions, full page and detail crops."""
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
import pdf_engine as engine
import pymupdf
from PIL import Image, JpegImagePlugin


class FastImageTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.pdf = self.root / 'doc.pdf'
        doc = pymupdf.open()
        p = doc.new_page(width=612, height=792)
        p.insert_text((36, 42), 'So ky hieu 123/QD-UBND', fontsize=10)
        p.insert_text((370, 65), '2026 11 24', fontsize=7)
        doc.save(self.pdf)
        doc.close()
        self.scratch = self.root / 'scratch'

    def tearDown(self):
        self.tmp.cleanup()

    def test_fast_preview_jpeg_and_cache(self):
        rendered = engine.render_pages(self.pdf, self.scratch, '1', 150, 'full', 85)
        self.assertEqual(len(rendered), 1)
        p = rendered[0]
        self.assertIn('150dpi_q85', p.name)
        first = p.read_bytes()
        self.assertTrue(first.startswith(b'\xff\xd8\xff'))
        with Image.open(p) as im:
            self.assertEqual(im.format, 'JPEG')
            self.assertEqual(JpegImagePlugin.get_sampling(im), 2)
            self.assertGreater(im.width, 1100)
        # The existing image must be reused even if altered: --force controls overwrite.
        p.write_bytes(b'cached-preview')
        self.assertEqual(engine.render_pages(self.pdf, self.scratch, '1', 150, 'full', 85), [p])
        self.assertEqual(p.read_bytes(), b'cached-preview')
        engine.render_pages(self.pdf, self.scratch, '1', 150, 'full', 85, force=True)
        self.assertEqual(p.read_bytes(), first)

    def test_detail_crop_not_reduced_to_fast_dpi(self):
        crop = engine.render_pages(self.pdf, self.scratch, '1', 280, 'top-right', 92)
        self.assertEqual(len(crop), 1)
        with Image.open(crop[0]) as im:
            self.assertEqual(im.format, 'JPEG')
            self.assertEqual(JpegImagePlugin.get_sampling(im), 0)
            self.assertTrue(0 < im.width < 612 / 72 * 280)

    def test_parser_fast_defaults_and_quality_override(self):
        parser = engine.make_parser()
        p = parser.parse_args(['prepare', 'input/a.pdf', '--pages', '1'])
        self.assertEqual((p.dpi, p.quality), (150, 85))
        p = parser.parse_args(['crop', 'input/a.pdf', '--region', 'header', '--pages', '1'])
        self.assertEqual((p.dpi, p.quality), (280, 92))
        p = parser.parse_args(['advance', 'input/a.pdf', '--type', 'tu-phap'])
        self.assertEqual((p.workers, p.type), (8, 'tu-phap'))


if __name__ == '__main__':
    unittest.main()
