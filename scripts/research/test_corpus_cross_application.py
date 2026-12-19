import json
import runpy
import tempfile
import unittest
from pathlib import Path

import fitz

audit = runpy.run_path(str(Path(__file__).with_name('corpus-cross-application.py')))


class CrossApplicationTests(unittest.TestCase):
    def test_actual_powerpoint_sources_and_saves_match_records(self):
        cases = list(audit['inputs']())
        self.assertEqual(len(cases), 14)
        self.assertEqual(len({p.stem for _, _, p in cases}), 14)

    def test_only_normal_slide_geometry_is_scaled(self):
        with fitz.open() as doc:
            page = doc.new_page(width=960, height=540)
            pix = audit['raster'](page)
            self.assertEqual((pix.width, pix.height), (1227, 690))
            page.set_rotation(180)
            with self.assertRaisesRegex(ValueError, 'geometry'):
                audit['raster'](page)
            with self.assertRaisesRegex(ValueError, 'geometry'):
                audit['raster'](doc.new_page(width=720, height=540))

    def test_repeat_checks_pixels_and_text_even_when_pdf_hashes_change(self):
        with tempfile.TemporaryDirectory() as scratch:
            before, after = [Path(scratch) / name for name in ('before', 'after')]
            for directory in (before, after):
                directory.mkdir()
                image = directory / 'text-first.png'
                image.write_bytes(b'sample')
                page = {'fixture': 'text', 'step': 'first', 'text': ['sample'],
                        'pdfSha256': directory.name, 'pngSha256': audit['render'].sha(image)}
                (directory / 'manifest.json').write_text(json.dumps({'pages': [page]}))
            audit['verify_repeat'](after, before)
            page['text'] = []
            (after / 'manifest.json').write_text(json.dumps({'pages': [page]}))
            with self.assertRaisesRegex(ValueError, 'differs'):
                audit['verify_repeat'](after, before)
            (after / 'text-first.png').write_bytes(b'altered')
            with self.assertRaisesRegex(ValueError, 'hash mismatch'):
                audit['verify_repeat'](after, before)


if __name__ == '__main__':
    unittest.main()
