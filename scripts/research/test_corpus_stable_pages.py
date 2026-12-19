import importlib.util
import tempfile
import unittest
from pathlib import Path

import fitz

spec = importlib.util.spec_from_file_location('pages', Path(__file__).with_name('corpus-stable-pages.py'))
pages = importlib.util.module_from_spec(spec)
spec.loader.exec_module(pages)


class StablePagesTest(unittest.TestCase):
    def test_verifies_both_size_and_digest(self):
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / 'source'
            path.write_bytes(b'abc')
            pin = {'bytes': 3, 'sha256': pages.digest(b'abc')}
            self.assertEqual(pages.verified(path, pin), b'abc')
            with self.assertRaises(ValueError):
                pages.verified(path, dict(pin, bytes=4))
            path.write_bytes(b'abd')
            with self.assertRaises(ValueError):
                pages.verified(path, pin)

    def test_rejects_changed_dimensions_and_page_counts(self):
        with fitz.open() as doc:
            doc.new_page(width=500, height=500)
            with self.assertRaisesRegex(ValueError, 'size'):
                pages.capture(doc)
            doc.new_page(width=960, height=540)
            with self.assertRaisesRegex(ValueError, 'one visible page'):
                pages.capture(doc)

    def test_known_offset_text_change_and_omission(self):
        with fitz.open() as a, fitz.open() as b:
            first = a.new_page(width=960, height=540)
            second = b.new_page(width=960, height=540)
            first.insert_text((30, 20), 'First')
            second.insert_text((31, 20), 'First')
            first.draw_rect((40, 30, 44, 32))
            comparison = pages.compare_structure(first, second)
            self.assertTrue(comparison['spanTextFontSizeEqual'])
            self.assertEqual(comparison['maxSpanBoxDeltaPt'], 1)
            self.assertEqual(comparison['pathCounts'], [1, 0])
            self.assertIsNone(comparison['maxPathBoxDeltaPt'])
            second.insert_text((31, 40), 'Extra')
            changed = pages.compare_structure(first, second)
            self.assertFalse(changed['textEqual'])
            self.assertFalse(changed['spanTextFontSizeEqual'])
            self.assertIsNone(changed['maxSpanBoxDeltaPt'])


if __name__ == '__main__':
    unittest.main()
