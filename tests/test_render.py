"""Regression tests for Word glyphs and PowerPoint table bounds."""
from io import BytesIO
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from pptx import Presentation
from pptx.util import Inches
from PIL import Image

from plugin.render import crops, formula_regions, merged_tables, pdfium, shape_parts, word_charbox


class FormulaTest(unittest.TestCase):
    def test_single_crop_uses_geometry_without_a_manifest(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            Image.new("RGB", (200, 200), "white").save(folder / "2.png")
            target = dict(page=2, rect=[5000, 5000, 500, 500])
            crops(folder, folder, target)
            with Image.open(folder / "1.png") as crop:
                self.assertEqual(crop.size, (42, 42))
            crops(folder, folder, dict(target, parentRect=[2500, 2500, 5000, 5000]))
            with Image.open(folder / "1.png") as crop:
                self.assertEqual(crop.size, (132, 132))
                self.assertEqual(crop.getpixel((63, 63)), (20, 125, 245))
            self.assertFalse((folder / "review.json").exists())

    def test_formula_crop_highlights_only_target_and_keeps_preview_clean(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp)
            Image.new("RGB", (200, 200), "white").save(folder / "1.png")
            note = dict(page=1, kind="formula", rect=[5000, 5000, 500, 500],
                        parentRect=[2500, 2500, 5000, 5000], screenshot="2.png")
            (folder / "review.json").write_text(json.dumps(dict(notes=[note])), "utf-8")
            crops(folder, folder)
            with Image.open(folder / "2.png") as crop:
                self.assertEqual(crop.size, (132, 132))
                self.assertEqual(crop.getpixel((63, 63)), (20, 125, 245))
                self.assertEqual(crop.getpixel((66, 66)), (255, 255, 255))
            with Image.open(folder / "1.png") as original:
                self.assertEqual(original.getpixel((97, 97)), (255, 255, 255))

    def test_script_and_denominator_share_a_crop_but_not_a_hit_box(self):
        glyphs = [(180, 172, 192, 182), (193, 165, 200, 175),
                  (209, 201, 220, 211), (470, 181, 480, 192)]
        first, second = formula_regions(glyphs, 960, 540)
        self.assertEqual(len(first['symbols']), 3)
        self.assertEqual(len(second['symbols']), 1)
        self.assertEqual(first['symbols'][2][1], round(201/540, 6))
        self.assertGreater(first['rect'][3], 46/540)


class WordCharboxTest(unittest.TestCase):
    def setUp(self):
        self.text = Mock()
        self.text.get_charbox.return_value = (306.4, 532.2, 311.7, 539.7)
        self.loose = (306, 504.9, 312.1, 566.6)

    @staticmethod
    def matrix(text, index, result):
        result.a = result.d = 0.05
        result.f = 532.15
        return True

    def test_table_digit_does_not_cover_fraction(self):
        with patch.object(pdfium.raw, 'FPDFText_GetMatrix', self.matrix), \
             patch.object(pdfium.raw, 'FPDFText_GetFontSize', return_value=221):
            left, bottom, right, top = word_charbox(self.text, 500, self.loose)
        self.assertEqual((left, right), (306, 312.1))
        self.assertGreater(bottom, 527.9)
        self.assertLessEqual(bottom, 532.2)
        self.assertGreaterEqual(top, 539.7)
        self.assertLess(top - bottom, 13)

    def test_normal_narrow_glyph_and_unknown_transform_are_unchanged(self):
        normal = (306, 530, 309, 544)
        with patch.object(pdfium.raw, 'FPDFText_GetMatrix', self.matrix), \
             patch.object(pdfium.raw, 'FPDFText_GetFontSize', return_value=221):
            self.assertEqual(word_charbox(self.text, 1, normal), normal)
        with patch.object(pdfium.raw, 'FPDFText_GetMatrix', return_value=False):
            self.assertEqual(word_charbox(self.text, 1, self.loose), self.loose)
        self.text.get_charbox.assert_not_called()


class MergedTableTest(unittest.TestCase):
    def test_spans_follow_slide_and_shape_ids_with_unequal_cells(self):
        deck = Presentation()
        first = deck.slides.add_slide(deck.slide_layouts[6])
        second = deck.slides.add_slide(deck.slide_layouts[6])
        for slide in (first, second):
            frame = slide.shapes.add_table(3, 3, 0, 0, Inches(4), Inches(4))
        table = frame.table
        table.cell(0, 0).merge(table.cell(0, 1))
        table.cell(1, 0).merge(table.cell(2, 0))
        table.cell(1, 1).merge(table.cell(2, 2))
        data = BytesIO()
        deck.save(data)
        slides = merged_tables(data)
        self.assertNotIn(first.slide_id, slides)
        geometry = SimpleNamespace(
            Columns=[SimpleNamespace(Width=w) for w in (10, 20, 70)],
            Rows=[SimpleNamespace(Height=h) for h in (20, 30, 50)],
        )
        shape = SimpleNamespace(Type=19, Id=frame.shape_id, HasTable=True,
                                Table=geometry, Rotation=0, Left=0, Top=0)
        parts = list(shape_parts(shape, 100, 100, slides[second.slide_id]))
        self.assertEqual(parts, [[0, 0, .3, .2], [.3, 0, .7, .2],
                                 [0, .2, .1, .8], [.1, .2, .9, .8]])
        self.assertEqual(len(list(shape_parts(shape, 100, 100, {}))), 9)

    def test_unreadable_table_metadata_falls_back_to_grid(self):
        self.assertEqual(merged_tables(BytesIO(b'invalid')), {})
