"""Independent input patterns for editorial and cross-host checks."""
from tempfile import TemporaryDirectory
from pathlib import Path
import unittest

from test_presentation import complete, demo, jp, qa, review, run_script, sampler, shape
from deck_structure import structural_issues, spoken_text
from PIL import Image


class ReleaseTests(unittest.TestCase):
    def test_readability(self):
        for p in sampler.CATALOG.values():
            self.assertGreaterEqual(sampler.contrast(p["ink"], p["bg"]), 7)
            for fg in ("ink", "main", "sub", "accent"):
                for bg in ("bg", "tint"):
                    self.assertGreaterEqual(sampler.contrast(p[fg], p[bg]), 4.5)
        self.assertEqual(sampler.contrast("000000", "ffffff"), 21)

    def test_snapshot_and_retired_ids(self):
        with TemporaryDirectory() as tmp:
            review.approve(tmp, "direction", "field report")
            for value in range(13, 19):
                with self.assertRaises(ValueError):
                    review.approve(tmp, "palette", str(value))
                with self.assertRaises(ValueError):
                    sampler.selection(str(value))
            review.approve(tmp, "palette", "12")
            self.assertEqual(review.history(tmp)[-1]["colors"], sampler.CATALOG["12"])

    def test_optional_photo_crop_and_alt(self):
        deck = demo(1)
        with TemporaryDirectory() as tmp:
            img = Path(tmp) / "wide.png"
            Image.new("RGB", (400, 100)).save(img)
            pic = jp.add_photo(deck.slides[0], img, 1, 2, 5, 6, "Example", "credit",
                               jp.get_palette(7), mode="cover", alt="A detail")
            self.assertGreater(pic.crop_left, 0)
            self.assertEqual(pic._element.nvPicPr.cNvPr.get("descr"), "A detail")

    def test_nonconsecutive_short_pages(self):
        deck = demo(11)
        for i in (3, 5, 7):
            jp.add_three_line_table(deck.slides[i], 1, 4, 20, [["日"], ["月"]], [20],
                                    [1, 1], jp.get_palette(1))
        result = list(qa.editorial_review(deck))
        self.assertTrue(any("P03 P05 P07 P09" in m for m in result))
        self.assertTrue(any("讲稿" in m for m in result))
        self.assertEqual(list(qa.editorial_review(complete())), [result[0].split(" P06")[0]])

    def test_agenda_chapter_overflow(self):
        deck = complete()
        shape(deck.slides[-2], "SlideTitle").text = "４． まとめ"
        self.assertTrue(any("章节编号" in msg for msg in structural_issues(deck)))

    def test_timing_uses_spoken_content(self):
        deck = complete()
        jp.add_notes(deck.slides[-1], "以上です。\n── 使用写真元ページ ──\n" + "x" * 3000)
        self.assertEqual(spoken_text(deck.slides[-1]), "以上です。")
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "test.pptx"
            deck.save(path)
            self.assertIn("明显短于计划", run_script("check_jp_deck", path, "--minutes", "8"))

    def test_date_agenda_not_a_numbering_prefix(self):
        deck = complete()
        for n in (1, 2):
            shape(deck.slides[1], f"AgendaItem_{n}").text = f"{2023+n}年の調査"
        self.assertEqual(structural_issues(deck), [])

    def test_hidden_notes_and_japanese_redirect(self):
        import os, subprocess, sys
        from test_presentation import SCRIPTS
        deck = complete()
        hidden = deck.slides[2]
        hidden._element.set("show", "0")
        jp.add_notes(hidden, "長い" * 1500)
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "test.pptx"
            deck.save(path)
            result = subprocess.run(
                [sys.executable, SCRIPTS / "check_jp_deck.py", path, "--no-photo", "--minutes", "8"],
                capture_output=True, env=dict(os.environ, PYTHONIOENCODING="cp932")
            )
            self.assertEqual(result.returncode, 1)
            self.assertIn("P03 页面被隐藏", result.stdout.decode("utf-8"))
            self.assertIn("明显短于计划", result.stdout.decode("utf-8"))

    def test_color_frequency_and_numeric_table(self):
        deck = jp.init_presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        for color in ["782D47", "156270", "156270"]:
            jp.add_rect(slide, 1, 2, 3, 4, fill=color)
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "source.pptx"
            deck.save(path)
            self.assertEqual(sampler.pptx_colors(path)[0], "156270")
        table = jp.add_three_line_table(slide, 1, 6, 18, [["朝", "人数"], ["駅", "20"]],
                                        [9,9], [2,2], jp.get_palette(7), numeric_columns=(1,))
        self.assertEqual(table.table.cell(1, 1).text_frame.paragraphs[0].alignment, jp.PP_ALIGN.RIGHT)

    def test_mobile_photo_orientation(self):
        deck = demo(1)
        with TemporaryDirectory() as tmp:
            file = Path(tmp) / "image.jpg"
            im = Image.new("RGB", (400, 200))
            exif = im.getexif()
            exif[274] = 6
            im.save(file, exif=exif)
            pic = jp.picture_fit(deck.slides[0], str(file), 2, 2, 8, 8)
            self.assertAlmostEqual(pic.width / pic.height, .5)

    def test_non_column_chart_is_never_previewed_as_column(self):
        from pptx.chart.data import CategoryChartData
        from pptx.enum.chart import XL_CHART_TYPE
        from pptx.util import Cm
        deck = demo(2)
        data = CategoryChartData()
        data.categories = ["A", "B"]
        data.add_series("Count", (100, 150))
        for slide, kind in zip(deck.slides, [XL_CHART_TYPE.LINE, XL_CHART_TYPE.PIE]):
            slide.shapes.add_chart(kind, Cm(2), Cm(5), Cm(20), Cm(10), data)
        with TemporaryDirectory() as tmp:
            path = Path(tmp) / "chart.pptx"
            deck.save(path)
            log = run_script("render_pptx_pil", path, Path(tmp)/"pics", Path(tmp)/"all.png")
            self.assertEqual(log.count("CHART_NATIVE_PREVIEW_REQUIRED"), 2)
