"""Exercise real save/reload boundaries without depending on an Office installation."""
from io import BytesIO
import unittest
from test_presentation import complete, jp, shape
from chapters import chapter_title, page_plan
from deck_structure import structural_issues
from pptx import Presentation


def draft():
    deck = jp.init_presentation()
    pal = jp.get_palette("01")
    jp.add_cover(deck, ["駅の調査"], ["地域研究"], pal, "発表を始めます。")
    jp.add_agenda(deck, ["調査", "比較", "考察"], pal, "三つの点をお話しします。", pages=["3–4", "5-6", "7"])
    for n, title in enumerate(("駅前", "改札", "平日", "休日", "歩く速さ", "まとめ", "引用文献"), 3):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        jp.add_header(slide, title, n, pal)
        jp.add_textbox(slide, 4, 8.5, 26, 2, [{"runs": [("調査の結果", 24)]}])
        jp.add_notes(slide, "結果を説明します。")
    return deck


def title(deck, page):
    return shape(deck.slides[page-1], "SlideTitle")


def check(deck, pages=None):
    return " ".join(structural_issues(deck, no_table=True, no_photo=True, chapter_pages=pages))


class ChapterTests(unittest.TestCase):
    def test_auto_and_unlisted_summary(self):
        deck = draft()
        self.assertEqual([title(deck, n).text for n in range(3, 10)],
                         ["1. 駅前", "1. 改札", "2. 平日", "2. 休日", "3. 歩く速さ", "まとめ", "引用文献"])
        self.assertEqual(check(deck), "")
        title(deck, 8).text = "3. まとめ"
        self.assertIn("P08", check(deck))

    def test_all_missing(self):
        deck = draft()
        for n in range(3, 8):
            title(deck, n).text = "例"
        self.assertEqual(check(deck).count("缺少章节编号"), 5)

    def test_one_missing(self):
        deck = draft()
        title(deck, 6).text = "休日"
        self.assertIn("P06 缺少章节编号", check(deck))

    def test_jump(self):
        deck = draft()
        title(deck, 5).text = "3. 平日"
        self.assertIn("P05 章节编号跳号", check(deck))

    def test_reverse(self):
        deck = draft()
        title(deck, 6).text = "1. 休日"
        self.assertIn("P06 章节编号倒退", check(deck))

    def test_boundary_after_reload(self):
        deck = draft()
        title(deck, 4).text = "2. 改札"
        self.assertIn("P04 与目录页段不符", check(deck))
        stream = BytesIO()
        deck.save(stream)
        self.assertIn("P04 与目录页段不符", check(Presentation(stream), ["3-4", "5-6", "7"]))

    def test_mixed_prefixes(self):
        deck = draft()
        for prefix in ("01. ", "１．", "1、", "第1章 ", "1. 1. ", "1."):
            title(deck, 4).text = prefix + "改札"
            self.assertIn("P04 章节编号格式错误", check(deck))

    def test_listed_summary(self):
        deck = complete()
        self.assertEqual(check(deck), "")
        title(deck, 5).text = "まとめ"
        self.assertIn("P05 缺少章节编号", check(deck))

    def test_wrong_agenda(self):
        deck = draft()
        shape(deck.slides[1], "AgendaNumber_2").text = "03"
        self.assertIn("P02 目录章节编号", check(deck))

    def test_invalid_plans(self):
        for pages in (["3", "4", "6"], ["3-5", "5", "6"], ["3-2", "3", "4"], ["2", "3", "4"]):
            with self.assertRaises(ValueError):
                page_plan(pages)

    def test_idempotent_and_numeric_content(self):
        self.assertEqual(chapter_title("1. 3.5点の差", 1), "1. 3.5点の差")
        self.assertEqual(chapter_title("2026年の調査", 1), "1. 2026年の調査")
        self.assertEqual(chapter_title("2026 年の調査", 1), "1. 2026 年の調査")
        for bad in ("2. 観察", "1. 1. 観察"):
            with self.assertRaises(ValueError):
                chapter_title(bad, 1)
