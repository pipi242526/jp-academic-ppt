"""Synthetic round-trips for portable presentation checks."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Cm

from test_presentation import complete, sample_deck, review, shape
from deck_structure import structural_issues, sample_signature
import runtime


def with_chart(deck, page, labels=("朝", "夕"), name="人数", values=(23, 12)):
    data = CategoryChartData()
    data.categories = labels
    data.add_series(name, values)
    deck.slides[page-1].shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(2), Cm(3), Cm(10), Cm(5), data)
    return deck


class MaintenanceTests(TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)

    def test_chart_meaning_survives_roundtrip(self):
        review.approve(self.root, "direction", "調査")
        review.approve(self.root, "palette", "08")
        review.save(with_chart(sample_deck(), 2), self.root, "s.pptx", "sample")
        review.approve(self.root, "sample", "確認", self.root / "s.pptx")
        review.save(with_chart(complete(), 3), self.root, "valid.pptx", "final")
        for change in (dict(labels=("夕", "朝")), dict(name="割合"), dict(values=(12, 23))):
            with self.subTest(change=change), self.assertRaisesRegex(ValueError, "P03 与已确认样稿"):
                review.save(with_chart(complete(), 3, **change), self.root, "wrong.pptx", "final")

    def test_renamed_agenda_and_footer(self):
        deck = complete()
        slide = deck.slides[1]
        num = shape(slide, "AgendaNumber_2")
        for s in slide.shapes:
            if s.name.startswith(("Agenda", "PageNumber")):
                s.name = "Text Box"
        self.assertEqual(structural_issues(deck), [])
        for value in ("", "03", "2"):
            num.text = value
            self.assertIn("目录章节编号", " ".join(structural_issues(deck)))

    def test_renaming_approved_footer_preserves_sample(self):
        deck = complete()
        shape(deck.slides[2], "PageNumber").name = "Other host"
        self.assertEqual(structural_issues(deck, approved=sample_signature(sample_deck())), [])

    def test_inline_agenda(self):
        deck = complete()
        slide = deck.slides[1]
        for i in range(1, 4):
            number = shape(slide, f"AgendaNumber_{i}")
            item = shape(slide, f"AgendaItem_{i}")
            item.text = number.text + " " + item.text
            number.text = ""
        self.assertEqual(structural_issues(deck), [])

    def test_final_footer_and_cover(self):
        deck = complete()
        self.assertEqual(structural_issues(deck), [])
        for page in (2, 3, 5, 6):
            footer = shape(deck.slides[page-1], "PageNumber")
            for text in ("", "99", str(page-1)):
                footer.text = text
                self.assertIn(f"P{page:02} 页码", " ".join(structural_issues(deck)))
            footer.text = str(page)
        self.assertEqual(structural_issues(sample_deck(), sample=True), [])

    def test_palette_position_vs_code(self):
        review.approve(self.root, "direction", "test")
        for reply, code in (("第二个", "04"), ("第2个", "04"), ("第二套", "04"), ("2", "02")):
            card = review.prompt(self.root, "palette", recommend="08,04,09,11")
            with self.assertRaises(ValueError):
                review.answer(self.root, card["id"], "第五个")
            review.answer(self.root, card["id"], reply)
            self.assertEqual(review.history(self.root)[1]["decision"], code)
            review.revise(self.root, "palette")

    def test_runtime_fallback(self):
        with patch.object(runtime.shutil, "which", side_effect=lambda name: name), \
                patch.object(runtime.subprocess, "run") as run:
            run.return_value.returncode = 1
            self.assertIsNone(runtime.detect())
            self.assertIn("--offline", run.call_args.args[0])
            run.return_value.returncode = 0
            self.assertEqual(runtime.detect(), [runtime.sys.executable])
