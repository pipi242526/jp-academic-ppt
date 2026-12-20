"""Maintenance regressions. All inputs are synthetic."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
import json
import subprocess
import unittest

from PIL import Image
from pptx import Presentation

from test_presentation import complete, sample_deck, review, jp, run_script, shape
from chart_metrics import bar_geometry, widest_label
import prepare_photos as photos


class MaintenanceTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.src, self.out = self.root / "in", self.root / "out"
        self.src.mkdir()
        self.jpg = self.src / "field.jpg"
        Image.new("RGB", (300, 200), "blue").save(self.jpg)
        self.labels = ["調査の目的", "時間帯による違い", "まとめ"]

    def test_source_alias_and_sheet_safety(self):
        original = self.jpg.read_bytes()
        with self.assertRaises(ValueError):
            photos.prepare_directory(self.src, self.src / ".." / "in")
        with self.assertRaises(FileExistsError):
            photos.prepare_directory(self.src, self.out, sheet_path=self.jpg)
        with self.assertRaises(FileExistsError):
            photos.decode_heic_to_jpg(self.src / "other.heic", self.jpg)
        self.assertEqual(self.jpg.read_bytes(), original)

    def test_same_stem_and_repeated_import(self):
        Image.new("RGB", (101, 120), "red").save(self.src / "field.png")
        first = photos.prepare_directory(self.src, self.out, sheet_path=self.out / "sheet.png")
        second = photos.prepare_directory(self.src, self.out)
        self.assertEqual(len({x["output"] for x in first + second}), 4)
        for item in first + second:
            with Image.open(item["output"]) as image:
                self.assertEqual(image.size, (item["width"], item["height"]))

    def test_failed_heic_decoder_cannot_touch_existing_jpeg(self):
        (self.src / "field.heic").touch()
        self.out.mkdir()
        existing = self.out / "field.jpg"
        existing.write_bytes(b"preserve me")

        def fail(src, dst):
            dst.write_bytes(b"truncated")
            raise RuntimeError("decode")

        with patch.object(photos, "decode_heic_to_jpg", fail):
            with self.assertRaisesRegex(RuntimeError, "decode"):
                photos.prepare_directory(self.src, self.out)
        self.assertEqual(existing.read_bytes(), b"preserve me")

    def prepare(self, deck):
        review.approve(self.root, "direction", "field")
        review.approve(self.root, "palette", "08")
        review.save(deck, self.root, "preview.pptx", "sample")
        review.approve(self.root, "sample", "yes", self.root / "preview.pptx")

    def test_directory_plan_by_cli_and_reopen(self):
        result = run_script("review", self.root, "plan", "--pages", "3", "4", "5",
                            "--agenda", *self.labels)
        self.assertEqual(json.loads(result)["agenda"], self.labels)
        self.prepare(sample_deck())
        edited = complete()
        shape(edited.slides[1], "AgendaItem_1").text = "別の題名"
        with self.assertRaisesRegex(ValueError, "P02 目录标题"):
            review.save(edited, self.root, "wrong.pptx", "final")
        self.assertFalse((self.root / "wrong.pptx").exists())
        review.save(complete(), self.root, "final.pptx", "final")
        edited.save(self.root / "final.pptx")
        with self.assertRaises(subprocess.CalledProcessError) as failure:
            run_script("check_jp_deck", self.root / "final.pptx")
        self.assertIn("目录标题或顺序", failure.exception.stdout)

    def test_old_project_learns_titles_on_first_save(self):
        self.prepare(sample_deck())
        review.save(complete(), self.root, "v1.pptx", "final")
        self.assertEqual(review.status(self.root)["saved_agenda"], self.labels)
        deck = complete()
        shape(deck.slides[1], "AgendaItem_2").text = "別の章"
        with self.assertRaisesRegex(ValueError, "目录标题"):
            review.save(deck, self.root, "v2.pptx", "final")

    def test_renamed_selected_agenda(self):
        deck = complete()
        for i in [5, 4, 3]:
            del deck.slides._sldIdLst[i]
        review.plan(self.root, agenda=self.labels, custom_sample=True)
        review.approve(self.root, "direction", "field")
        review.approve(self.root, "palette", "08")
        shape(deck.slides[1], "AgendaItem_1").text = "新しい題名"
        with self.assertRaisesRegex(ValueError, "目录标题"):
            review.save(deck, self.root, "preview.pptx", "sample")

    def test_visual_revision_preserves_outline(self):
        review.plan(self.root, agenda=self.labels, pages=["3", "4", "5"])
        card = review.prompt(self.root, "direction", proposal="field", palette="08")
        review.answer(self.root, card["id"], "调整视觉风格")
        review.approve(self.root, "direction", "new style")
        state = review.status(self.root)
        self.assertEqual(state["next"], "sample")
        self.assertEqual(state["agenda"], self.labels)
        self.assertEqual(state["chapter_pages"], ["3", "4", "5"])

    def test_inconsistent_plan_is_atomic(self):
        review.plan(self.root, agenda=self.labels, pages=["3", "4", "5"])
        state = review.status(self.root)
        for labels in (["a", "b", "b"], ["a", "b", "c", "d"], ["a", "", "b"]):
            with self.assertRaises(ValueError):
                review.plan(self.root, agenda=labels)
        self.assertEqual(review.status(self.root), state)

    def test_caption_is_content_credit_is_metadata(self):
        def insert(deck, index, caption, credit):
            jp.add_photo(deck.slides[index], self.jpg, 2, 3, 6, 5, "Site", credit,
                         jp.get_palette("08"), caption=caption)
            return deck

        self.prepare(insert(sample_deck(), 1, "図1 北口", "Author A"))
        bad = insert(complete(), 2, "図1 南口", "Author A")
        with self.assertRaisesRegex(ValueError, "P03 与已确认样稿"):
            review.save(bad, self.root, "wrong.pptx", "final")
        valid = insert(complete(), 2, "図1 北口", "Author B")
        review.save(valid, self.root, "ready.pptx", "final")
        slide = Presentation(self.root / "ready.pptx").slides[2]
        cap, credit = shape(slide, "PhotoCaption_Site"), shape(slide, "PhotoCredit_Site")
        self.assertEqual(cap.text, "図1 北口")
        self.assertEqual(credit.text, "Author B")
        self.assertLessEqual(cap.top + cap.height, credit.top)

    def test_shared_chart_measurements(self):
        from types import SimpleNamespace
        slot, bar, space = bar_geometry(20, 4, 2, 65, -22)
        self.assertAlmostEqual(slot, 4.3)
        self.assertAlmostEqual(bar, slot / 2.87)
        self.assertAlmostEqual(space, bar * .22)
        self.assertEqual(widest_label([SimpleNamespace(values=[None, 2.5, 12.5])], '0.0"%"'), "12.5%")
