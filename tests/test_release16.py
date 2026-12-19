"""Cross-host state, sample validation and final deck checks."""
import json
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
import unittest

from pptx import Presentation
from test_presentation import complete, review, run_script, sample_deck, shape
from test_chapters import draft, title
from deck_structure import structural_issues


class ProjectTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.path = self.root / "sample.pptx"

    def ready(self):
        review.approve(self.root, "direction", "study")
        review.approve(self.root, "palette", "08")

    def test_keep_palette_during_direction_revisions(self):
        card = review.prompt(self.root, "direction", proposal="research", palette="9")
        review.answer(self.root, card["id"], "调整内容重点")
        review.approve(self.root, "direction", "revised")
        self.assertEqual(review.next_step(self.root), "sample")
        review.revise(self.root, "direction")
        review.approve(self.root, "direction", "revised again")
        self.assertEqual(review.history(self.root)[1]["decision"], "09")

    def test_palette_controls_and_id(self):
        review.approve(self.root, "direction", "notes")
        for choice in ("换一批", "自定义颜色", "返回上一步", "#405E7C", "沿用原稿"):
            card = review.prompt(self.root, "palette", recommend="01,02,03,04")
            review.answer(self.root, card["id"], choice)
            with self.assertRaises(ValueError):
                review.answer(self.root, card["id"], "05")
            if choice == "返回上一步":
                review.approve(self.root, "direction", "new")
            elif choice.startswith("#"):
                self.assertEqual(review.history(self.root)[1]["colors"]["main"], "405E7C")
                review.revise(self.root, "palette")
        self.assertEqual(review.history(self.root)[1]["decision"], "沿用原稿")

    def test_legacy_read_only_until_edit(self):
        state, old = self.root / review.STATE, self.root / review.PENDING
        state.write_text("[]", encoding="utf-8")
        old.write_text(json.dumps(dict(step="direction", id="q", proposal="p",
                                       questions=[dict(options=["ok"])],
                                       specified_palette=review._palette("09"))), encoding="utf-8")
        self.assertEqual(review.status(self.root)["pending"]["id"], "q")
        self.assertEqual(state.read_text(), "[]")
        review.answer(self.root, "q", "ok")
        self.assertIsNone(review.pending(self.root))
        self.assertEqual(review.next_step(self.root), "sample")
        self.assertEqual(json.loads(state.read_text())["version"], 2)

    def test_sample_required_checks(self):
        deck = sample_deck(photo=False, table=False)
        title(deck, 3).text = "結果"
        deck.slides[1]._element.set("show", "false")
        issues = " ".join(structural_issues(deck, sample=True))
        for needle in ("实景照片", "原生表格", "缺少章节编号", "页面被隐藏"):
            self.assertIn(needle, issues)
        bad = sample_deck()
        shape(bad.slides[1], "PageNumber").text = "4"
        self.assertIn("重复", " ".join(structural_issues(bad, sample=True)))

    def test_independent_media_exceptions(self):
        self.ready()
        review.save(sample_deck(photo=False), self.root, self.path.name, "sample", no_photo=True)
        review.approve(self.root, "sample", "approved", self.path)
        review.save(complete(photo=False), self.root, "ready.pptx", "final")
        self.assertIn("明确豁免", run_script("check_jp_deck", self.root / "ready.pptx"))

    def test_custom_sample_does_not_waive_final_requirements(self):
        self.ready()
        review.plan(self.root, custom_sample=True)
        deck = sample_deck(photo=False, table=False)
        review.save(deck, self.root, self.path.name, "sample")
        review.approve(self.root, "sample", "ok", self.path)
        with self.assertRaisesRegex(ValueError, "实景照片"):
            review.save(complete(photo=False, table=False), self.root, "bad.pptx", "final")

    def test_palette_and_final_sample_mismatch(self):
        self.ready()
        with self.assertRaisesRegex(ValueError, "配色"):
            review.save(sample_deck("09"), self.root, self.path.name, "sample")
        review.save(sample_deck(), self.root, self.path.name, "sample")
        review.approve(self.root, "sample", "ok", self.path)
        for change in ("title", "body", "layout"):
            deck = complete()
            if change == "title":
                title(deck, 3).text = "1. その他"
            elif change == "body":
                shape(deck.slides[2], "Body").text = "別の内容"
            else:
                shape(deck.slides[2], "Photo_Example").left += 360000
            with self.assertRaisesRegex(ValueError, "P03 与已确认样稿"):
                review.save(deck, self.root, "wrong.pptx", "final")

    def test_automatic_chapter_ranges_and_read_only_qa(self):
        review.approve(self.root, "direction", "study")
        review.approve(self.root, "palette", "01")
        review.skip(self.root, "sample", "direct")
        file = self.root / "final.pptx"
        review.save(draft(), self.root, file.name, "final", no_photo=True, no_table=True)
        state = review.status(self.root)
        self.assertEqual(state["chapter_pages"], ["3-4", "5-6", "7"])
        run_script("check_jp_deck", file)
        self.assertEqual(state, review.status(self.root))
        edited = Presentation(file)
        title(edited, 4).text = "2. 改札"
        edited.save(file)
        with self.assertRaises(subprocess.CalledProcessError) as exc:
            run_script("check_jp_deck", file, "--record")
        self.assertIn("P04 与目录页段不符", exc.exception.stdout)
        self.assertGreater(review.status(self.root)["checks"][file.name]["issues"], 0)

    def test_reusing_sample_after_reselect_restores_project(self):
        self.ready()
        review.save(sample_deck(), self.root, self.path.name, "sample")
        card = review.prompt(self.root, "sample", deck=self.path)
        review.answer(self.root, card["id"], "重新选配色")
        review.approve(self.root, "palette", "08")
        card = review.prompt(self.root, "sample", deck=self.path)
        self.assertEqual(review.for_deck(self.path)[0], self.root.resolve())
        review.answer(self.root, card["id"], card["questions"][0]["options"][0])
        run_script("check_jp_deck", self.path, "--sample", "--record")
        self.assertEqual(review.status(self.root)["checks"][self.path.name]["issues"], 0)

    def test_final_page_label_must_match_approved_sample(self):
        self.ready()
        review.save(sample_deck(), self.root, self.path.name, "sample")
        review.approve(self.root, "sample", "ok", self.path)
        deck = complete()
        shape(deck.slides[2], "PageNumber").text = "4"
        with self.assertRaisesRegex(ValueError, "P03 与已确认样稿"):
            review.save(deck, self.root, "wrong.pptx", "final")

    def test_plan_persistence(self):
        value = json.loads(run_script("review", self.root, "plan", "--requirements", "6 slides",
                                      "--pages", "3", "4", "5"))
        self.assertEqual(value["requirements"], "6 slides")
        self.assertEqual(value["next"], "direction")
        self.ready()
        bad = sample_deck()
        title(bad, 3).text = "1. 平日"
        with self.assertRaisesRegex(ValueError, "P04 与目录页段不符"):
            review.save(bad, self.root, self.path.name, "sample")
