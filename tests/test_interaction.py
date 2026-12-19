"""Test the shared host protocol with synthetic choices and real sample files."""
from pathlib import Path
from tempfile import TemporaryDirectory
import json
import unittest

from test_presentation import complete, sample_deck, review, run_script


class InteractionTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.deck = self.root / "sample.pptx"

    def cli(self, *args):
        return json.loads(run_script("review", self.root, *args))

    def prepare(self):
        review.approve(self.root, "direction", "field study")
        review.approve(self.root, "palette", "09")
        review.save(sample_deck("09"), self.root, self.deck.name, "sample")

    def test_three_cards_restart_and_save(self):
        for step, args, selection in [
            ("direction", ["--proposal", "show the field visits first"], 0),
            ("palette", ["--recommend", "08,01,09,11"], 2),
            ("sample", ["--deck", self.deck], 0),
        ]:
            if step == "sample":
                review.save(sample_deck("09"), self.root, self.deck.name, "sample")
            status = self.cli("prompt", step, *args)
            card = status["pending"]
            self.assertEqual(status["next"], step)
            self.assertEqual(self.cli("status"), status)
            self.assertEqual(len(card["questions"]), 1)
            q, = card["questions"]
            self.assertTrue(q["title"])
            # Simulate a native host delivering a label only after user input.
            self.assertTrue(all(isinstance(s, str) and s for s in q["options"]))
            with self.assertRaises(ValueError):
                review.save(complete(palette="09"), self.root, "early.pptx", "final")
            self.assertFalse((self.root / "early.pptx").exists())
            status = self.cli("answer", card["id"], q["options"][selection])
            self.assertIsNone(status["pending"])
        self.assertEqual(status["next"], "final")
        self.assertEqual(status["confirmed"][1]["colors"]["main"], "405E7C")
        review.save(complete(palette="09"), self.root, "ready.pptx", "final")
        self.assertTrue((self.root / "ready.pptx").exists())

    def test_wait_blocks_default_repeat_skip_and_early_sample(self):
        c = review.prompt(self.root, "direction", proposal="fieldwork")
        for value in ("", " ", "accepted", "timeout", "cancel", "继续"):
            with self.assertRaises(ValueError):
                review.answer(self.root, c["id"], value)
        with self.assertRaises(ValueError):
            review.prompt(self.root, "direction", proposal="new")
        with self.assertRaises(ValueError):
            review.approve(self.root, "direction", "default")
        with self.assertRaises(ValueError):
            review.skip(self.root, "direction", "recommendation")
        with self.assertRaises(ValueError):
            review.check(self.root, "sample")
        self.assertEqual(review.pending(self.root), c)
        self.assertEqual(review.history(self.root), [])

    def test_supplied_choices_and_older_state(self):
        self.prepare()
        for step in ("direction", "palette"):
            with self.assertRaises(ValueError):
                review.prompt(self.root, step)
        self.assertEqual(self.cli("status")["next"], "sample")
        card = review.prompt(self.root, "sample", deck=self.deck)
        self.assertEqual(card["step"], "sample")
        with self.assertRaises(ValueError):
            review.check(self.root, "final")

    def test_palette_specified_before_direction_survives_restart(self):
        self.cli("prompt", "direction", "--proposal", "focus on methods", "--palette", "9")
        saved = self.cli("status")
        self.assertEqual(saved["confirmed"], [])
        card = saved["pending"]
        state = self.cli("answer", card["id"], card["questions"][0]["options"][0])
        self.assertEqual(state["next"], "sample")
        self.assertEqual(state["confirmed"][1]["decision"], "09")
        self.assertEqual(state["skipped"], [])

    def test_exact_palette_code_in_text_fallback(self):
        review.approve(self.root, "direction", "fieldwork")
        req = review.prompt(self.root, "palette", recommend="08,04,09,11")
        for value in ("13", "0", "more", ""):
            with self.assertRaises(ValueError):
                review.answer(self.root, req["id"], value)
        review.answer(self.root, req["id"], "2")
        self.assertEqual(review.history(self.root)[1]["decision"], "02")
        self.assertIsNone(review.pending(self.root))

    def test_revise_invalidates_delayed_response(self):
        card = review.prompt(self.root, "direction", proposal="first")
        review.answer(self.root, card["id"], card["questions"][0]["options"][1])
        self.assertEqual(review.history(self.root), [])
        other = review.prompt(self.root, "direction", proposal="second")
        with self.assertRaises(ValueError):
            review.answer(self.root, card["id"], card["questions"][0]["options"][0])
        self.assertEqual(review.pending(self.root), other)

    def test_reselect_palette(self):
        self.prepare()
        req = review.prompt(self.root, "sample", deck=self.deck)
        review.answer(self.root, req["id"], req["questions"][0]["options"][-1])
        self.assertEqual(review.next_step(self.root), "palette")
        self.assertEqual(len(review.history(self.root)), 1)

    def test_edit_sample_requires_new_choice(self):
        self.prepare()
        req = review.prompt(self.root, "sample", deck=self.deck)
        review.answer(self.root, req["id"], req["questions"][0]["options"][2])
        self.assertEqual(review.next_step(self.root), "sample")
        with self.assertRaises(ValueError):
            review.check(self.root, "final")
        self.assertIsNone(review.pending(self.root))

    def test_changed_after_display(self):
        self.prepare()
        req = review.prompt(self.root, "sample", deck=self.deck)
        changed = sample_deck("09")
        changed.slides[2].notes_slide.notes_text_frame.text = "updated"
        changed.save(self.deck)
        with self.assertRaisesRegex(ValueError, "changed"):
            review.answer(self.root, req["id"], req["questions"][0]["options"][0])
        self.assertEqual(review.next_step(self.root), "sample")
        with self.assertRaises(ValueError):
            review.check(self.root, "final")

    def test_wrong_step_or_unavailable_materials(self):
        with self.assertRaises(ValueError):
            review.prompt(self.root, "sample", deck=self.deck)
        review.approve(self.root, "direction", "fieldwork")
        for bad in ("", "03,04", "09,9,01,02", "1,2,3,13"):
            with self.assertRaises(ValueError):
                review.prompt(self.root, "palette", recommend=bad)
        review.approve(self.root, "palette", "08")
        with self.assertRaises(ValueError):
            review.prompt(self.root, "sample")
        self.assertIsNone(review.pending(self.root))
