"""Cross-platform release checks with synthetic decks and a deterministic slideshow."""
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from PIL import Image
from test_presentation import demo, jp
import slideshow
from style_review import profile


class Driver:
    pixels = True
    closed = False

    def __init__(self, pages=(1, 1, 2), colors=("white", "black", "white")):
        self.pages = iter(pages)
        self.colors = iter(colors)

    def start(self, copy):
        self.copy = copy
        return self.advance()

    def advance(self):
        return next(self.pages)

    def capture(self, dest, aspect):
        return Image.new("RGB", (320, 180), next(self.colors))

    def close(self):
        self.closed = True


class ReleaseTests(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.deck = self.root / "example.pptx"
        self.out = self.root / "play"
        self.prs = demo(2)
        s = self.prs.slides[0]
        jp.add_click_animation(s, s.shapes[-1])
        self.prs.save(self.deck)

    def test_build_and_copy(self):
        builds = self.prs.slides[0]._element.xpath("./p:timing//p:bldP")
        self.assertEqual([item.get("build") for item in builds], [None])
        driver = Driver()
        report = slideshow.replay(self.deck, self.out, driver)
        self.assertEqual(report["status"], "target_changes_observed")
        self.assertTrue(driver.closed)
        self.assertFalse(driver.copy.exists())
        self.assertTrue(self.deck.exists())
        with self.assertRaises(FileExistsError):
            slideshow.replay(self.deck, self.out, driver)

    def test_no_change_blocks(self):
        driver = Driver(colors=("white", "white"))
        with self.assertRaisesRegex(RuntimeError, "target change"):
            slideshow.replay(self.deck, self.out, driver)
        self.assertTrue(driver.closed)
        data = json.loads((self.out / "playback.json").read_text())
        self.assertEqual(data["status"], "incomplete")
        self.assertEqual(data["frames"][-1]["changed_pixels"], 0)

    def test_wrong_page_blocks(self):
        driver = Driver(pages=(1, 2))
        with self.assertRaisesRegex(RuntimeError, "Expected P1"):
            slideshow.replay(self.deck, self.out, driver)
        self.assertTrue(driver.closed)

    def test_ignore_changes_outside_target(self):
        a = Image.new("RGB", (100, 100), "white")
        b = a.copy()
        b.paste("black", (60, 60, 90, 90))
        self.assertEqual(slideshow.region_change(a, b, (0, 0, .5, .5)), 0)
        self.assertEqual(slideshow.region_change(a, b, (.5, .5, .5, .5)), 900)

    def test_hidden_slide_and_positions(self):
        self.prs.slides[1]._element.set("show", "0")
        self.prs.save(self.deck)
        driver = Driver(pages=(1, 1))
        driver.pixels = False
        report = slideshow.replay(self.deck, self.out, driver)
        self.assertEqual(report["status"], "positions_only")
        self.assertEqual(len(report["frames"]), 2)

    def test_crop_and_duplicate(self):
        image = self.root / "sample.png"
        Image.new("RGB", (300, 120), "red").save(image)
        for s in self.prs.slides:
            pic = s.shapes.add_picture(str(image), 0, 0)
            pic.crop_left = .5
        self.prs.save(self.deck)
        data = profile(self.deck, self.root / "preview.png")
        last = data["pages"][1]["pictures"][0]
        self.assertEqual(last["visible"], [150, 120])
        self.assertIn("repeat of P1", last["review"])
        self.assertIn("check distortion", last["review"])
        self.assertTrue((self.root / "preview.png").exists())
