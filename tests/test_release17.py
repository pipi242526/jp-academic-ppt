"""Regression tests for v1.7.0 field-driven improvements (F-01..F-05, R-01..R-02)."""
import importlib.util
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from PIL import Image
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from test_presentation import SCRIPTS, complete, demo, jp, qa, run_script

spec = importlib.util.spec_from_file_location("prepare_photos", SCRIPTS / "prepare_photos.py")
prepare_photos = importlib.util.module_from_spec(spec)
spec.loader.exec_module(prepare_photos)


class Release17Tests(unittest.TestCase):
    def test_smart_cover_photo_layouts_and_optional_credit(self):
        pal = jp.get_palette("07")
        with TemporaryDirectory() as tmp:
            wide = Path(tmp) / "wide.jpg"
            tall = Path(tmp) / "tall.jpg"
            Image.new("RGB", (1600, 900), (80, 120, 100)).save(wide)
            Image.new("RGB", (800, 1200), (90, 100, 140)).save(tall)

            # Auto layout chooses full-bleed top panorama for landscape photo (no credit for user photo)
            prs1 = jp.init_presentation()
            s1 = jp.add_cover(
                prs1, ["嵯峨と嵐山の混雑の違いと観光客の行動"],
                ["情報技術の実践", "グローバル観光学科", "2026年12月19日", "2024GT0125 ショウ"],
                pal, "発表を始めます。", photo=wide, photo_subject="渡月橋"
            )
            pic1 = next(sh for sh in s1.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE)
            self.assertEqual(pic1.left, 0)
            self.assertEqual(pic1.top, 0)
            self.assertAlmostEqual(pic1.width / 360000.0, jp.SLIDE_W, places=1)
            self.assertFalse(any(sh.name.startswith("PhotoCredit_") for sh in s1.shapes))

            # Auto layout chooses right tall split for portrait photo + optional 8.5pt credit
            prs2 = jp.init_presentation()
            s2 = jp.add_cover(
                prs2, ["日本における男性の育児参加と", "性別役割分業"],
                ["情報技術の実践", "2026年12月19日", "2024GT0125 ショウ"],
                jp.get_palette("12"), "発表を始めます。",
                photo=tall, photo_subject="父子", credit="参考写真：Author (CC BY 2.0)"
            )
            pic2 = next(sh for sh in s2.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE)
            self.assertGreater(pic2.left / 360000.0, 18.0)
            self.assertGreater(pic2.height / 360000.0, 12.0)
            credit_sh = next(sh for sh in s2.shapes if sh.name == "PhotoCredit_父子")
            self.assertIn("参考写真", credit_sh.text)

            # Explicit bottom & left cover layouts also work cleanly
            prs3 = jp.init_presentation()
            s3 = jp.add_cover(prs3, ["下配置テスト"], ["2026年12月19日"], pal, photo=wide, photo_layout="bottom")
            pic3 = next(sh for sh in s3.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE)
            self.assertGreater(pic3.top / 360000.0, 8.0)

            prs4 = jp.init_presentation()
            s4 = jp.add_cover(prs4, ["左配置テスト"], ["2026年12月19日"], pal, photo=tall, photo_layout="left")
            pic4 = next(sh for sh in s4.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE)
            self.assertLess(pic4.left / 360000.0, 5.0)

    def test_add_photo_author_shot_caption_and_crop(self):
        pal = jp.get_palette("07")
        deck = demo(1)
        with TemporaryDirectory() as tmp:
            img = Path(tmp) / "shot.jpg"
            Image.new("RGB", (1000, 1000), (120, 140, 110)).save(img)
            # Author-shot photo: credit=None allowed, caption shown, bottom 20% cropped out
            pic = jp.add_photo(
                deck.slides[0], img, 2, 4, 12, 10, "法輪寺", None, pal,
                caption="図1  法輪寺本堂と静かな境内",
                crop={"top": 0.0, "bottom": 0.20, "left": 0.0, "right": 0.0}
            )
            self.assertAlmostEqual(pic.width / pic.height, 1.25, places=2)
            cap = next(sh for sh in deck.slides[0].shapes if sh.name == "PhotoCredit_法輪寺")
            self.assertEqual(cap.text.strip(), "図1  法輪寺本堂と静かな境内")
            self.assertNotIn("出典", cap.text)

    def test_three_line_table_zebra_striping_and_unstriped_option(self):
        pal_cool = jp.get_palette("12")
        deck = demo(1)
        rows = [["年度", "男性"], ["2020", "12.65%"], ["2021", "13.97%"], ["2022", "17.13%"]]
        t_zebra = jp.add_three_line_table(
            deck.slides[0], 2, 4, 16, rows, [8, 8], [1.4, 1.4, 1.4, 1.4], pal_cool, numeric_columns=(1,)
        )
        c1 = str(t_zebra.table.cell(1, 0).fill.fore_color.rgb)
        c2 = str(t_zebra.table.cell(2, 0).fill.fore_color.rgb)
        self.assertNotEqual(c1, c2)
        for cell in t_zebra.table.iter_cells():
            props = cell._tc.get_or_add_tcPr()
            self.assertEqual([e.tag.split("}")[-1] for e in props][:4], ["lnL", "lnR", "lnT", "lnB"])

        t_plain = jp.add_three_line_table(
            deck.slides[0], 2, 11, 16, rows, [8, 8], [1.4, 1.4, 1.4, 1.4], pal_cool, striped=False
        )
        self.assertEqual(
            str(t_plain.table.cell(1, 0).fill.fore_color.rgb),
            str(t_plain.table.cell(2, 0).fill.fore_color.rgb),
        )

    def test_callout_and_static_backdrop_detection(self):
        pal = jp.get_palette("01")
        deck = complete()
        s = deck.slides[2]
        # Clean atomic callout -> ZERO static backdrop warning
        box = jp.add_callout(s, 2.2, 10.5, 12, 4.0, [{"runs": [("要点", 20, True, pal["ink"])]}], pal, name="GoodCallout")
        self.assertEqual(box.fill.type, MSO_FILL.SOLID)
        jp.add_click_animation(s, box, "fade")
        self.assertEqual(qa.detect_animated_static_backdrop(s), [])

        # Split backdrop + animated transparent textbox -> DETECTED!
        s2 = deck.slides[3]
        jp.add_rect(s2, 2.2, 10.0, 12.0, 4.0, fill=pal["tint"], name="SplitBg")
        tb = jp.add_textbox(s2, 2.5, 10.2, 11.4, 3.6, [{"runs": [("遅れて出る文字", 18)]}], name="SplitTxt")
        jp.add_click_animation(s2, tb, "fade")
        self.assertEqual(qa.detect_animated_static_backdrop(s2), [("SplitTxt", "SplitBg")])

    def test_duplicate_photo_detection(self):
        deck = complete()
        pal = jp.get_palette("08")
        with TemporaryDirectory() as tmp:
            img = Path(tmp) / "dup.png"
            Image.new("RGB", (300, 200), (40, 90, 60)).save(img)
            jp.add_photo(deck.slides[0], img, 20, 4, 10, 8, "DupCover", None, pal)
            jp.add_photo(deck.slides[3], img, 18, 4, 10, 8, "DupBody", None, pal)
            msgs = list(qa.editorial_review(deck))
            self.assertTrue(any("重复使用同一张图片" in m and "P01" in m and "P04" in m for m in msgs))

    def test_render_detects_kinsoku_and_orphan_wrap(self):
        pal = jp.get_palette("07")
        deck = demo(1)
        # Same 10-char prefix at 20pt inside 7.45cm forces char #11 ('、') onto line 2
        jp.add_textbox(
            deck.slides[0], 2.2, 4.0, 7.45, 5.0,
            [{"runs": [("制度と働き方を変え得、男性取得率は上昇している。", 20, False, pal["ink"])]}],
            name="KinsokuBox"
        )
        # 10 full-width chars + 'る。' inside 7.45cm box forces 2-char orphan 'る。' onto line 2
        jp.add_textbox(
            deck.slides[0], 12.0, 4.0, 7.45, 5.0,
            [{"runs": [("制度と働き方を変え得る。", 20, False, pal["ink"])]}],
            name="OrphanBox"
        )
        with TemporaryDirectory() as tmp:
            p = Path(tmp) / "wrap.pptx"
            deck.save(p)
            log = run_script("render_pptx_pil", p, Path(tmp) / "out", Path(tmp) / "all.png")
            self.assertIn("KINSOKU_LINE_START(KinsokuBox)", log)
            self.assertIn("ORPHAN_WRAP(OrphanBox)", log)

    def test_prepare_photos_rejects_black_frame_and_builds_sheet(self):
        with TemporaryDirectory() as tmp:
            src = Path(tmp) / "src"
            out = Path(tmp) / "out"
            sheet = Path(tmp) / "sheet.png"
            src.mkdir()
            Image.new("RGB", (600, 400), (100, 140, 180)).save(src / "01_ok.jpg")
            items = prepare_photos.prepare_directory(src, out, sheet_path=sheet)
            self.assertEqual(len(items), 1)
            self.assertTrue(sheet.is_file())

            # Pure black image triggers black-frame guard
            Image.new("RGB", (400, 300), (0, 0, 0)).save(src / "02_black.jpg")
            with self.assertRaisesRegex(RuntimeError, "Black or empty image"):
                prepare_photos.prepare_directory(src, out)


if __name__ == "__main__":
    unittest.main()
