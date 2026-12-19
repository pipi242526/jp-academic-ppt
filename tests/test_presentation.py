"""Regression tests use only generated examples, never personal slides or skills."""

from pathlib import Path
from tempfile import TemporaryDirectory
import json
import subprocess
import sys
import unittest

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Cm

ROOT = Path(__file__).resolve().parents[1]
PLUGIN = ROOT / "plugins/jp-academic-ppt"
SCRIPTS = PLUGIN / "skills/jp-academic-ppt/scripts"
sys.path.insert(0, str(SCRIPTS))
import jp_pptlib as jp
import review
import render_palette_sampler as sampler
import check_jp_deck as qa


def run_script(name, *args):
    return subprocess.run(
        [sys.executable, SCRIPTS / (name + ".py"), *args],
        capture_output=True,
        encoding="utf-8",
        check=True,
    ).stdout


def demo(pages):
    deck = jp.init_presentation()
    for i in range(pages):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        jp.add_header(slide, "調査方法", i + 1, jp.get_palette("12"))
        jp.add_textbox(slide, 3, 7, 22, 2, [{"runs": [("調査区間と記録方法", 24)]}])
        jp.add_notes(slide, "調査の方法について説明します。")
    return deck


def complete(photo=True, table=True, palette="08"):
    deck = jp.init_presentation()
    pal = jp.get_palette(palette)
    jp.add_cover(deck, ["駅前の人の流れ"], ["地域研究ゼミ"], pal, "駅前の様子について報告します。")
    jp.add_agenda(
        deck,
        ["調査の目的", "時間帯による違い", "まとめ"],
        pal,
        "調査の目的を説明し、朝と夕方を比較します。",
        pages=["3", "4", "5"],
    )
    for i, (title, message) in enumerate(
        [
            ("1. 調査の目的", "時間帯によって人の流れはどう変わるか"),
            ("2. 時間帯による違い", "朝は駅へ、夕方は住宅地へ"),
            ("3. まとめ", "駅前では朝と夕方で人の流れが逆になる"),
            ("引用文献・参考文献リスト", "なし"),
        ],
        3,
    ):
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        jp.add_header(slide, title, i, pal)
        jp.add_textbox(slide, 4, 8.5, 26, 2, [{"runs": [(message, 24)]}], name="Body")
        jp.add_notes(slide, message + "。")
    if photo:
        with TemporaryDirectory() as temp:
            fixture = Path(temp) / "image.png"
            Image.new("RGB", (320, 160), "#456457").save(fixture)
            jp.add_photo(deck.slides[2], fixture, 11, 10.4, 11, 5.1, "Example", "Test fixture", pal)
    if table:
        jp.add_three_line_table(
            deck.slides[3], 5, 10.6, 23, [["時刻", "方向"], ["朝", "駅へ"]], [9, 14], [1.6, 1.6], pal
        )
    return deck


def sample_deck(palette="08", **kwargs):
    deck = complete(palette=palette, **kwargs)
    for i in (5, 4, 1):
        del deck.slides._sldIdLst[i]
    return deck


def shape(slide, name):
    return next(s for s in slide.shapes if s.name == name)


class PresentationTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name)

    def test_manifest_and_shared_palette_data(self):
        versions = {
            json.loads(file.read_text(encoding="utf-8"))["version"]
            for file in [
                PLUGIN / "plugin.json",
                PLUGIN / ".claude-plugin/plugin.json",
                PLUGIN / ".codex-plugin/plugin.json",
            ]
        }
        self.assertEqual(len(versions), 1)
        self.assertEqual(list(sampler.CATALOG), [f"{i:02}" for i in range(1, 13)])
        self.assertEqual(len({p["main"] for p in sampler.CATALOG.values()}), 12)
        for key, ref in sampler.CATALOG.items():
            out = jp.get_palette(int(key))
            for field in ("main", "sub", "bg", "tint", "accent", "ink", "rule"):
                self.assertEqual(ref[field], out[field])
                self.assertRegex(out[field], r"^[0-9A-F]{6}$")
        self.assertEqual(jp.get_palette("08")["main"], "5A6E45")
        with self.assertRaises(ValueError):
            jp.get_palette(13)

    def test_sampler_and_shortlist(self):
        full, picks = self.path / "all.png", self.path / "four.png"
        run_script(
            "render_palette_sampler",
            "--out",
            full,
            "--big-num",
            "3",
            "--unit",
            "回",
            "--recommend",
            "07,8,12,01",
            "--recommended-out",
            picks,
        )
        for path, order, cols in (
            (full, list(sampler.CATALOG), 3),
            (picks, ["07", "08", "12", "01"], 2),
        ):
            with Image.open(path) as im:
                for n, key in enumerate(order):
                    row, col = divmod(n, cols)
                    expected = tuple(sampler.rgb(jp.get_palette(key)["tint"]))
                    self.assertEqual(
                        im.getpixel((28 + col * 988 + 65, 137 + row * 618 + 135)), expected
                    )
        for bad in ["19", "1,01", "0", "3,,4"]:
            with self.assertRaises(ValueError):
                sampler.selection(bad)

    def test_custom_image_and_reference_colors(self):
        photo, ref = self.path / "test.png", self.path / "test.pptx"
        Image.new("RGB", (128, 80), "#246395").save(photo)
        prs = jp.init_presentation()
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        jp.add_rect(sl, 1, 1, 5, 5, fill="315C84")
        prs.save(str(ref))
        for arg, val, color in [
            ("--main", "#567021", "567021"),
            ("--from-image", photo, "246395"),
            ("--from-pptx", ref, "315C84"),
        ]:
            dst = self.path / (arg + ".png")
            run_script("render_palette_sampler", arg, val, "--out", dst, "--photo", photo)
            self.assertEqual(
                json.loads(dst.with_suffix(".json").read_text(encoding="utf-8"))["main"], color
            )
        with self.assertRaises(subprocess.CalledProcessError):
            run_script("render_palette_sampler", "--photo", photo, "--out", photo)

    def test_approval_sequence_and_revisions(self):
        d = self.path
        self.assertEqual(review.next_step(d), "direction")
        with self.assertRaises(ValueError):
            review.approve(d, "palette", "8")
        review.approve(d, "direction", "観察を中心に")
        with self.assertRaises(ValueError):
            review.approve(d, "palette", "13")
        review.approve(d, "palette", "8")
        self.assertEqual(review.history(d)[-1]["decision"], "08")
        with self.assertRaises(ValueError):
            review.save(demo(4), d, "early.pptx", "final")
        with self.assertRaises(ValueError):
            review.save(demo(4), d, "long.pptx", "sample")
        review.save(sample_deck(), d, "draft.pptx", "sample")
        with self.assertRaises(ValueError):
            review.check(d, "final")
        review.approve(d, "sample", "承認", d / "draft.pptx")
        with self.assertRaises(FileExistsError):
            review.save(complete(), d, "draft.pptx", "final")
        bad = complete()
        shape(bad.slides[1], "SlideTitle").text = "調査方法"
        with self.assertRaisesRegex(ValueError, "P02"):
            review.save(bad, d, "missing.pptx", "final")
        self.assertFalse((d / "missing.pptx").exists())
        review.save(complete(), d, "approved.pptx", "final")
        self.assertEqual(len(Presentation(str(d / "approved.pptx")).slides), 6)
        changed = sample_deck()
        changed.slides[1].shapes.add_textbox(Cm(1), Cm(5), Cm(8), Cm(2)).text = "変更"
        changed.save(str(d / "draft.pptx"))
        with self.assertRaises(ValueError):
            review.check(d, "final")
        review.revise(d, "palette")
        self.assertEqual(review.next_step(d), "palette")
        self.assertFalse((d / "early.pptx").exists())

    def test_agenda_construction(self):
        deck = demo(1)
        pal = jp.get_palette(8)
        for items in ([], ["目的", "結果"], ["目的", "目的", "結果"], list("一二三四五六")):
            with self.assertRaises(ValueError):
                jp.add_agenda(deck, items, pal, "流れです。")
        jp.add_agenda(deck, ["目的", "結果", "考察"], pal, "流れです。")
        with self.assertRaises(ValueError):
            jp.add_agenda(deck, ["目的", "結果", "考察"], pal, "流れです。")

    def test_required_content(self):
        self.assertEqual(qa.structural_issues(complete()), [])
        for index, name, text, problem in [
            (1, "SlideTitle", "背景", "P02"),
            (1, "AgendaItem_1", "", "P02"),
            (1, "AgendaItem_3", "調査の目的", "P02"),
            (4, "SlideTitle", "質疑応答", "倒数第二页"),
            (4, "Body", "", "倒数第二页"),
            (5, "SlideTitle", "謝辞", "末页"),
            (5, "Body", "", "末页"),
        ]:
            with self.subTest(name=name, text=text):
                deck = complete()
                shape(deck.slides[index], name).text = text
                self.assertIn(problem, " ".join(qa.structural_issues(deck)))
        deck = complete()
        shape(deck.slides[1], "SlideTitle").text = "発表の流れ"
        self.assertEqual(qa.structural_issues(deck), [])
        deck.slides[1]._element.set("show", "0")
        deck.slides[2].notes_slide.notes_text_frame.text = "【出典】調査メモ"
        errors = " ".join(qa.structural_issues(deck))
        self.assertIn("P02 页面被隐藏", errors)
        self.assertIn("P03 缺少", errors)

    def test_agenda_no_page_column(self):
        deck = complete()  # passes legacy pages to the builder
        agenda = deck.slides[1]
        self.assertFalse(any(s.name.startswith("AgendaPage_") for s in agenda.shapes))
        self.assertEqual(shape(agenda, "PageNumber").text, "2")
        self.assertEqual(shape(agenda, "AgendaNumber_1").text, "01")
        old = agenda.shapes.add_textbox(Cm(26), Cm(5), Cm(4), Cm(1))
        old.text = "3–4"
        self.assertIn("目录右侧", " ".join(qa.structural_issues(deck)))
        old.name = "AgendaPage_1"
        self.assertIn("目录右侧", " ".join(qa.structural_issues(deck)))

    def test_default_media_and_independent_exceptions(self):
        for photo, table in [(False, True), (True, False), (False, False)]:
            deck = complete(photo=photo, table=table)
            issues = " ".join(qa.structural_issues(deck))
            self.assertEqual("缺少实景照片" in issues, not photo)
            self.assertEqual("原生表格" in issues, not table)
            self.assertFalse(qa.structural_issues(deck, no_photo=not photo, no_table=not table))
        path = self.path / "old.pptx"
        deck.save(path)
        with self.assertRaises(subprocess.CalledProcessError):
            run_script("check_jp_deck", path, "--no-table")
        self.assertIn("明确豁免", run_script("check_jp_deck", path, "--no-photo", "--no-table"))

    def test_final_save_respects_only_explicit_media_exceptions(self):
        root = self.path
        review.approve(root, "direction", "紹介")
        review.approve(root, "palette", "08")
        review.skip(root, "sample", "direct production requested")
        deck = complete(photo=False)
        with self.assertRaisesRegex(ValueError, "实景照片"):
            review.save(deck, root, "missing.pptx", "final", no_table=True)
        self.assertFalse((root / "missing.pptx").exists())
        review.save(deck, root, "text-and-table.pptx", "final", no_photo=True)
        self.assertIn("明确豁免", run_script("check_jp_deck", root / "text-and-table.pptx", "--no-photo"))

    def test_logo_empty_table_and_hidden_photo(self):
        deck = complete()
        photo = shape(deck.slides[2], "Photo_Example")
        photo.name = "Logo"
        for cell in shape(deck.slides[3], "ThreeLineTable").table.rows[1].cells:
            cell.text = ""
        self.assertEqual(qa.content_pages(deck), ([], []))
        photo.name = "Photo_Example"
        photo._element.xpath("./p:nvPicPr/p:cNvPr")[0].set("hidden", "1")
        self.assertEqual(qa.content_pages(deck), ([], []))

    def test_citation_is_conditional(self):
        deck = complete()
        self.assertFalse(any(s.name == "SlideCitation" for s in deck.slides[2].shapes))
        credit = deck.slides[2].shapes.add_textbox(Cm(2), Cm(17.5), Cm(20), Cm(1))
        credit.text = "出典：本人のレポート　第１章、外部資料"
        self.assertIn("自引", " ".join(qa.structural_issues(deck)))
        credit.text = "出典：○○市（2025）"
        self.assertFalse(qa.structural_issues(deck))
        shape(deck.slides[-1], "Body").text = "調査報告（本人のレポート）"
        self.assertIn("自引", " ".join(qa.structural_issues(deck)))

    def test_cli_full_vs_preview(self):
        file = self.path / "test.pptx"
        deck = complete()
        deck.save(str(file))
        self.assertIn("完整发表稿", run_script("check_jp_deck", file))
        with self.assertRaises(subprocess.CalledProcessError):
            run_script("check_jp_deck", file, "--sample")
        ids = deck.slides._sldIdLst
        ids.insert(1, ids[2])
        deck.save(str(file))
        with self.assertRaises(subprocess.CalledProcessError) as exc:
            run_script("check_jp_deck", file)
        self.assertIn("P02 必须", exc.exception.stdout)
        sample_deck().save(str(file))
        self.assertIn("三页样稿", run_script("check_jp_deck", file, "--sample"))
        with self.assertRaises(subprocess.CalledProcessError):
            run_script("check_jp_deck", file)

    def test_waiver_and_direct_validation(self):
        root = self.path
        review.approve(root, "direction", "個人の観察")
        with self.assertRaises(ValueError):
            review.skip(root, "sample", "out of order")
        with self.assertRaises(ValueError):
            review.skip(root, "palette", " ")
        status = json.loads(run_script("review", root, "skip", "palette", "use the supplied reference"))
        self.assertEqual(status["next"], "sample")
        self.assertEqual(len(status["confirmed"]), 1)
        self.assertEqual(status["skipped"][0]["step"], "palette")
        review.skip(root, "sample", "requested direct production")
        with self.assertRaisesRegex(ValueError, "P02"):
            review.save(demo(6), root, "bad.pptx", "final")
        review.save(complete(), root, "direct.pptx", "final")
        self.assertTrue((root / "direct.pptx").is_file())

    def test_multiple_clicks_and_talk_duration(self):
        deck = complete()
        sl = deck.slides[2]
        a = shape(sl, "Body")
        b = jp.add_textbox(sl, 4, 11, 20, 2, [{"runs": [("現地での観察", 22)]}])
        jp.add_click_animation(sl, a)
        jp.add_click_animation(sl, b, "appear")
        with self.assertRaises(ValueError):
            jp.add_click_animation(sl, a)
        with self.assertRaises(ValueError):
            jp.add_click_animation(deck.slides[3], b)
        path = self.path / "two.pptx"
        jp.add_notes(sl, "観察しました。\n【出典】" + "資料" * 500)
        deck.save(path)
        sl = Presentation(path).slides[2]
        nodes = sl._element.xpath("./p:timing//p:cTn")
        ids = [n.get("id") for n in nodes]
        self.assertEqual(len(set(ids)), len(ids))
        self.assertEqual(
            sl._element.xpath("./p:timing/p:bldLst/*/@spid"), [str(a.shape_id), str(b.shape_id)]
        )
        self.assertEqual(qa.spoken_text(sl), "観察しました。")
        log = run_script("check_jp_deck", path, "--minutes", "0.01", "--cpm", "300")
        self.assertIn("点击效果 2 P03 P03", log)
        self.assertIn("建议缩短讲稿", log)
        with self.assertRaises(subprocess.CalledProcessError):
            run_script("check_jp_deck", path, "--minutes", "nan")

    def test_preview_preserves_unrelated_images(self):
        dest = self.path / "スライド 预览"
        dest.mkdir()
        example = self.path / "資料.pptx"
        complete().save(example)
        photo = dest / "photo.png"
        Image.new("RGB", (32, 32), "green").save(photo)
        data = photo.read_bytes()
        log = run_script("render_pptx_pil", example, dest, dest / "all.png")
        self.assertEqual(log.count("warns=NONE"), 6)
        self.assertEqual(photo.read_bytes(), data)
        self.assertEqual(len(list(dest.glob("s*.png"))), 6)
        self.assertIn("总提示数：0", run_script("check_jp_deck", example, dest))
        with self.assertRaises(subprocess.CalledProcessError):
            run_script("render_pptx_pil", example, dest, dest / "s01.png")

    def test_host_manifests_and_portable_skill(self):
        plugin = json.loads((PLUGIN / "plugin.json").read_text(encoding="utf-8"))
        self.assertRegex(plugin["version"], r"^\d+\.\d+\.\d+\+\d{8}$")
        for host, target in [
            (".claude-plugin", ".claude-plugin"),
            (".agents/plugins", ".codex-plugin"),
        ]:
            manifest = json.loads((PLUGIN / target / "plugin.json").read_text(encoding="utf-8"))
            entry = json.loads((ROOT / host / "marketplace.json").read_text(encoding="utf-8"))[
                "plugins"
            ][0]
            source = entry["source"]
            path = source["path"] if isinstance(source, dict) else source
            self.assertEqual((ROOT / path).resolve(), PLUGIN.resolve())
            self.assertEqual(manifest["name"], plugin["name"])
            self.assertEqual(entry["name"], plugin["name"])
            self.assertTrue(
                (PLUGIN / manifest.get("skills", "skills") / entry["name"] / "SKILL.md").is_file()
            )

    def test_image_balance(self):
        path = self.path / "layout.png"
        for x, word in [(90, "右侧"), (590, "左侧"), (340, "")]:
            im = Image.new("RGB", (1000, 560), "white")
            pen = ImageDraw.Draw(im)
            pen.rectangle((60, 15, 930, 52), fill="black")
            pen.rectangle((55, 518, 955, 537), fill="black")
            for y in [180, 204, 290, 314]:
                pen.rectangle((x, y, x + 320, y + 12), fill="#333333")
            im.save(path)
            score = qa.side_review(qa.horizontal_balance(path))
            self.assertEqual(score[:2], word)
        pen.rectangle((80, 120, 550, 438), fill="#444444")
        pen.rectangle((685, 170, 905, 193), fill="#333333")
        im.save(path)
        self.assertEqual(qa.side_review(qa.horizontal_balance(path)), "")

    def test_repetition_and_missing_renders(self):
        file = self.path / "repeat.pptx"
        demo(3).save(str(file))
        with self.assertRaises(subprocess.CalledProcessError) as exc:
            run_script("check_jp_deck", file, self.path)
        log = exc.exception.stdout
        self.assertIn("连续3页", log)
        self.assertIn("缺少本页渲染图", log)

    def test_table_uses_ordered_borders(self):
        deck = demo(1)
        shape = jp.add_three_line_table(
            deck.slides[0],
            2,
            10,
            28,
            [["区間", "内容"], ["駅", "乗換"]],
            [10, 18],
            [1.6, 1.6],
            jp.get_palette(11),
        )
        for c in shape.table.iter_cells():
            props = c._tc.get_or_add_tcPr()
            self.assertEqual([e.tag.split("}")[-1] for e in props][:4], ["lnL", "lnR", "lnT", "lnB"])

    def test_detects_left_accent_bar_and_card_grid(self):
        pal = jp.get_palette("01")
        # 1. Left accent vertical bar + 3 static equal-width cards -> both flagged
        deck = jp.init_presentation()
        s1 = deck.slides.add_slide(deck.slide_layouts[6])
        jp.add_header(s1, "課題の整理", 1, pal)
        jp.add_rect(s1, 2.2, 5.0, 0.16, 4.5, fill=pal["accent"], name="AccentBar1")
        for i in range(3):
            jp.add_rect(s1, 2.2 + i * 9.8, 5.0, 9.0, 6.0, fill=pal["tint"], name=f"Card_{i + 1}")
        jp.add_notes(s1, "テスト用のノートです。")
        # 2. Connected 4-node process diagram with arrows -> NOT flagged as static card grid
        s2 = deck.slides.add_slide(deck.slide_layouts[6])
        jp.add_header(s2, "調査ルート", 2, pal)
        for i in range(4):
            jp.add_rect(s2, 2.2 + i * 7.4, 5.0, 6.4, 4.5, fill=pal["tint"], name=f"Node_{i + 1}")
            if i < 3:
                jp.add_line(s2, 8.8 + i * 7.4, 7.25, 9.4 + i * 7.4, 7.25, color=pal["main"])
        jp.add_notes(s2, "ルート図の説明です。")
        # 3. Clean 3rd slide so --sample mode has 3 slides
        s3 = deck.slides.add_slide(deck.slide_layouts[6])
        jp.add_header(s3, "まとめ", 3, pal)
        jp.add_textbox(s3, 2.2, 6.0, 26.0, 4.0, [{"runs": [("結論の要約", 24)]}])
        jp.add_notes(s3, "まとめの説明です。")
        file = self.path / "ai_slop.pptx"
        deck.save(str(file))
        with self.assertRaises(subprocess.CalledProcessError) as exc:
            run_script("check_jp_deck", file, "--sample")
        log = exc.exception.stdout
        self.assertIn("违禁侧边强调色竖条：AccentBar1", log)
        self.assertIn("疑似模板化等宽卡片阵列（3张）", log)
        self.assertNotIn("P02 目视复核", log)


if __name__ == "__main__":
    unittest.main()
