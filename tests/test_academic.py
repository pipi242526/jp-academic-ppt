"""Use generated fixtures only. No installed skills or private course files required."""

import json
from pathlib import Path
import subprocess
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from test_presentation import complete, jp, run_script
from academic_plan import plan
from source_check import original


class AcademicTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name)

    def skill(self, name, refs=()):
        path = self.path / ("講義 " + name)
        (path / "references").mkdir(parents=True)
        (path / "SKILL.md").write_text(f"---\nname: {name}\n---\nStudy guide", encoding="utf-8")
        for ref in refs:
            (path / "references" / (ref + ".md")).write_text("Guidance", encoding="utf-8")
        return path

    def test_builtin_and_visual(self):
        self.assertEqual(plan(task="visual"), {})
        independent = plan()
        for item in [independent["reading"], *independent["writing"].values()]:
            self.assertEqual(item["provider"], "builtin")
            self.assertTrue(Path(item["reference"]).is_file())

    def test_mixed_providers_and_precedence(self):
        study = self.skill("academic-study", ["cf-r"])
        writing = self.skill("academic-writing", ["research-structure", "argument-evidence"])
        selected = plan([study / "SKILL.md", writing])
        self.assertEqual(selected["reading"]["provider"], "academic-study")
        self.assertEqual(selected["writing"]["structure"]["provider"], "academic-writing")
        self.assertEqual(selected["writing"]["language"]["provider"], "builtin")
        self.assertEqual(plan([writing])["reading"]["provider"], "builtin")
        (study / "references/cf-r.md").write_bytes(b"")
        self.assertEqual(plan([study])["reading"]["provider"], "builtin")
        (study / "references/cf-r.md").write_bytes(b"read")
        direct = self.skill("cf-r")
        self.assertEqual(plan([study, direct])["reading"]["provider"], "cf-r")
        self.assertEqual(plan([direct, study])["reading"]["provider"], "cf-r")

    def fixture(self):
        source = self.path / "研究 メモ.docx"
        with ZipFile(source, "w") as doc:
            doc.writestr(
                "word/document.xml",
                """<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:body><w:p><w:r><w:t>時間</w:t></w:r><w:r><w:t>帯</w:t></w:r></w:p>
              <w:tbl><w:tr><w:tc><w:p><w:r><w:t>朝と夕方</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body>
              </w:document>""",
            )
        self.assertEqual(original(source), "時間帯\n朝と夕方")
        prs = complete()
        jp.add_notes(prs.slides[2], "朝と夕方の差を調べました。\n【出典】別資料")
        deck = self.path / "presentation.pptx"
        prs.save(deck)
        record = dict(
            sha256=run_script("source_check", source).strip(),
            anchors=[
                dict(page=3, source="時間帯", slide="朝と夕方の差"),
                dict(page=4, source="朝と夕方", slide="夕方は住宅地へ"),
                dict(page=5, source="朝と夕方", slide="人の流れが逆"),
            ],
        )
        return source, deck, record

    def check(self, source, deck, record):
        ledger = self.path / "anchors.json"
        ledger.write_text(json.dumps(record), encoding="utf-8")
        return run_script("source_check", source, deck, ledger)

    def test_source_matches_and_version_changes(self):
        source, deck, record = self.fixture()
        self.assertIn("错误 0", self.check(source, deck, record))
        source.write_bytes(b"revised")
        with self.assertRaises(subprocess.CalledProcessError) as err:
            self.check(source, deck, record)
        self.assertIn("版本变化", err.exception.stderr)

    def test_missing_and_wrong_anchors(self):
        source, deck, record = self.fixture()
        record["anchors"].pop()
        record["anchors"][0]["slide"] = "別資料"
        record["anchors"][1]["source"] = "不存在"
        with self.assertRaises(subprocess.CalledProcessError) as err:
            self.check(source, deck, record)
        for issue in ["成稿短语未找到", "原文片段未找到", "P05 缺少证据定位"]:
            self.assertIn(issue, err.exception.stdout)

    def test_quantity_notice_in_native_table(self):
        source, deck, record = self.fixture()
        prs = complete()
        jp.add_three_line_table(
            prs.slides[2],
            2,
            11,
            18,
            [["時間帯", "人数"], ["朝", "１２３人"]],
            [9, 9],
            [1, 1],
            jp.get_palette(1),
        )
        prs.save(deck)
        record["anchors"][0]["slide"] = "１２３人"
        self.assertIn("P03 新增量值待核对 123人", self.check(source, deck, record))

    def test_priorities_survive_paraphrase_but_not_omission(self):
        source, deck, record = self.fixture()
        record["priorities"] = [{"source": "時間帯", "terms": ["朝", "差を調べ"]}]
        self.assertIn("重点 1 项", self.check(source, deck, record))
        for terms in [["別資料"], ["朝と夕方の差", "住宅地"], []]:
            record["priorities"][0]["terms"] = terms
            with self.assertRaises(subprocess.CalledProcessError):
                self.check(source, deck, record)
