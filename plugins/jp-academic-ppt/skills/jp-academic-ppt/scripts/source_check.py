"""Verify source fingerprints and page-specific text anchors, without sending files off-device."""

import argparse
from hashlib import sha256
import json
from pathlib import Path
import re
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile


def normalize(value):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", value))


def original(path):
    if path.suffix.lower() == ".docx":
        word = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        with ZipFile(path) as archive:
            root = ET.fromstring(archive.read("word/document.xml"))
        return "\n".join(
            "".join(t.text or "" for t in p.iter(word + "t")) for p in root.iter(word + "p")
        )
    if path.suffix.lower() in (".md", ".txt"):
        return path.read_text(encoding="utf-8-sig")
    raise ValueError("Supply DOCX, TXT or Markdown; review other formats directly.")


def visible_strings(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from visible_strings(shape.shapes)
        elif shape.has_table:
            for cell in shape.table.iter_cells():
                yield cell.text
        elif shape.has_text_frame and shape.name != "PageNumber":
            yield shape.text


def audit(source, deck, record):
    from pptx import Presentation
    from deck_structure import spoken_text

    if not isinstance(record, dict) or not isinstance(record.get("anchors"), list):
        raise ValueError("Expected an object containing an anchors array")
    if sha256(source.read_bytes()).hexdigest() != record.get("sha256"):
        raise ValueError("原材料版本变化，请先核对受影响的证据")
    raw = original(source)
    text = normalize(raw)
    slides = list(Presentation(str(deck)).slides)
    if len(slides) < 5:
        raise ValueError("请使用完整稿")
    pages = {
        i: [normalize(v) for v in (*visible_strings(slide.shapes), spoken_text(slide))]
        for i, slide in enumerate(slides, 1)
    }
    # Record these from the paper before drafting, independently of the final page plan.
    priorities = record.get("priorities", [])
    if not isinstance(priorities, list):
        raise ValueError("priorities must be an array")
    errors, covered = [], set()
    evidence = {
        n: [normalize(v) for v in (*visible_strings(
            s for s in slide.shapes if s.name != "SlideCitation" and not s.name.startswith("PhotoCredit_")
        ), spoken_text(slide))]
        for n, slide in enumerate(slides, 1)
        if 3 <= n < len(slides) and slide._element.get("show", "1").lower() not in ("0", "false", "off")
    }
    for i, item in enumerate(priorities, 1):
        if not isinstance(item, dict) or not isinstance(item.get("terms"), list) or not item["terms"]:
            raise ValueError(f"重点 {i} 缺少 terms")
        terms = item["terms"]
        if any(not isinstance(t, str) or not normalize(t) for t in [item.get("source"), *terms]):
            raise ValueError(f"重点 {i} 需要原文片段和非空关键词")
        if normalize(item["source"]) not in text:
            errors.append(f"重点 {i} 的原文片段未找到")
        if not any(all(any(normalize(t) in v for v in evidence[n]) for t in terms)
                   for n in evidence):
            errors.append(f"重点 {i} 未在同一正文或总结页找到 " + "、".join(terms))
    for i, anchor in enumerate(record["anchors"], 1):
        if (
            not isinstance(anchor, dict)
            or type(anchor.get("page")) is not int
            or anchor["page"] not in pages
        ):
            raise ValueError(f"证据 {i} 的页码无效")
        page = anchor["page"]
        for key in ("source", "slide"):
            if not isinstance(anchor.get(key), str) or not normalize(anchor[key]):
                raise ValueError(f"证据 {i} 缺少 {key}")
        if normalize(anchor["source"]) not in text:
            errors.append(f"P{page:02} 证据 {i} 的原文片段未找到")
        if not any(normalize(anchor["slide"]) in value for value in pages[page]):
            errors.append(f"P{page:02} 证据 {i} 的成稿短语未找到")
        covered.add(page)
    for page in sorted(set(range(3, len(pages))) - covered):
        errors.append(f"P{page:02} 缺少证据定位")

    # Flag new quantities for review. An estimate or a derived number may be legitimate.
    pattern = re.compile(
        r"(?<![\d.])\d+(?:,\d{3})*(?:\.\d+)?(?:万人|人|件|回|%|時間|分|年|月|日|歳|円|km|m)"
    )
    # Match before whitespace folding so "表1　2026年" and "3. 5月" stay separate.
    known = set(pattern.findall(unicodedata.normalize("NFKC", raw)))
    review = []
    for page in range(3, len(pages)):
        slide = slides[page - 1]
        chunks = (*visible_strings(slide.shapes), spoken_text(slide))
        extra = {v for chunk in chunks for v in pattern.findall(unicodedata.normalize("NFKC", chunk))} - known
        if extra:
            review.append(f"P{page:02} 新增量值待核对 " + "、".join(sorted(extra)))
    return errors, review


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("deck", type=Path, nargs="?")
    parser.add_argument("anchors", type=Path, nargs="?")
    args = parser.parse_args()
    if bool(args.deck) != bool(args.anchors):
        parser.error("Specify both the final PPTX and the evidence JSON")
    try:
        if not args.deck:
            print(sha256(args.source.read_bytes()).hexdigest())
            return 0
        record = json.loads(args.anchors.read_text(encoding="utf-8-sig"))
        errors, review = audit(args.source, args.deck, record)
    except (ValueError, OSError, BadZipFile, KeyError, ET.ParseError) as exc:
        parser.error(str(exc))
    for detail in errors + review:
        print(detail)
    print(
        f"文本定位 {len(record['anchors'])} 条，重点 {len(record.get('priorities', []))} 项，错误 {len(errors)}，量值复核 {len(review)}。语义和图像另核。"
    )
    return int(bool(errors))


if __name__ == "__main__":
    import sys
    if hasattr(sys.stdout, "reconfigure") and not sys.stdout.isatty():
        sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
