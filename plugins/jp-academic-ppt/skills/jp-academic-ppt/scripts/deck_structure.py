"""Structural checks shared by final saves and independent PPTX inspection."""

import re
import unicodedata

from pptx.enum.shapes import MSO_SHAPE_TYPE

OUTLINE = {
    "目次",
    "発表の流れ",
    "本日の発表内容",
    "本日の流れ",
    "本日の発表の流れ",
    "本日の内容",
    "発表内容",
    "アウトライン",
}
SUMMARY = {"まとめ", "結論", "おわりに", "まとめと今後の課題", "結論と今後の課題"}
REFERENCES = {
    "参考文献",
    "参考資料",
    "引用文献",
    "引用文献・参考文献",
    "参考文献・引用文献",
    "引用・参考文献",
    "引用・参考資料",
    "参考文献・資料",
}


def _key(text):
    value = re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))
    return re.sub(r"^(?:第?\d+[.、:章節)]?)", "", value).rstrip("。:.")


def _text(shapes, width, height, grouped=False):
    for s in shapes:
        if s._element.xpath("./*/p:cNvPr[@hidden='1' or @hidden='true']"):
            continue
        if not grouped and (
            s.top >= 0.91 * height or s.left >= width or s.top + s.height <= 0 or s.left + s.width <= 0
        ):
            continue
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _text(s.shapes, width, height, True)
        elif (
            s.has_text_frame
            and s.name not in ("SlideCitation", "PageNumber")
            and not s.name.startswith("AgendaPage_")
        ):
            for line in s.text.splitlines():
                if line.strip():
                    yield s.top, s.left, line.strip()


def _parts(prs, slide):
    rows = list(_text(slide.shapes, prs.slide_width, prs.slide_height))
    rows.sort(key=lambda row: row[:2])
    words = [_key(row[2]) for row in rows]
    return (words[0], words[1:]) if words else ("", [])


def _agenda_items(lines):
    items = []
    for line in lines:
        line = re.sub(r"^[・●○■◆▶\-]+", "", line)
        if (
            line
            and line not in OUTLINE
            and not re.fullmatch(r"(?:[pP]p?\.?|第)?[0-9〜~–—.\-]+(?:頁|ページ)?", line)
        ):
            items.append(line)
    return items


def _page_issues(slide, items, total):
    """Validate the optional page column created by add_agenda."""
    labels = {
        s.name: s.text for s in slide.shapes if s.has_text_frame and s.name.startswith("AgendaPage_")
    }
    if not labels:
        return []
    if len(labels) != len(items):
        return ["P02 目录页码与条目数量不一致"]
    previous = 2
    for index, item in enumerate(items, 1):
        label = labels.get(f"AgendaPage_{index}", "")
        value = re.sub(r"\s+", "", unicodedata.normalize("NFKC", label))
        match = re.fullmatch(r"(?:[pP]p?\.?)?(\d+)(?:[-–—~〜](\d+))?", value)
        if not match:
            return [f"P02 第{index}项目录页码格式有误"]
        start, end = int(match[1]), int(match[2] or match[1])
        if not previous < start <= end <= total or (index == 1 and start != 3):
            return [f"P02 第{index}项目录页码越界、重叠或顺序错误"]
        if item in SUMMARY and (start != total - 1 or end != start):
            return ["P02 まとめ页码与倒数第二页不符"]
        previous = end
    return []


def spoken_text(slide):
    """Ignore metadata and source notes when counting the actual talk."""
    frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return frame.text.partition("【出典】")[0].strip() if frame is not None else ""


def structural_issues(prs, *, sample=False):
    """Samples are selections of three pages, never a short final deck."""
    slides = list(prs.slides)
    if sample and len(slides) != 3:
        return ["样稿必须正好三页"]
    if not sample and len(slides) < 5:
        return ["完整稿须含封面、第2页目录、正文、总结及末页文献"]
    problems = []
    for i, slide in enumerate(slides, 1):
        if not spoken_text(slide):
            problems.append(f"P{i:02d} 缺少日语讲稿")
    if sample:
        return problems

    for i in (0, 1, len(slides) - 2, len(slides) - 1):
        if slides[i]._element.get("show", "1").lower() in ("0", "false", "off"):
            problems.append(f"P{i + 1:02d} 页面被隐藏")
    if not any(
        any(
            shape.has_table
            or shape.has_chart
            or (
                shape.has_text_frame
                and shape.text.strip()
                and shape.name not in ("PageNumber", "SlideCitation")
            )
            or shape.shape_type in (MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.PICTURE)
            for shape in slide.shapes
        )
        for slide in slides[2:-2]
        if slide._element.get("show", "1").lower() not in ("0", "false", "off")
    ):
        problems.append("缺少正文内容")
    cover, _ = _parts(prs, slides[0])
    if not cover or cover in OUTLINE:
        problems.append("P01 缺少封面标题")
    heading, body = _parts(prs, slides[1])
    if heading not in OUTLINE:
        problems.append("P02 必须是独立目录页（目次）")
    else:
        items = _agenda_items(body)
        if not 3 <= len(items) <= 5 or len(set(items)) != len(items):
            problems.append("P02 目录需列出3–5个不同的大项，每项一行")
        else:
            problems.extend(_page_issues(slides[1], items, len(slides)))
    heading, body = _parts(prs, slides[-2])
    if heading not in SUMMARY or not any(body):
        problems.append("倒数第二页须有总结标题和结论内容")
    heading, body = _parts(prs, slides[-1])
    if heading.removesuffix("リスト").removesuffix("一覧") not in REFERENCES or not any(body):
        problems.append("末页须有文献标题和实际条目，无来源时明记「なし」")
    return problems


def require_structure(prs, *, sample=False):
    issues = structural_issues(prs, sample=sample)
    if issues:
        raise ValueError(" / ".join(issues))
