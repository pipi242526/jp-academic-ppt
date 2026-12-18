"""Structural checks shared by final saves and independent PPTX inspection."""

import re
import unicodedata

from chapters import CHAPTER_PREFIX, NUMBER_LIKE, page_plan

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
    return re.sub(r"^(?:第?\d+(?:[.、:)](?!\d)|章|節)|\d+$)", "", value).rstrip("。:.")


def _text(shapes, width, height):
    for s in _content(shapes, width, height):
        if s.top >= 0.91 * height or not s.has_text_frame or s.name in ("SlideCitation", "PageNumber"):
            continue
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


def _content(shapes, width, height, grouped=False):
    for s in shapes:
        if s._element.xpath("./*/p:cNvPr[@hidden='1' or @hidden='true']"):
            continue
        if not grouped and (
            s.width <= 0
            or s.height <= 0
            or s.top >= height
            or s.left >= width
            or s.top + s.height <= 0
            or s.left + s.width <= 0
        ):
            continue
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _content(s.shapes, width, height, True)
        else:
            yield s


def is_photo(s):
    """Check an embedded photo identified by the author, not an icon or a screenshot."""
    return (
        s.shape_type == MSO_SHAPE_TYPE.PICTURE
        and bool(s._element.xpath(".//a:blip[@r:embed]"))
        and s.name.startswith(("Photo_", "写真", "参考写真"))
    )


def content_pages(prs):
    photos, tables = [], []
    for i, slide in enumerate(prs.slides, 1):
        if (
            i <= 2
            or i > len(prs.slides) - 2
            or slide._element.get("show", "1") in ("0", "false", "off")
        ):
            continue
        for s in _content(slide.shapes, prs.slide_width, prs.slide_height):
            if is_photo(s):
                photos.append(i)
            elif (
                s.has_table and sum(any(c.text.strip() for c in row.cells) for row in s.table.rows) >= 2
            ):
                tables.append(i)
    return photos, tables


def _page_issues(prs, slide):
    # Ignore the left chapter numbers and normal footer, including in legacy decks.
    for y, x, text in _text(slide.shapes, prs.slide_width, prs.slide_height):
        if x > prs.slide_width * 0.53 and re.fullmatch(
            r"(?:[pP]p?\.?|第)?\d+(?:[-–—~〜]\d+)?(?:頁|ページ)?",
            re.sub(r"\s+", "", unicodedata.normalize("NFKC", text)),
        ):
            return ["P02 目录右侧有页码或页段，只保留章节编号和标题"]
    if any(
        s.name.startswith("AgendaPage_") and s.has_text_frame and s.text.strip() for s in slide.shapes
    ):
        return ["P02 目录右侧有页码或页段，只保留章节编号和标题"]
    return []


def _chapter_issues(prs, items, pages):
    """Check the sequence even on older files, plus exact boundaries with a plan."""
    def visible(slide):
        return _content(slide.shapes, prs.slide_width, prs.slide_height)

    slides = list(prs.slides)
    errors = []
    agenda = sorted((s for s in visible(slides[1]) if s.has_text_frame
                     and s.name.startswith(("AgendaNumber_", "AgendaItem_"))),
                    key=lambda s: (s.top, s.left))
    if agenda:
        nums = [s.text.strip() for s in agenda if s.name.startswith("AgendaNumber_")]
        labels = [_key(s.text) for s in agenda if s.name.startswith("AgendaItem_")]
        if nums != [f"{i:02d}" for i in range(1, len(items)+1)] or labels != items:
            errors.append("P02 目录章节编号或顺序错误，应从 01 连续对应各项")
    listed = items[-1] in SUMMARY
    if any(item in SUMMARY for item in items[:-1]):
        errors.append("P02 总结须排在目录最后一项")
    last = len(slides) - (1 if listed else 2)
    plan = getattr(prs, "_jp_chapters", None)
    if pages is not None:
        try:
            plan = page_plan(pages)
        except ValueError as exc:
            return errors + [str(exc)]
    if plan and (max(plan) != last or max(plan.values()) != len(items)):
        errors.append("章节页段与目录或总结位置不符，请核对实际页数")
    previous = 0
    for n, slide in enumerate(slides[2:], 3):
        titles = [s for s in visible(slide) if s.has_text_frame and s.name == "SlideTitle"]
        if not titles:
            # PowerPoint or another host may rename the title shape.
            titles = sorted((s for s in visible(slide) if s.has_text_frame and s.text.strip()
                             and s.top < prs.slide_height * .14),
                            key=lambda s: (s.top, s.left))[:1]
        if len(titles) != 1:
            errors.append(f"P{n:02} 缺少唯一可见的页标题")
            continue
        text = titles[0].text
        norm = unicodedata.normalize("NFKC", text.strip())
        if n > last:
            if NUMBER_LIKE.match(norm):
                errors.append(f"P{n:02} 目录未列出该页，应去掉章节编号")
            continue
        match = CHAPTER_PREFIX.match(text)
        if not match or NUMBER_LIKE.match(unicodedata.normalize("NFKC", text[match.end():])):
            reason = "章节编号格式错误" if NUMBER_LIKE.match(norm) else "缺少章节编号"
            errors.append(f"P{n:02} {reason}，统一使用「1. 标题」")
            continue
        number = int(match[1])
        if number > len(items):
            errors.append(f"P{n:02} 章节编号超出目录范围")
        elif number < previous:
            errors.append(f"P{n:02} 章节编号倒退")
        elif number > previous + 1:
            errors.append(f"P{n:02} 章节编号跳号，缺少第 {previous + 1} 章")
        if plan and n in plan and plan[n] != number:
            errors.append(f"P{n:02} 与目录页段不符，应为第 {plan[n]} 章")
        if listed and n < last and number == len(items):
            errors.append(f"P{n:02} 正文提前使用了总结的章节编号")
        previous = number
    if previous != len(items):
        errors.append("章节编号未覆盖全部目录项")
    return errors


def _self_citation(slide):
    for s in slide.shapes:
        if not s.has_text_frame:
            continue
        value = re.sub(r"\s+", "", unicodedata.normalize("NFKC", s.text))
        if re.search(
            r"(?:出典|資料|引用元|参考)[:：]?(?:本人|自分|筆者)の(?:レポート|論文)|\(本人の(?:レポート|論文)\)",
            value,
        ):
            return True
    return False


def spoken_text(slide):
    """Ignore metadata and source notes when counting the actual talk."""
    frame = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    if frame is None:
        return ""
    return re.split(r"【出典】|(?m:^─+\s*使用写真元ページ)", frame.text, maxsplit=1)[0].strip()


def structural_issues(prs, *, sample=False, no_photo=False, no_table=False, chapter_pages=None):
    """Samples are selections of three pages, never a short final deck."""
    slides = list(prs.slides)
    if sample and len(slides) != 3:
        return ["样稿必须正好三页"]
    if not sample and len(slides) < 5:
        return ["完整稿须含封面、第2页目录、正文、总结及末页文献"]
    problems = []
    for i, slide in enumerate(slides, 1):
        if _self_citation(slide):
            problems.append(f"P{i:02d} 删除本人原稿自引，保留真实外部出处")
        if not spoken_text(slide):
            problems.append(f"P{i:02d} 缺少日语讲稿")
    if sample:
        return problems

    photos, tables = content_pages(prs)
    if not no_photo and not photos:
        problems.append("正文缺少实景照片（嵌入图片，命名 Photo_地点）")
    if not no_table and not tables:
        problems.append("正文缺少有内容的可编辑原生表格")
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
            problems.extend(_page_issues(prs, slides[1]))
            problems.extend(_chapter_issues(prs, items, chapter_pages))
    heading, body = _parts(prs, slides[-2])
    if heading not in SUMMARY or not any(body):
        problems.append("倒数第二页须有总结标题和结论内容")
    heading, body = _parts(prs, slides[-1])
    if heading.removesuffix("リスト").removesuffix("一覧") not in REFERENCES or not any(body):
        problems.append("末页须有文献标题和实际条目，无来源时明记「なし」")
    return problems


def require_structure(prs, *, sample=False, no_photo=False, no_table=False, chapter_pages=None):
    issues = structural_issues(prs, sample=sample, no_photo=no_photo, no_table=no_table, chapter_pages=chapter_pages)
    if issues:
        raise ValueError(" / ".join(issues))
