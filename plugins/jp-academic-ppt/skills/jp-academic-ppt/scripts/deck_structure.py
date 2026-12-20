"""Structural checks shared by final saves and independent PPTX inspection."""

import hashlib
import json
import re
import unicodedata

from chapters import CHAPTER_PREFIX, NUMBER_LIKE, page_plan

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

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
    if not rows:
        return "", []
    title = _key(rows[0][2])
    body = [unicodedata.normalize("NFKC", row[2]) for row in rows[1:]]
    if title in OUTLINE:
        body = [re.sub(r"^0[1-5]\s+", "", line) for line in body]
    return title, [_key(line) for line in body]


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


def content_pages(prs, sample=False):
    photos, tables = [], []
    for i, slide in enumerate(prs.slides, 1):
        if (
            (not sample and (i <= 2 or i > len(prs.slides) - 2))
            or (sample and _page(_visible(prs, slide), prs.slide_height) < 3)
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


def _agenda_numbers(prs, slide, items):
    # Re-exported decks may lose all shape names. Read the numbers in visual order.
    rows = sorted(_text(slide.shapes, prs.slide_width, prs.slide_height), key=lambda row: row[:2])
    nums = []
    for _, x, line in rows:
        match = re.match(r"^(0[1-5])(?=$|[.、:)\s])", unicodedata.normalize("NFKC", line))
        if match and x <= prs.slide_width * .53:
            nums.append(match[1])
    if nums != [f"{i:02d}" for i in range(1, len(items) + 1)]:
        return ["P02 目录章节编号或顺序错误，应从 01 连续对应各项"]
    return []


def _chapter_issues(prs, items, pages):
    """Check the sequence even on older files, plus exact boundaries with a plan."""
    def visible(slide):
        return _content(slide.shapes, prs.slide_width, prs.slide_height)

    slides = list(prs.slides)
    errors = []
    errors.extend(_agenda_numbers(prs, slides[1], items))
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


def deck_agenda(prs):
    return _agenda_items(_parts(prs, prs.slides[1])[1])


def _agenda_errors(actual, expected):
    if expected and actual != [_key(item) for item in expected]:
        return ["P02 目录标题或顺序与项目记录不符，请核对目录原文"]
    return []


def _visible(prs, slide):
    return list(_content(slide.shapes, prs.slide_width, prs.slide_height))


def _footer(s, height):
    return s.has_text_frame and (s.name == "PageNumber" or
                                 (s.top >= .91 * height and s.text.strip().isdecimal()))


def _page(shapes, height):
    labels = [unicodedata.normalize("NFKC", s.text.strip()) for s in shapes if _footer(s, height)]
    if not labels and not any(s.name == "SlideTitle" for s in shapes):
        return 1
    return int(labels[0]) if len(labels) == 1 and re.fullmatch(r"\d{1,4}", labels[0]) else 0


def _chart_data(chart):
    # Keep each series name, indexed category labels and values together, including XY plots.
    result = []
    for series in chart._chartSpace.xpath(".//c:ser"):
        fields = {}
        for key in ("tx", "cat", "val", "xVal", "yVal", "bubbleSize"):
            node = series.find(qn("c:" + key))
            if node is not None:
                fields[key] = [(v.getparent().get("idx"), v.text) for v in node.iter(qn("c:v"))]
        result.append(fields)
    return result


def _signature(shapes, page, height, *, legacy=False):
    """Use visible content and geometry, ignoring IDs, notes and ZIP metadata."""
    parts = []
    chart_data = False
    for s in shapes:
        if _footer(s, height) or s.name == "SlideCitation" or s.name.startswith("PhotoCredit"):
            continue
        if s.has_text_frame and s.text.strip():
            value = ["text", " ".join(s.text.split()),
                     s._element.xpath(".//a:rPr/a:solidFill/a:srgbClr/@val")[:1],
                     s._element.xpath(".//a:rPr/@sz")[:1]]
        elif is_photo(s):
            value = ["photo", s.image.sha1, [round(x, 3) for x in
                     (s.crop_left, s.crop_top, s.crop_right, s.crop_bottom)]]
        elif s.has_table:
            value = ["table", [c.text for c in s.table.iter_cells()]]
        elif s.has_chart:
            chart_data = not legacy
            values = _chart_data(s.chart) if chart_data else [list(v.values) for v in s.chart.series]
            value = ["chart", str(s.chart.chart_type), values]
        else:
            continue
        parts.append([value, [round(v / 36000) for v in (s.left, s.top, s.width, s.height)]])
    key = json.dumps(sorted(parts, key=str), ensure_ascii=False)
    signature = dict(page=page, digest=hashlib.sha256(key.encode()).hexdigest())
    if chart_data:
        signature["chart_labels"] = True
    return signature


def sample_signature(prs):
    return [_signature(shapes, _page(shapes, prs.slide_height), prs.slide_height) for shapes in
            (_visible(prs, slide) for slide in prs.slides)]


def _sample_issues(prs, pages, custom, agenda):
    try:
        plan = page_plan(pages) if pages else {}
    except ValueError as exc:
        return [str(exc)]
    seen = set()
    errors = []
    for i, slide in enumerate(prs.slides, 1):
        shapes = _visible(prs, slide)
        n = _page(shapes, prs.slide_height)
        if not n or n in seen:
            errors.append(f"样稿第{i}张缺少正式页码或页码重复")
            continue
        seen.add(n)
        if n == 1:
            if i != 1 or not _parts(prs, slide)[0] or any(s.name == "SlideTitle" for s in shapes):
                errors.append("样稿封面位置或标题错误")
            continue
        titles = [s.text for s in shapes if s.has_text_frame and s.name == "SlideTitle"]
        if len(titles) != 1 or not titles[0].strip():
            errors.append(f"P{n:02} 缺少唯一可见的页标题")
            continue
        text = titles[0]
        key = _key(text)
        if custom and ((n == 2 and key in OUTLINE) or
                       (n not in plan and (key in SUMMARY or key.removesuffix("リスト") in REFERENCES))):
            if NUMBER_LIKE.match(text) and (plan or key not in SUMMARY):
                errors.append(f"P{n:02} 应去掉章节编号")
            if n == 2:
                errors.extend(_page_issues(prs, slide))
                items = _agenda_items(_parts(prs, slide)[1])
                errors.extend(_agenda_errors(items, agenda))
                errors.extend(_agenda_numbers(prs, slide, items))
            continue
        match = CHAPTER_PREFIX.match(text)
        if not match or NUMBER_LIKE.match(unicodedata.normalize("NFKC", text[match.end():])):
            errors.append(f"P{n:02} 缺少章节编号或格式错误")
        elif n < 3 or (plan and plan.get(n) != int(match[1])):
            errors.append(f"P{n:02} 与目录页段不符")
    if not custom and 1 not in seen:
        errors.append("默认样稿须含封面")
    return errors


def _palette_issue(shapes, palette):
    for s in shapes:
        if s.name == "SlideTitle" or s.name.startswith("AgendaNumber_"):
            rgb = s._element.xpath(".//a:rPr/a:solidFill/a:srgbClr/@val")
            if rgb and rgb[0].upper() != palette["ink" if s.name == "SlideTitle" else "main"]:
                return True
    return False


def structural_issues(prs, *, sample=False, no_photo=False, no_table=False, chapter_pages=None,
                      palette=None, custom_sample=False, approved=None, agenda=None):
    """Samples are selections of three pages, never a short final deck."""
    slides = list(prs.slides)
    if sample and len(slides) != 3:
        return ["样稿必须正好三页"]
    if not sample and len(slides) < 5:
        return ["完整稿须含封面、第2页目录、正文、总结及末页文献"]
    problems = []
    for i, slide in enumerate(slides, 1):
        if slide._element.get("show", "1").lower() in ("0", "false", "off"):
            problems.append(f"P{i:02d} 页面被隐藏")
        shapes = _visible(prs, slide)
        if not sample and i > 1 and _page(shapes, prs.slide_height) != i:
            problems.append(f"P{i:02d} 页码缺失、重复或与实际页序不符，应为 {i}")
        if palette and _palette_issue(shapes, palette):
            problems.append(f"P{i:02d} 标题或目录颜色与已选配色不符")
        if _self_citation(slide):
            problems.append(f"P{i:02d} 删除本人原稿自引，保留真实外部出处")
        if not spoken_text(slide):
            problems.append(f"P{i:02d} 缺少日语讲稿")
    if not (sample and custom_sample):
        photos, tables = content_pages(prs, sample)
        if not no_photo and not photos:
            problems.append("正文缺少实景照片（嵌入图片，命名 Photo_地点）")
        if not no_table and not tables:
            problems.append("正文缺少有内容的可编辑原生表格")
        if sample and not no_photo and not no_table and photos and tables and len(set(photos + tables)) < 2:
            problems.append("默认样稿请分别选取照片页和表格页")
    if sample:
        return problems + _sample_issues(prs, chapter_pages, custom_sample, agenda)
    for expected in approved or []:
        n = expected["page"]
        shapes = _visible(prs, slides[n-1]) if 1 <= n <= len(slides) else []
        if (not shapes or _page(shapes, prs.slide_height) != n
                or _signature(shapes, n, prs.slide_height, legacy="chart_labels" not in expected) != expected):
            problems.append(f"P{n:02} 与已确认样稿的内容或版式不符，请核对或重新确认")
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
            problems.extend(_agenda_errors(items, agenda))
            problems.extend(_page_issues(prs, slides[1]))
            problems.extend(_chapter_issues(prs, items, chapter_pages))
    heading, body = _parts(prs, slides[-2])
    if heading not in SUMMARY or not any(body):
        problems.append("倒数第二页须有总结标题和结论内容")
    heading, body = _parts(prs, slides[-1])
    if heading.removesuffix("リスト").removesuffix("一覧") not in REFERENCES or not any(body):
        problems.append("末页须有文献标题和实际条目，无来源时明记「なし」")
    return problems


def require_structure(prs, **options):
    issues = structural_issues(prs, **options)
    if issues:
        raise ValueError(" / ".join(issues))
