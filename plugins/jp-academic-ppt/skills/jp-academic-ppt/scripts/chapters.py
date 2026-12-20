"""Chapter plans use physical slide numbers, never footer text or experiment numbers."""
import re
import unicodedata


def agenda_labels(items):
    labels = [str(item).strip() for item in items]
    if (not 3 <= len(labels) <= 5 or len(set(labels)) != len(labels)
            or any(not t or len(t.splitlines()) != 1 for t in labels)):
        raise ValueError("Use 3–5 distinct single-line agenda entries.")
    return labels


def page_plan(pages):
    """One inclusive, contiguous range per agenda item, including a listed summary."""
    plan = {}
    if not 3 <= len(pages) <= 5:
        raise ValueError("目录需有 3–5 个章节页段")
    for chapter, span in enumerate(pages, 1):
        value = unicodedata.normalize("NFKC", str(span)).strip()
        match = re.fullmatch(r"(\d{1,4})(?:\s*[-–—~〜]\s*(\d{1,4}))?", value)
        if not match:
            raise ValueError(f"无法识别章节页段 {span}")
        first, last = int(match[1]), int(match[2] or match[1])
        if first != len(plan) + 3 or last < first:
            raise ValueError(f"章节页段须从第 3 页连续覆盖，第 {chapter} 项有空缺、交叠或倒序")
        plan.update(dict.fromkeys(range(first, last + 1), chapter))
    return plan


# The space after the dot distinguishes a chapter from a decimal or a date.
CHAPTER_PREFIX = re.compile(r"^([1-5])[.] +(?=\S)")
NUMBER_LIKE = re.compile(r"^(?:第\s*\d+\s*[章節]|\d+\s*(?:[.、:)](?!\d)|[章節])|0?[1-5]\s+\S)")


def chapter_title(text, chapter):
    """Generate one prefix only. Reject conflicting manual prefixes."""
    if type(chapter) is not int or chapter not in range(1, 6) or not text.strip():
        raise ValueError("请指定有效的章节编号和页标题")
    match = CHAPTER_PREFIX.match(text)
    if match and int(match[1]) == chapter and not NUMBER_LIKE.match(unicodedata.normalize("NFKC", text[match.end():])):
        return text
    if NUMBER_LIKE.match(unicodedata.normalize("NFKC", text.strip())):
        raise ValueError(f"标题编号格式错误或与第 {chapter} 章冲突：{text}")
    return f"{chapter}. {text.strip()}"


def ranges(plan):
    """Compact the helper's page -> chapter map for the project record."""
    spans = []
    for chapter in sorted(set(plan.values())):
        nums = [n for n in plan if plan[n] == chapter]
        spans.append(f"{min(nums)}-{max(nums)}" if len(nums) > 1 else str(nums[0]))
    if page_plan(spans) != plan:
        raise ValueError("Invalid chapter plan")
    return spans
