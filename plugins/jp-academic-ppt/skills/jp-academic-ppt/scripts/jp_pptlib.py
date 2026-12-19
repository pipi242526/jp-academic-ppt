# -*- coding: utf-8 -*-
"""
jp_pptlib.py — Reusable python-pptx helper library for clean, de-AI'd Japanese academic slides.

Features:
- 12 curated low-saturation Japanese academic color palettes (01..12) + blend_white() diagram shades
- Strict East-Asian XML font binding (a:latin / a:ea / a:cs -> メイリオ) for Mac/Win parity
- Minimal header (single soft hairline, NO top-right badge) + unified footer (left citation, right plain page number)
- Zero AI-slop primitives (right-angle rects only, shadow=False, 3-line Japanese academic tables)
- Optical vertical centering helper center_y(block_h) to prevent top-heavy bottom-void slides
- Anti-distortion picture_fit (cover / contain) and native speaker notes helper
"""
import json
import math
from chapters import chapter_title, page_plan
from pathlib import Path
from PIL import Image, ImageOps
from io import BytesIO
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from lxml import etree

# ==============================================================================
# CANVAS & STAGE CONSTANTS (16:9 widescreen, cm)
# ==============================================================================
SLIDE_W   = 33.867
SLIDE_H   = 19.05
MARGIN_X  = 2.2
CW        = SLIDE_W - 2 * MARGIN_X   # 29.467 cm
HEADER_Y  = 2.55                     # Header bottom hairline
FOOTER_Y  = 17.55                    # Footer baseline top
STAGE_TOP = 2.65
STAGE_BOT = 17.20                    # Effective stage height = 14.55 cm
FONT_JA   = "メイリオ"

# ==============================================================================
# Shared with the Pillow-only sampler. Keep PALETTES compatible with older builders.
_PALETTE_FILE = Path(__file__).with_name("palettes.json")
_CATALOG = json.loads(_PALETTE_FILE.read_text(encoding="utf-8"))
PALETTES = {code: {k: v for k, v in p.items() if k not in ("tag", "bg")}
            for code, p in _CATALOG.items()}


def get_palette(code: str = "01") -> dict:
    key = str(code).strip().zfill(2)
    if key not in PALETTES:
        raise ValueError(f"Unknown palette code '{code}'. Choose 01..12.")
    return dict(PALETTES[key], bg=_CATALOG[key]["bg"])


def blend_white(hex_str: str, alpha: float) -> str:
    """Blend a hex color with pure white (alpha=1.0 -> original, alpha=0.2 -> very pale)."""
    h = hex_str.lstrip("#")
    r, g, b = (int(h[i:i+2], 16) for i in (0, 2, 4))
    nr = int(round(r * alpha + 255 * (1 - alpha)))
    ng = int(round(g * alpha + 255 * (1 - alpha)))
    nb = int(round(b * alpha + 255 * (1 - alpha)))
    return f"{nr:02X}{ng:02X}{nb:02X}"


def rgb(hex_str: str) -> RGBColor:
    return RGBColor.from_string(hex_str.lstrip("#"))


def center_y(block_h_cm: float, optical_shift_cm: float = -0.15) -> float:
    """Compute top Y (cm) to vertically center a content block inside the effective stage."""
    stage_h = STAGE_BOT - STAGE_TOP
    y = STAGE_TOP + (stage_h - block_h_cm) / 2.0 + optical_shift_cm
    return max(STAGE_TOP + 0.5, y)


# ==============================================================================
# PRESENTATION & TEXT PRIMITIVES
# ==============================================================================
def _lock_package_themes(package, font_name: str = FONT_JA):
    """Rewrite every ppt/theme/theme*.xml (slideMaster Part + notesMaster XmlPart) so PowerPoint
    NEVER falls back to 宋体 / ＭＳ Ｐゴシック / Calibri in charts, notes, or new boxes."""
    for tp in package.iter_parts():
        if "/theme/theme" not in str(tp.partname) or not str(tp.partname).endswith(".xml"):
            continue
        is_xml_part = hasattr(tp, "_element") and tp._element is not None
        root = tp._element if is_xml_part else etree.fromstring(tp.blob)
        changed = False
        for scheme_tag in ("a:majorFont", "a:minorFont"):
            node = root.find(f".//{qn(scheme_tag)}")
            if node is None:
                continue
            for tag in ("a:latin", "a:ea", "a:cs"):
                el = node.find(qn(tag))
                if el is not None and el.get("typeface") != font_name:
                    el.set("typeface", font_name)
                    changed = True
            for f_el in node.findall(qn("a:font")):
                if f_el.get("script") in ("Jpan", "Hans", "Hant") and f_el.get("typeface") != font_name:
                    f_el.set("typeface", font_name)
                    changed = True
        if changed and not is_xml_part:
            tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def set_theme_font(prs: Presentation, font_name: str = FONT_JA):
    _lock_package_themes(prs.part.package, font_name=font_name)


def init_presentation(font_name: str = FONT_JA) -> Presentation:
    prs = Presentation()
    prs.slide_width = Cm(SLIDE_W)
    prs.slide_height = Cm(SLIDE_H)
    set_theme_font(prs, font_name=font_name)
    return prs


def set_slide_bg(slide, hex_str: str = "FFFFFF"):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_str)


def _set_rpr_fonts(rPr, font_name: str = FONT_JA, lang: str = "ja-JP"):
    """Write a:latin, a:ea, a:cs + lang='ja-JP' in strict ECMA-376 child element order."""
    rPr.set("lang", lang)
    # Remove existing font children so we reinsert in exact schema order before hlinkClick/rtl/extLst
    for tag in ("a:latin", "a:ea", "a:cs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    # Find insertion point (before a:sym, a:hlinkClick, a:hlinkMouseOver, a:rtl, a:extLst)
    after_tags = {qn("a:sym"), qn("a:hlinkClick"), qn("a:hlinkMouseOver"), qn("a:rtl"), qn("a:extLst")}
    ins_idx = len(rPr)
    for i, ch in enumerate(rPr):
        if ch.tag in after_tags:
            ins_idx = i
            break
    for offset, tag in enumerate(("a:latin", "a:ea", "a:cs")):
        el = etree.Element(qn(tag))
        el.set("typeface", font_name)
        rPr.insert(ins_idx + offset, el)


def apply_font(run, size_pt: float, bold: bool = False, color: str = "2B333E",
               italic: bool = False, font_name: str = FONT_JA, lang: str = "ja-JP"):
    f = run.font
    f.name = font_name
    f.size = Pt(size_pt)
    f.bold = bold
    f.italic = italic
    f.color.rgb = rgb(color)
    rPr = run._r.get_or_add_rPr()
    _set_rpr_fonts(rPr, font_name=font_name, lang=lang)


def _append_br_with_rpr(p, size_pt: float, bold: bool = False, color: str = "2B333E",
                        italic: bool = False, font_name: str = FONT_JA, lang: str = "ja-JP"):
    """Append a schema-valid OOXML soft line break (<a:br><a:rPr .../></a:br>) so PowerPoint
    NEVER treats \\n inside <a:t> as a hard paragraph break that injects space_after mid-paragraph."""
    br = etree.SubElement(p._p, qn("a:br"))
    rPr = etree.SubElement(br, qn("a:rPr"))
    rPr.set("lang", lang)
    rPr.set("sz", str(int(round(size_pt * 100))))
    rPr.set("b", "1" if bold else "0")
    rPr.set("i", "1" if italic else "0")
    sf = etree.SubElement(rPr, qn("a:solidFill"))
    clr = etree.SubElement(sf, qn("a:srgbClr"))
    clr.set("val", color.lstrip("#"))
    _set_rpr_fonts(rPr, font_name=font_name, lang=lang)
    return br


def lock_chart_fonts(chart, font_name: str = FONT_JA, lang: str = "ja-JP"):
    """Force a:latin, a:ea, a:cs = font_name and lang='ja-JP' on EVERY text element inside a chart XML
    (legend, category axis, value axis, data labels, title, and root chartSpace/txPr).
    Eliminates PowerPoint falling back to 宋体 / ＭＳ Ｐゴシック on CJK chart labels."""
    cs = chart._chartSpace
    # Ensure root c:txPr exists with locked font
    root_txPr = cs.find(qn("c:txPr"))
    if root_txPr is None:
        root_txPr = etree.SubElement(cs, qn("c:txPr"))
        etree.SubElement(root_txPr, qn("a:bodyPr"))
        etree.SubElement(root_txPr, qn("a:lstStyle"))
        p = etree.SubElement(root_txPr, qn("a:p"))
        pPr = etree.SubElement(p, qn("a:pPr"))
        etree.SubElement(pPr, qn("a:defRPr"))
    for d in cs.findall(f".//{qn('a:defRPr')}"):
        _set_rpr_fonts(d, font_name=font_name, lang=lang)
    for ep in cs.findall(f".//{qn('a:endParaRPr')}"):
        _set_rpr_fonts(ep, font_name=font_name, lang=lang)


def _est_meiryo_label_w_cm(text: str, size_pt: float, bold: bool = True) -> float:
    """Conservative width estimate (cm) for a chart data label in Meiryo (+8% Mac CoreText safety margin)."""
    em = sum(
        0.32 if ch in ".,:" else (0.95 if ch == "%" else (0.64 if ord(ch) < 128 else 1.04))
        for ch in text
    )
    if bold:
        em *= 1.04
    return em * size_pt * 0.0352778 * 1.08


def style_chart_minimal(chart, pal: dict, vmax: float, chart_width_cm: float = 18.6,
                        num_fmt: str = '0.0"%"', show_legend: bool = True,
                        major_unit: float = None, label_pt: float = None,
                        cat_pt: float = None, val_pt: float = 12.0, legend_pt: float = 13.0,
                        font_name: str = FONT_JA):
    """Apply calm 2D de-AI'd styling + strict East-Asian font locking + anti-collision bar spacing
    and auto-fitted data-label sizing to any native PowerPoint embedded Excel column chart."""
    from pptx.enum.chart import XL_LEGEND_POSITION, XL_LABEL_POSITION

    chart.has_title = False
    plot = chart.plots[0]
    series_list = list(plot.series)
    cats = [str(c.label) for c in plot.categories]
    n_ser = max(1, len(series_list))
    n_cat = max(1, len(cats))

    # Anti-collision clustered column bar geometry
    if n_ser >= 2:
        plot.gap_width = 65      # Crisp cluster separation
        plot.overlap = -22       # 22% bar-width air gap BETWEEN paired bars -> prevents label collision!
    else:
        plot.gap_width = 95
        plot.overlap = 0

    # Compute real bar width & center-to-center distance (cm) to auto-fit data-label & category-axis sizes
    plot_w_cm = chart_width_cm * 0.86
    slot_w_cm = plot_w_cm / n_cat
    overlap_gap_ratio = max(0.0, -plot.overlap / 100.0)
    units_per_slot = n_ser + max(0, n_ser - 1) * overlap_gap_ratio + (plot.gap_width / 100.0)
    bar_w_cm = slot_w_cm / units_per_slot
    inter_gap_cm = bar_w_cm * overlap_gap_ratio
    center_dist_cm = bar_w_cm + inter_gap_cm

    # Build representative formatted sample labels from actual chart values
    sample_labels = []
    suffix = ""
    if '"' in num_fmt:
        parts = num_fmt.split('"')
        if len(parts) >= 2:
            suffix = parts[1]
    decimals = 1 if "0.0" in num_fmt else 0
    for ser in series_list:
        for v in ser.values:
            if v is not None:
                sample_labels.append(f"{float(v):.{decimals}f}{suffix}")
    longest_lbl = max(sample_labels, key=len) if sample_labels else "99.9%"

    # Auto-fit data label font size so label fits cleanly inside bar width (never touches neighbor bar or label!)
    if label_pt is None:
        chosen_lbl_pt = 13.5 if n_ser == 1 else 12.0
        for cand in (13.5, 13.0, 12.0, 11.5, 11.0, 10.5, 10.0, 9.5):
            if cand > chosen_lbl_pt:
                continue
            lw = _est_meiryo_label_w_cm(longest_lbl, cand, bold=True)
            if n_ser == 1:
                if lw <= bar_w_cm * 1.15:
                    chosen_lbl_pt = cand
                    break
            else:
                if lw <= bar_w_cm * 0.96 and (lw + 0.30) <= center_dist_cm:
                    chosen_lbl_pt = cand
                    break
        else:
            chosen_lbl_pt = 9.5
        label_pt = chosen_lbl_pt

    # Auto-fit category axis font size so adjacent category names never crowd each other
    if cat_pt is None:
        longest_cat_line = max((line for c in cats for line in c.split("\n")), key=len, default="")
        chosen_cat_pt = 13.5
        for cand in (13.5, 13.0, 12.5, 12.0, 11.5, 11.0):
            cw_est = _est_meiryo_label_w_cm(longest_cat_line, cand, bold=False)
            if cw_est <= slot_w_cm * 0.88:
                chosen_cat_pt = cand
                break
        else:
            chosen_cat_pt = 11.0
        cat_pt = chosen_cat_pt

    # Legend
    chart.has_legend = show_legend
    if show_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.name = font_name
        chart.legend.font.size = Pt(legend_pt)
        chart.legend.font.color.rgb = rgb(pal["sub"])

    # Value axis (strictly starts at 0)
    va = chart.value_axis
    va.minimum_scale = 0.0
    va.maximum_scale = float(vmax)
    if major_unit is not None:
        va.major_unit = float(major_unit)
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb(pal["rule"])
    va.major_gridlines.format.line.width = Pt(0.5)
    va.format.line.fill.background()
    va.tick_labels.font.name = font_name
    va.tick_labels.font.size = Pt(val_pt)
    va.tick_labels.font.color.rgb = rgb(pal["sub"])

    # Category axis
    ca = chart.category_axis
    ca.format.line.color.rgb = rgb(pal["main"])
    ca.format.line.width = Pt(1.0)
    ca.tick_labels.font.name = font_name
    ca.tick_labels.font.size = Pt(cat_pt)
    ca.tick_labels.font.color.rgb = rgb(pal["ink"])

    # Data labels
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.number_format = num_fmt
    dl.font.name = font_name
    dl.font.size = Pt(label_pt)
    dl.font.bold = True
    dl.font.color.rgb = rgb(pal["ink"])
    # Disable stray leader lines on bar labels
    dl_el = dl._element
    sll = dl_el.find(qn("c:showLeaderLines"))
    if sll is not None:
        sll.set("val", "0")

    # Remove default chart outer border & background fill
    cs = chart._chartSpace
    spPr = cs.find(qn("c:spPr"))
    if spPr is None:
        spPr = etree.SubElement(cs, qn("c:spPr"))
    for tag in ("a:ln", "a:solidFill", "a:noFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    etree.SubElement(spPr, qn("a:noFill"))
    ln = etree.SubElement(spPr, qn("a:ln"))
    etree.SubElement(ln, qn("a:noFill"))

    # CRITICAL: Lock a:latin + a:ea + a:cs = font_name + lang='ja-JP' on EVERY chart text element!
    lock_chart_fonts(chart, font_name=font_name)
    return {"bar_w_cm": bar_w_cm, "inter_gap_cm": inter_gap_cm, "label_pt": label_pt, "cat_pt": cat_pt}


def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=0.75, dash=False, name=None):
    """Right-angle rectangle ONLY (anti-AI-slop: never roundRect, never shadow)."""
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    if name:
        shp.name = name
    if fill:
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(fill)
    else:
        shp.fill.background()
    if line:
        shp.line.color.rgb = rgb(line)
        shp.line.width = Pt(line_w)
        if dash:
            shp.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_line(slide, x1, y1, x2, y2, color="DCE4EC", width_pt=0.75, dash=False, name=None):
    conn = slide.shapes.add_connector(1, Cm(x1), Cm(y1), Cm(x2), Cm(y2))
    if name:
        conn.name = name
    conn.line.color.rgb = rgb(color)
    conn.line.width = Pt(width_pt)
    if dash:
        conn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    conn.shadow.inherit = False
    return conn


def add_freeform_polygon(slide, pts_cm, fill_hex, line_hex=None, line_w=0.75, name=None):
    x0, y0 = pts_cm[0]
    fb = slide.shapes.build_freeform(Cm(x0), Cm(y0))
    fb.add_line_segments([(Cm(x), Cm(y)) for x, y in pts_cm[1:]], close=True)
    shp = fb.convert_to_shape()
    if name:
        shp.name = name
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill_hex)
    if line_hex:
        shp.line.color.rgb = rgb(line_hex)
        shp.line.width = Pt(line_w)
    else:
        shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def add_textbox(slide, x, y, w, h, paragraphs, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
                margin_lr=0.05, margin_tb=0.04, name=None, font_name=FONT_JA):
    tb = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Cm(margin_lr)
    tf.margin_right = Cm(margin_lr)
    tf.margin_top = Cm(margin_tb)
    tf.margin_bottom = Cm(margin_tb)
    tf.vertical_anchor = anchor

    for idx, pspec in enumerate(paragraphs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = pspec.get("align", align)
        p.line_spacing = pspec.get("line_spacing", 1.2)
        p.space_after = Pt(pspec.get("space_after", 4))
        if pspec.get("space_before"):
            p.space_before = Pt(pspec["space_before"])
        if pspec.get("left_indent_cm"):
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(int(Cm(pspec["left_indent_cm"]))))
        if pspec.get("hanging_cm"):
            hc = pspec["hanging_cm"]
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(int(Cm(hc))))
            pPr.set("indent", str(int(-Cm(hc))))
        for seg in pspec["runs"]:
            txt = seg[0]
            sz = seg[1]
            bd = seg[2] if len(seg) > 2 else False
            col = seg[3] if len(seg) > 3 else "2B333E"
            it = seg[4] if len(seg) > 4 else False
            parts = str(txt).split("\n")
            for pi, part in enumerate(parts):
                if pi > 0:
                    _append_br_with_rpr(p, sz, bold=bd, color=col, italic=it, font_name=font_name)
                if part:
                    r = p.add_run()
                    r.text = part
                    apply_font(r, sz, bold=bd, color=col, italic=it, font_name=font_name)
    return tb


def add_header(slide, title: str, page_num: int, pal: dict, citation: str = None, title_pt: float = 28):
    """Standard Japanese minimal header (no top-right badge) + unified bottom footer (left citation, right plain page)."""
    prs = slide.part.package.presentation_part.presentation
    chapter = getattr(prs, "_jp_chapters", {}).get(page_num)
    if chapter is not None:
        title = chapter_title(title, chapter)
    set_slide_bg(slide, pal["bg"])
    add_textbox(
        slide, MARGIN_X, 0.85, CW, 1.55,
        [{"runs": [(title, title_pt, True, pal["ink"])], "line_spacing": 1.1, "space_after": 0}],
        anchor=MSO_ANCHOR.MIDDLE, name="SlideTitle"
    )
    add_line(slide, MARGIN_X, HEADER_Y, SLIDE_W - MARGIN_X, HEADER_Y, color=pal["rule"], width_pt=1.0, name="HeaderRule")
    if citation:
        add_textbox(
            slide, MARGIN_X, FOOTER_Y, CW - 3.0, 0.8,
            [{"runs": [(citation, 13, False, pal["sub"])], "align": PP_ALIGN.LEFT, "space_after": 0}],
            anchor=MSO_ANCHOR.BOTTOM, name="SlideCitation"
        )
    add_textbox(
        slide, SLIDE_W - MARGIN_X - 2.5, FOOTER_Y, 2.5, 0.8,
        [{"runs": [(str(page_num), 13, False, pal["sub"])], "align": PP_ALIGN.RIGHT, "space_after": 0}],
        anchor=MSO_ANCHOR.BOTTOM, name="PageNumber"
    )


def add_callout(slide, x, y, w, h, paragraphs: list, pal: dict, *,
                fill: str = None, border: str = None, border_w: float = 1.25,
                pad_x: float = 0.8, pad_y: float = 0.45, anchor=MSO_ANCHOR.MIDDLE,
                align=PP_ALIGN.LEFT, name: str = "Callout", font_name: str = FONT_JA):
    """Single self-contained filled/bordered textbox (right-angle, shadowless) so click animations
    reveal BOTH background and text cleanly without leaving an empty backdrop box visible beforehand."""
    tb = add_textbox(slide, x, y, w, h, paragraphs, anchor=anchor, align=align, name=name, font_name=font_name)
    fill_hex = pal["tint"] if fill is None else fill
    if fill_hex:
        tb.fill.solid()
        tb.fill.fore_color.rgb = rgb(fill_hex)
    else:
        tb.fill.background()
    if border:
        tb.line.color.rgb = rgb(border)
        tb.line.width = Pt(border_w)
    else:
        tb.line.fill.background()
    tb.shadow.inherit = False
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = Cm(pad_x)
    tf.margin_top = tf.margin_bottom = Cm(pad_y)
    return tb


def _prepare_image_source(path, crop=None):
    """Load an image, normalize EXIF orientation, and optionally apply normalized (top, bottom, left, right) crop.
    Returns (source_for_pptx, width_px, height_px)."""
    if crop is not None:
        if not isinstance(crop, dict):
            raise ValueError("crop must be a dict with optional top/bottom/left/right ratios")
        top = float(crop.get("top", 0.0))
        bottom = float(crop.get("bottom", 0.0))
        left = float(crop.get("left", 0.0))
        right = float(crop.get("right", 0.0))
        if min(top, bottom, left, right) < 0 or top + bottom >= 0.85 or left + right >= 0.85:
            raise ValueError("Invalid crop ratios; keep each >= 0 and opposite sum < 0.85")
    else:
        top = bottom = left = right = 0.0

    with Image.open(path) as im:
        needs_transpose = im.getexif().get(274, 1) in range(2, 9)
        needs_crop = any(v > 0 for v in (top, bottom, left, right))
        if needs_transpose or needs_crop:
            work = ImageOps.exif_transpose(im) if needs_transpose else im.copy()
            iw, ih = work.size
            if needs_crop:
                l_px = int(round(iw * left))
                t_px = int(round(ih * top))
                r_px = max(l_px + 1, int(round(iw * (1.0 - right))))
                b_px = max(t_px + 1, int(round(ih * (1.0 - bottom))))
                work = work.crop((l_px, t_px, r_px, b_px))
                iw, ih = work.size
            buf = BytesIO()
            fmt = "JPEG" if work.mode == "RGB" else "PNG"
            if fmt == "JPEG":
                work.save(buf, format="JPEG", quality=92)
            else:
                work.save(buf, format="PNG")
            buf.seek(0)
            return buf, iw, ih
        iw, ih = im.size
        return str(path), iw, ih


def _add_cover_credit(slide, x, y, w, credit_text: str, pal: dict, subject: str, align=PP_ALIGN.LEFT):
    """Discreet 8.5pt photo credit on covers (omitted when credit is None/blank for user's own photos)."""
    if not credit_text or not str(credit_text).strip():
        return None
    lines = len(str(credit_text).strip().split("\n"))
    h = 0.45 * lines + 0.14
    return add_textbox(
        slide, x, y, w, h,
        [{"runs": [(str(credit_text).strip(), 8.5, False, blend_white(pal["sub"], 0.82))],
          "align": align, "line_spacing": 1.15, "space_after": 0}],
        name=f"PhotoCredit_{subject}"
    )


def add_cover(prs: Presentation, title_lines: list, meta_lines: list, pal: dict, notes: str = None, *,
              photo=None, photo_subject: str = "表紙", credit: str = None,
              photo_layout: str = "auto", crop: dict = None, alt: str = None):
    """Pure white minimalist Japanese academic cover with optional smart orientation-aware photo framing.
    photo_layout='auto' places landscape photos (ratio>=1.25) as a full-bleed top panorama and portrait/square
    photos (ratio<1.25) as a tall right editorial panel. Explicit 'top'|'bottom'|'right'|'left' are also supported."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, "FFFFFF")

    if photo is None:
        title_paras = [
            {"runs": [(t, 38, True, pal["ink"])], "line_spacing": 1.15, "space_after": 12 if i < len(title_lines) - 1 else 0}
            for i, t in enumerate(title_lines)
        ]
        meta_h = max(4.2, len(meta_lines) * 1.25 + 0.6)
        meta_y = min(12.2, max(10.6, SLIDE_H - 1.5 - meta_h))
        title_y = min(5.2, max(3.6, meta_y - 6.6))
        add_textbox(slide, MARGIN_X + 0.4, title_y, 28.0, 5.4, title_paras, name="CoverTitle")
        meta_paras = []
        for i, m in enumerate(meta_lines):
            is_last = (i == len(meta_lines) - 1)
            meta_paras.append({
                "runs": [(m, 21, is_last, pal["main"] if is_last else pal["sub"])],
                "line_spacing": 1.2, "space_after": 0 if is_last else 8
            })
        add_textbox(slide, MARGIN_X + 0.4, meta_y, 26.0, meta_h, meta_paras, name="CoverAuthor")
        if notes:
            add_notes(slide, notes)
        return slide

    if photo_layout not in ("auto", "top", "bottom", "right", "left"):
        raise ValueError("photo_layout must be 'auto', 'top', 'bottom', 'right', or 'left'")

    src, iw, ih = _prepare_image_source(photo, crop=crop)
    ratio = iw / max(1, ih)
    chosen = ("top" if ratio >= 1.25 else "right") if photo_layout == "auto" else photo_layout

    if chosen in ("top", "bottom"):
        hero_h = 10.0
        hero_y = 0.0 if chosen == "top" else (SLIDE_H - hero_h)
        pic = picture_fit(slide, src, 0.0, hero_y, SLIDE_W, hero_h, mode="cover", name=f"Photo_{photo_subject}")
        pic._element.nvPicPr.cNvPr.set("descr", alt or photo_subject)
        if credit and str(credit).strip():
            cy = (hero_h + 0.14) if chosen == "top" else (hero_y - 0.58)
            _add_cover_credit(slide, MARGIN_X, cy, CW, credit, pal, photo_subject, align=PP_ALIGN.RIGHT)

        stage_top = (hero_h + 1.1) if chosen == "top" else 1.2
        title_sz = 34 if len(title_lines) == 1 else 30
        title_h = 2.0 if len(title_lines) == 1 else 3.2
        title_paras = [
            {"runs": [(t, title_sz, True, pal["ink"])], "line_spacing": 1.15, "space_after": 8 if i < len(title_lines) - 1 else 0}
            for i, t in enumerate(title_lines)
        ]
        add_textbox(slide, MARGIN_X, stage_top, CW, title_h, title_paras, anchor=MSO_ANCHOR.MIDDLE, name="CoverTitle")
        rule_y = stage_top + title_h + 0.35
        add_line(slide, MARGIN_X, rule_y, SLIDE_W - MARGIN_X, rule_y, pal["rule"], 1.0, name="CoverRule")

        meta_y = rule_y + 0.45
        if len(meta_lines) >= 3:
            split = len(meta_lines) // 2
            left_m, right_m = meta_lines[:split], meta_lines[split:]
            add_textbox(
                slide, MARGIN_X, meta_y, 14.5, 2.8,
                [{"runs": [(m, 18.5, False, pal["sub"])], "line_spacing": 1.25, "space_after": 6 if i < len(left_m) - 1 else 0}
                 for i, m in enumerate(left_m)],
                name="CoverCourse"
            )
            add_textbox(
                slide, SLIDE_W - MARGIN_X - 14.5, meta_y, 14.5, 2.8,
                [{"runs": [(m, 20.0 if i == len(right_m) - 1 else 18.5, i == len(right_m) - 1,
                            pal["main"] if i == len(right_m) - 1 else pal["sub"])],
                  "align": PP_ALIGN.RIGHT, "line_spacing": 1.25, "space_after": 6 if i < len(right_m) - 1 else 0}
                 for i, m in enumerate(right_m)],
                name="CoverAuthor"
            )
        else:
            add_textbox(
                slide, MARGIN_X, meta_y, CW, 2.8,
                [{"runs": [(m, 20.0 if i == len(meta_lines) - 1 else 18.5, i == len(meta_lines) - 1,
                            pal["main"] if i == len(meta_lines) - 1 else pal["sub"])],
                  "line_spacing": 1.25, "space_after": 6 if i < len(meta_lines) - 1 else 0}
                 for i, m in enumerate(meta_lines)],
                name="CoverAuthor"
            )
    else:
        # 'right' or 'left' tall editorial split (ideal for portrait or square photos)
        has_credit = bool(credit and str(credit).strip())
        credit_reserve = (0.48 * len(str(credit).strip().split("\n")) + 0.16) if has_credit else 0.0
        photo_w = 11.4 if ratio < 0.85 else 13.4
        photo_h = 16.0 - credit_reserve
        photo_y = 1.5
        if chosen == "right":
            photo_x = SLIDE_W - 1.8 - photo_w
            text_x = MARGIN_X + 0.2
            text_w = photo_x - text_x - 1.2
        else:
            photo_x = 1.8
            text_x = photo_x + photo_w + 1.4
            text_w = SLIDE_W - MARGIN_X - text_x

        fit_mode = "contain" if ratio < 0.85 else "cover"
        pic = picture_fit(slide, src, photo_x, photo_y, photo_w, photo_h, mode=fit_mode, name=f"Photo_{photo_subject}")
        pic._element.nvPicPr.cNvPr.set("descr", alt or photo_subject)
        if has_credit:
            _add_cover_credit(
                slide, pic.left / 360000.0, (pic.top + pic.height) / 360000.0 + 0.08,
                pic.width / 360000.0, credit, pal, photo_subject, align=PP_ALIGN.LEFT
            )

        title_paras = [
            {"runs": [(t, 34, True, pal["ink"])], "line_spacing": 1.18, "space_after": 12 if i < len(title_lines) - 1 else 0}
            for i, t in enumerate(title_lines)
        ]
        add_textbox(slide, text_x, 3.8, text_w, 5.6, title_paras, name="CoverTitle")
        meta_h = max(4.2, len(meta_lines) * 1.2 + 0.6)
        meta_y = min(11.4, max(10.2, SLIDE_H - 2.0 - meta_h))
        add_textbox(
            slide, text_x, meta_y, text_w, meta_h,
            [{"runs": [(m, 20.5 if i == len(meta_lines) - 1 else 19.5, i == len(meta_lines) - 1,
                        pal["main"] if i == len(meta_lines) - 1 else pal["sub"])],
              "line_spacing": 1.25, "space_after": 0 if i == len(meta_lines) - 1 else 8}
             for i, m in enumerate(meta_lines)],
            name="CoverAuthor"
        )

    if notes:
        add_notes(slide, notes)
    return slide


def add_agenda(prs, items, pal, notes, *, pages=None):
    """Render chapter numbers and titles only. Use pages for automatic body numbering, without a visible page column."""
    if len(prs.slides) != 1:
        raise ValueError("Add the agenda immediately after the cover.")
    labels = [str(item).strip() for item in items]
    if (
        not 3 <= len(labels) <= 5
        or len(set(labels)) != len(labels)
        or any(not t or len(t.splitlines()) != 1 for t in labels)
    ):
        raise ValueError("Use 3–5 distinct single-line agenda entries.")
    if pages is not None and len(pages) != len(labels):
        raise ValueError("Supply one page label per entry.")
    if not notes or not notes.strip():
        raise ValueError("Explain the flow of the talk in the notes.")
    if pages is not None:
        prs._jp_chapters = page_plan(pages)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_header(slide, "目次", 2, pal)
    gap = min(3.35, 11.8 / len(labels))
    top = center_y(gap * len(labels))
    # Short titles breathe as a centered block. Longer ones use the available width.
    label_width = min(CW - 2.8, max(13, 1.0 * max(map(len, labels)) + 1.2))
    left = (SLIDE_W - (2.8 + label_width)) / 2
    for i, label in enumerate(labels):
        y = top + (i + 0.5) * gap - 1
        for text, x, w, size, color, role in (
            (f"{i + 1:02d}", left, 2.4, 29, pal["main"], "Number"),
            (label, left + 2.8, label_width, 25, pal["ink"], "Item"),
        ):
            add_textbox(
                slide, x, y, w, 2,
                [{"runs": [(text, size, True, color)], "space_after": 0, "line_spacing": 1.1}],
                anchor=MSO_ANCHOR.MIDDLE, name=f"Agenda{role}_{i + 1}"
            )
    add_notes(slide, notes)
    return slide


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None):
    tcPr = cell._tc.get_or_add_tcPr()
    # DrawingML requires lnL, lnR, lnT, lnB in that order before the cell fill.
    for pos, (side, spec) in enumerate((("lnL", left), ("lnR", right), ("lnT", top), ("lnB", bottom))):
        existing = tcPr.find(qn(f"a:{side}"))
        if existing is not None:
            tcPr.remove(existing)
        ln = etree.Element(qn(f"a:{side}"))
        tcPr.insert(pos, ln)
        if spec is None:
            etree.SubElement(ln, qn("a:noFill"))
        else:
            color_hex, width_pt = spec
            ln.set("w", str(int(width_pt * 12700)))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            sf = etree.SubElement(ln, qn("a:solidFill"))
            clr = etree.SubElement(sf, qn("a:srgbClr"))
            clr.set("val", color_hex)


def add_three_line_table(slide, x, y, w, rows_data, col_widths, row_heights, pal: dict,
                         header_pt=19, body_pt=19, name="ThreeLineTable", *, numeric_columns=(), striped: bool = True):
    """Japanese academic three-line table (三線表: zero vertical gridlines, calm tinted header,
    optional subtle alternating zebra bands with shared lnT/lnB hairlines for classroom legibility)."""
    nr, nc = len(rows_data), len(rows_data[0])
    total_h = sum(row_heights)
    shp = slide.shapes.add_table(nr, nc, Cm(x), Cm(y), Cm(w), Cm(total_h))
    shp.name = name
    tbl = shp.table
    tblPr = tbl._tbl.tblPr
    st = tblPr.find(qn("a:tableStyleId"))
    if st is not None:
        tblPr.remove(st)
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = Cm(cw)
    for ri, rh in enumerate(row_heights):
        tbl.rows[ri].height = Cm(rh)

    bg_hex = pal.get("bg", "FFFFFF").lstrip("#").upper()
    hdr_fill = blend_white(pal["main"], 0.14) if striped else pal["tint"]
    row_light = "FFFFFF" if (striped and bg_hex != "FFFFFF") else pal["bg"]
    row_alt = pal["tint"] if (striped and bg_hex == "FFFFFF") else blend_white(pal["main"], 0.07)

    for r in range(nr):
        for c in range(nc):
            cell = tbl.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Cm(0.4)
            cell.margin_top = cell.margin_bottom = Cm(0.25)
            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = rgb(hdr_fill)
                set_cell_borders(cell, top=(pal["main"], 1.5), bottom=(pal["main"], 1.0))
            else:
                cell.fill.fore_color.rgb = rgb(row_alt if (striped and r % 2 == 0) else row_light)
                top_bd = (pal["main"], 1.0) if r == 1 else (pal["rule"], 0.75)
                bot_bd = (pal["main"], 1.5) if r == nr - 1 else (pal["rule"], 0.75)
                set_cell_borders(cell, top=top_bd, bottom=bot_bd)
            tf = cell.text_frame
            tf.word_wrap = True
            lines = str(rows_data[r][c]).split("\n")
            for li, ltxt in enumerate(lines):
                p = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.RIGHT if c in numeric_columns else PP_ALIGN.LEFT
                p.line_spacing = 1.25
                p.space_after = Pt(5 if li < len(lines) - 1 else 0)
                run = p.add_run()
                run.text = ltxt
                if r == 0:
                    apply_font(run, header_pt, bold=True, color=pal["main"])
                elif c == 0 and li == 0:
                    apply_font(run, body_pt + 1, bold=True, color=pal["ink"])
                elif c == 0 and li > 0:
                    apply_font(run, max(15, body_pt - 3), bold=False, color=pal["sub"])
                else:
                    apply_font(run, body_pt, bold=False, color=pal["ink"])
    return shp


def picture_fit(slide, path, x, y, w, h, mode: str = "contain", name=None, *, crop: dict = None):
    """Insert an image with strict aspect-ratio preservation (never stretched), EXIF rotation, and optional crop."""
    src, iw, ih = _prepare_image_source(path, crop=crop)
    box_ratio = w / h
    img_ratio = iw / ih
    if mode == "contain":
        if img_ratio > box_ratio:
            nw, nh = w, w / img_ratio
        else:
            nw, nh = h * img_ratio, h
        pic = slide.shapes.add_picture(src, Cm(x + (w - nw) / 2), Cm(y + (h - nh) / 2), Cm(nw), Cm(nh))
    else:
        pic = slide.shapes.add_picture(src, Cm(x), Cm(y), Cm(w), Cm(h))
        if img_ratio > box_ratio:
            c = (1 - box_ratio / img_ratio) / 2
            pic.crop_left = pic.crop_right = c
        else:
            c = (1 - img_ratio / box_ratio) / 2
            pic.crop_top = pic.crop_bottom = c
    if name:
        pic.name = name
    return pic


def add_photo(slide, path, x, y, w, h, subject, credit, pal, *,
              caption: str = None, mode: str = "contain", crop: dict = None, alt: str = None):
    """Fit a photo plus optional figure caption and optional external credit inside one box (cm).
    Pass credit=None or '' for author-shot fieldwork photos to omit external photo attribution cleanly."""
    if not subject or not str(subject).strip():
        raise ValueError("Provide a photo subject.")
    if mode not in ("contain", "cover"):
        raise ValueError("Choose contain or cover")
    credit_clean = str(credit).strip() if credit else ""
    caption_clean = str(caption).strip() if caption else ""
    credit_lines = len(credit_clean.split("\n")) if credit_clean else 0
    reserve = (0.62 if caption_clean else 0.0) + ((0.46 * credit_lines + 0.14) if credit_clean else (0.12 if caption_clean else 0.0))
    if h <= reserve + 0.4:
        raise ValueError("Box height is too small for the photo and caption.")
    pic = picture_fit(slide, path, x, y, w, h - reserve, mode=mode, name=f"Photo_{subject}", crop=crop)
    pic._element.nvPicPr.cNvPr.set("descr", alt or subject)
    paras = []
    if caption_clean:
        paras.append({"runs": [(caption_clean, 13.5, True, pal["sub"])], "line_spacing": 1.12, "space_after": 2 if credit_clean else 0})
    if credit_clean:
        paras.append({"runs": [(credit_clean, 8.5, False, blend_white(pal["sub"], 0.82))], "line_spacing": 1.15, "space_after": 0})
    if paras:
        pic_left_cm = pic.left / 360000.0
        pic_bot_cm = (pic.top + pic.height) / 360000.0
        pic_w_cm = pic.width / 360000.0
        add_textbox(
            slide, pic_left_cm, pic_bot_cm + 0.08, pic_w_cm, max(0.68, reserve),
            paras, name=f"PhotoCredit_{subject}", align=PP_ALIGN.LEFT
        )
    return pic


def add_notes(slide, text: str, font_name: str = FONT_JA):
    tf = slide.notes_slide.notes_text_frame
    _lock_package_themes(slide.part.package, font_name=font_name)
    tf.clear()
    lines = text.strip().split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        r = p.add_run()
        r.text = line
        apply_font(r, 12, bold=False, color="262A2E", font_name=font_name)


def add_click_animation(slide, shape, effect: str = "fade", is_graphic: bool = False):
    """
    Attach a valid PowerPoint OOXML click-triggered entrance animation ('fade' or 'appear')
    to one shape on a slide (supports textboxes, shapes, pictures, and native Excel charts).
    """
    if effect not in ("fade", "appear") or shape.part is not slide.part:
        raise ValueError("Use fade or appear and a target on the same slide.")
    is_graphic = is_graphic or shape.has_chart or shape.has_table
    spid = str(shape.shape_id)
    P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    preset_id = "10" if effect == "fade" else "1"
    anim_effect_xml = (
        f'<p:animEffect transition="in" filter="fade">'
        f'  <p:cBhvr><p:cTn id="7" dur="500"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr>'
        f'</p:animEffect>'
        if effect == "fade" else ""
    )
    # A whole-shape target needs the default build. allAtOnce can reveal text before click on Mac.
    bld_xml = (
        f'<p:bldGraphic spid="{spid}" grpId="0"><p:bldAsOne/></p:bldGraphic>'
        if is_graphic else
        f'<p:bldP spid="{spid}" grpId="0"/>'
    )
    timing_xml = f'''
    <p:timing xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
      <p:tnLst>
        <p:par>
          <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
            <p:childTnLst>
              <p:seq concurrent="1" nextAc="seek">
                <p:cTn id="2" dur="indefinite" nodeType="mainSeq">
                  <p:childTnLst>
                    <p:par>
                      <p:cTn id="3" fill="hold">
                        <p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>
                        <p:childTnLst>
                          <p:par>
                            <p:cTn id="4" fill="hold">
                              <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                              <p:childTnLst>
                                <p:par>
                                  <p:cTn id="5" presetID="{preset_id}" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">
                                    <p:stCondLst><p:cond delay="0"/></p:stCondLst>
                                    <p:childTnLst>
                                      <p:set>
                                        <p:cBhvr>
                                          <p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>
                                          <p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>
                                          <p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
                                        </p:cBhvr>
                                        <p:to><p:strVal val="visible"/></p:to>
                                      </p:set>
                                      {anim_effect_xml}
                                    </p:childTnLst>
                                  </p:cTn>
                                </p:par>
                              </p:childTnLst>
                            </p:cTn>
                          </p:par>
                        </p:childTnLst>
                      </p:cTn>
                    </p:par>
                  </p:childTnLst>
                </p:cTn>
                <p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>
                <p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>
              </p:seq>
            </p:childTnLst>
          </p:cTn>
        </p:par>
      </p:tnLst>
      <p:bldLst>{bld_xml}</p:bldLst>
    </p:timing>
    '''
    sld_el = slide._element
    old = sld_el.find(f"{{{P_NS}}}timing")
    new = etree.fromstring(timing_xml)
    if old is None:
        ext = sld_el.find(qn("p:extLst"))
        sld_el.insert(sld_el.index(ext) if ext is not None else len(sld_el), new)
        return

    # Preserve earlier effects. Never replace an unfamiliar timing tree.
    seq = ".//" + qn("p:cTn") + "[@nodeType='mainSeq']/" + qn("p:childTnLst")
    target = old.find(seq)
    builds = old.find(qn("p:bldLst"))
    if target is None or builds is None:
        raise ValueError("Unsupported existing animation sequence; original timing preserved.")
    if any(node.get("spid") == spid for node in old.iter(qn("p:spTgt"))):
        raise ValueError("This shape already has an animation.")
    group = new.find(seq)[0]
    next_id = 1 + max(int(node.get("id")) for node in old.iter(qn("p:cTn")))
    for i, node in enumerate(group.iter(qn("p:cTn")), next_id):
        node.set("id", str(i))
    target.append(group)
    builds.append(new.find(qn("p:bldLst"))[0])


def est_lines(text: str, width_cm: float, size_pt: float) -> int:
    em = sum(0.58 if ord(ch) < 128 else 1.04 for ch in text)
    per_line = max(1.0, (width_cm - 0.15) / (size_pt * 0.0353 * 1.05))
    return max(1, math.ceil(em / per_line))


def est_h(lines: list, width_cm: float, size_pt: float, line_spacing: float = 1.2, space_after_pt: float = 6) -> float:
    n = sum(est_lines(t, width_cm, size_pt) for t in lines)
    return n * size_pt * 0.0353 * 1.25 * line_spacing + max(0, len(lines) - 1) * space_after_pt * 0.0353 + 0.2
