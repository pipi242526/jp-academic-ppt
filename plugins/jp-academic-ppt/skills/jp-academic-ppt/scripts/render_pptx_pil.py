# -*- coding: utf-8 -*-
"""
render_pptx_pil.py — Static PPTX -> PNG + Overview Sheet renderer
using python-pptx + Pillow + real Microsoft PowerPoint Meiryo fonts (meiryo.ttc / meiryob.ttc).
Supports: rectangles, freeform polygons, solid/dashed connectors, tables with per-side borders,
embedded pictures (with crop), multi-run mixed-size/mixed-color wrapped CJK text, vertical anchor, hanging indent.

Usage:
  uv run --offline --with python-pptx --with pillow python3 render_pptx_pil.py \
    <input.pptx> <preview_dir> <overview_sheet.png>
"""
import io, os, sys, math
from pathlib import Path
from PIL import Image, ImageDraw
from preview_fonts import get_font
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Emu
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn

def hex_to_rgb(h: str):
    h = h.strip().lstrip("#")
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))


def get_fill_rgb(shape):
    try:
        if shape.fill.type == 1:
            return hex_to_rgb(str(shape.fill.fore_color.rgb))
    except Exception:
        pass
    return None


def get_line_spec(shape):
    try:
        ln = shape.line
        if ln.fill.type == 1:
            col = hex_to_rgb(str(ln.color.rgb))
            w_pt = ln.width.pt if ln.width else 1.0
            dash = ln.dash_style == MSO_LINE_DASH_STYLE.DASH
            return col, w_pt, dash
    except Exception:
        pass
    return None


def draw_dashed_line(draw, x1, y1, x2, y2, color, width_px, dash_px=12, gap_px=8):
    dx, dy = x2 - x1, y2 - y1
    dist = math.hypot(dx, dy)
    if dist < 1:
        return
    ux, uy = dx / dist, dy / dist
    pos = 0.0
    while pos < dist:
        end = min(dist, pos + dash_px)
        draw.line(
            [(x1 + ux * pos, y1 + uy * pos), (x1 + ux * end, y1 + uy * end)],
            fill=color, width=max(1, int(round(width_px)))
        )
        pos += dash_px + gap_px


def parse_cust_geom_points(shape, sx, sy):
    spPr = shape._element.spPr
    cg = spPr.find(qn("a:custGeom"))
    if cg is None:
        return None
    pathLst = cg.find(qn("a:pathLst"))
    if pathLst is None or len(pathLst) == 0:
        return None
    path = pathLst[0]
    pw = float(path.get("w") or shape.width)
    ph = float(path.get("h") or shape.height)
    pts = []
    for child in path:
        tag = child.tag.split("}")[-1]
        if tag in ("moveTo", "lnTo"):
            pt = child.find(qn("a:pt"))
            if pt is not None:
                rx = float(pt.get("x")) / pw if pw else 0
                ry = float(pt.get("y")) / ph if ph else 0
                pts.append(((shape.left + rx * shape.width) * sx, (shape.top + ry * shape.height) * sy))
    return pts if len(pts) >= 3 else None


KINSOKU_START = set("、。，．！？）】」』・：；,.;!?)]}")


def _wrap_runs_with_flags(runs_data, max_w_px, first_indent_px=0, cont_indent_px=0):
    """Wrap runs into visual lines, tracking whether each line began via soft auto-wrap vs explicit newline."""
    lines = []
    soft_flags = []
    cur_line = []
    cur_w = 0.0
    cur_soft = False
    avail = max_w_px - first_indent_px

    def flush(next_soft=False):
        nonlocal cur_line, cur_w, cur_soft, avail
        lines.append(cur_line)
        soft_flags.append(cur_soft)
        cur_line = []
        cur_w = 0.0
        cur_soft = next_soft
        avail = max_w_px - cont_indent_px

    for txt, font, col, pt_px in runs_data:
        parts = txt.split("\n")
        for pi, part in enumerate(parts):
            if pi > 0:
                flush(next_soft=False)
            buf = ""
            for ch in part:
                test = buf + ch
                w = font.getlength(test)
                if cur_w + w <= avail or (not cur_line and not buf):
                    buf = test
                else:
                    if buf:
                        bw = font.getlength(buf)
                        cur_line.append((buf, font, col, pt_px, bw))
                        cur_w += bw
                    flush(next_soft=True)
                    buf = ch
            if buf:
                bw = font.getlength(buf)
                cur_line.append((buf, font, col, pt_px, bw))
                cur_w += bw
    if cur_line or not lines:
        lines.append(cur_line)
        soft_flags.append(cur_soft)
    return lines, soft_flags


def wrap_runs_into_lines(runs_data, max_w_px, first_indent_px=0, cont_indent_px=0):
    lines, _ = _wrap_runs_with_flags(runs_data, max_w_px, first_indent_px=first_indent_px, cont_indent_px=cont_indent_px)
    return lines


def draw_text_frame(draw, tf, bx, by, bw, bh, sx, sy, pt_to_px, warn_list=None, shape_name=""):
    ml = (tf.margin_left or 0) * sx
    mr = (tf.margin_right or 0) * sx
    mt = (tf.margin_top or 0) * sy
    mb = (tf.margin_bottom or 0) * sy
    inner_x = bx + ml
    inner_w = max(10.0, bw - ml - mr)

    rendered_paras = []
    total_h = 0.0
    for p in tf.paragraphs:
        runs_data = []
        max_pt_px = 18 * pt_to_px
        default_font = get_font(max_pt_px, False)
        # Iterate XML children directly so OOXML soft line breaks (<a:br/>) are preserved in exact order!
        for child in p._p:
            tag = child.tag.split("}")[-1]
            if tag == "br":
                runs_data.append(("\n", default_font, (43, 51, 62), max_pt_px))
                continue
            if tag != "r":
                continue
            t_el = child.find(qn("a:t"))
            if t_el is None or not t_el.text:
                continue
            rPr = child.find(qn("a:rPr"))
            pt = float(rPr.get("sz")) / 100.0 if (rPr is not None and rPr.get("sz")) else 18.0
            pt_px = pt * pt_to_px
            max_pt_px = max(max_pt_px, pt_px)
            bold = (rPr is not None and rPr.get("b") == "1")
            col = (43, 51, 62)
            if rPr is not None:
                sf = rPr.find(qn("a:solidFill"))
                if sf is not None:
                    clr = sf.find(qn("a:srgbClr"))
                    if clr is not None and clr.get("val"):
                        col = hex_to_rgb(clr.get("val"))
            fnt = get_font(pt_px, bold)
            default_font = fnt
            runs_data.append((t_el.text, fnt, col, pt_px))
        if not runs_data:
            continue

        pPr = p._p.find(qn("a:pPr"))
        marL = float(pPr.get("marL")) * sx if (pPr is not None and pPr.get("marL")) else 0.0
        indent = float(pPr.get("indent")) * sx if (pPr is not None and pPr.get("indent")) else 0.0
        first_off = max(0.0, marL + indent)
        cont_off = max(0.0, marL)

        vlines, soft_flags = _wrap_runs_with_flags(runs_data, inner_w, first_indent_px=first_off, cont_indent_px=cont_off)
        if (warn_list is not None and len(vlines) >= 2 and inner_w >= 140
                and not any(k in shape_name for k in ("PhotoCredit", "ImgCredit", "PageNumber", "SlideCitation"))):
            line_texts = ["".join(seg[0] for seg in vl).strip() for vl in vlines]
            for li in range(1, len(line_texts)):
                if not soft_flags[li] or not line_texts[li]:
                    continue
                if line_texts[li][0] in KINSOKU_START:
                    warn_list.append(f"KINSOKU_LINE_START({shape_name}): '{line_texts[li][:12]}'")
            if soft_flags[-1] and line_texts[-1]:
                prev_len = len("".join(line_texts[-2].split()))
                last_clean = "".join(line_texts[-1].split())
                if prev_len >= 8 and 1 <= len(last_clean) <= 2 and not last_clean.isdigit():
                    warn_list.append(f"ORPHAN_WRAP({shape_name}): '{last_clean}'")
        ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.2
        sa_px = (Emu(p.space_after).pt * pt_to_px) if p.space_after else 0.0
        sb_px = (Emu(p.space_before).pt * pt_to_px) if p.space_before else 0.0

        # PowerPoint empirically renders Meiryo spcPct line spacing at 1.20 * pt * ls
        line_h_list = [max((seg[3] for seg in vl), default=max_pt_px) * 1.20 * ls for vl in vlines]
        total_h += sb_px + sum(line_h_list) + sa_px
        rendered_paras.append((p.alignment, vlines, line_h_list, sb_px, sa_px, first_off, cont_off))

    avail_h = bh - mt - mb
    if warn_list is not None and total_h > avail_h + 6:
        warn_list.append(f"VISUAL_OVERFLOW({shape_name}): text {total_h:.0f}px > box {avail_h:.0f}px")

    anchor = tf.vertical_anchor
    if anchor == MSO_ANCHOR.MIDDLE:
        cur_y = by + mt + max(0.0, (avail_h - total_h) / 2.0)
    elif anchor == MSO_ANCHOR.BOTTOM:
        cur_y = by + bh - mb - total_h
    else:
        cur_y = by + mt

    for align, vlines, line_h_list, sb_px, sa_px, first_off, cont_off in rendered_paras:
        cur_y += sb_px
        for li, (vl, lh) in enumerate(zip(vlines, line_h_list)):
            off = first_off if li == 0 else cont_off
            line_w = sum(seg[4] for seg in vl)
            if align == PP_ALIGN.CENTER:
                cx = inner_x + off + (inner_w - off - line_w) / 2.0
            elif align == PP_ALIGN.RIGHT:
                cx = inner_x + inner_w - line_w
            else:
                cx = inner_x + off
            max_ascent = max((seg[1].getmetrics()[0] for seg in vl), default=16)
            for seg_txt, font, col, pt_px, seg_w in vl:
                y_draw = cur_y + (max_ascent - font.getmetrics()[0])
                draw.text((cx, y_draw), seg_txt, font=font, fill=col)
                cx += seg_w
            cur_y += lh
        cur_y += sa_px


def get_cell_border(tcPr, side):
    ln = tcPr.find(qn(f"a:{side}"))
    if ln is None or ln.find(qn("a:noFill")) is not None:
        return None
    sf = ln.find(qn("a:solidFill"))
    if sf is None:
        return None
    clr = sf.find(qn("a:srgbClr"))
    if clr is None:
        return None
    return hex_to_rgb(clr.get("val")), float(ln.get("w") or 12700) / 12700.0


def render_deck(pptx_path: str, out_dir: str, sheet_path: str):
    prs = Presentation(pptx_path)
    count = len(prs.slides)
    if not count:
        raise ValueError("Cannot preview an empty deck")
    sheet_file = Path(sheet_path).resolve()
    if sheet_file.suffix.lower() != ".png" or any(
        sheet_file == (Path(out_dir) / f"s{i:02d}.png").resolve() for i in range(1, count + 1)
    ):
        raise ValueError("Use a separate .png file for the overview")
    os.makedirs(out_dir, exist_ok=True)
    W_PX, H_PX = 1920, 1080
    sx = W_PX / float(prs.slide_width)
    sy = H_PX / float(prs.slide_height)
    pt_to_px = sy * 12700.0

    cols, rows = 2, math.ceil(count / 2)
    tw, th, pad, label_h = 960, 540, 28, 36
    sheet_w = cols * tw + (cols + 1) * pad
    sheet_h = rows * (th + label_h) + (rows + 1) * pad
    sheet = Image.new("RGB", (sheet_w, sheet_h), (235, 238, 240))
    sdraw = ImageDraw.Draw(sheet)
    lfont = get_font(22, bold=True)
    for idx, slide in enumerate(prs.slides, 1):
        bg_col = (255, 255, 255)
        try:
            if slide.background.fill.type == 1:
                bg_col = hex_to_rgb(str(slide.background.fill.fore_color.rgb))
        except Exception:
            pass
        img = Image.new("RGB", (W_PX, H_PX), bg_col)
        draw = ImageDraw.Draw(img)
        warns = []

        for shp in slide.shapes:
            stype = shp.shape_type
            x, y, w, h = shp.left * sx, shp.top * sy, shp.width * sx, shp.height * sy

            if stype == MSO_SHAPE_TYPE.PICTURE:
                try:
                    pim = Image.open(io.BytesIO(shp.image.blob)).convert("RGBA")
                    pw, ph = pim.size
                    cl = max(0.0, float(shp.crop_left or 0))
                    cr = max(0.0, float(shp.crop_right or 0))
                    ct = max(0.0, float(shp.crop_top or 0))
                    cb = max(0.0, float(shp.crop_bottom or 0))
                    pim = pim.crop((int(pw * cl), int(ph * ct), int(pw * (1 - cr)), int(ph * (1 - cb))))
                    pim = pim.resize((max(1, int(round(w))), max(1, int(round(h)))), Image.Resampling.LANCZOS)
                    img.paste(pim, (int(round(x)), int(round(y))), pim)
                except Exception as e:
                    warns.append(f"PIC_ERR({shp.name}): {e}")
                continue

            if stype == MSO_SHAPE_TYPE.LINE:
                spec = get_line_spec(shp)
                if spec:
                    col, w_pt, dash = spec
                    xfrm = shp._element.spPr.find(qn("a:xfrm"))
                    flipH = xfrm is not None and xfrm.get("flipH") == "1"
                    flipV = xfrm is not None and xfrm.get("flipV") == "1"
                    x1, x2 = (x + w, x) if flipH else (x, x + w)
                    y1, y2 = (y + h, y) if flipV else (y, y + h)
                    w_px = max(1, int(round(w_pt * pt_to_px)))
                    if dash:
                        draw_dashed_line(draw, x1, y1, x2, y2, col, w_px)
                    else:
                        draw.line([(x1, y1), (x2, y2)], fill=col, width=w_px)
                continue

            if stype == MSO_SHAPE_TYPE.FREEFORM or (
                hasattr(shp._element, "spPr") and shp._element.spPr is not None and shp._element.spPr.find(qn("a:custGeom")) is not None
            ):
                pts = parse_cust_geom_points(shp, sx, sy)
                if pts:
                    fcol = get_fill_rgb(shp)
                    lspec = get_line_spec(shp)
                    if fcol:
                        draw.polygon(pts, fill=fcol)
                    if lspec:
                        draw.polygon(pts, outline=lspec[0])
                continue

            if getattr(shp, "has_chart", False) and shp.has_chart:
                try:
                    c = shp.chart
                    if len(c.plots) != 1 or c.chart_type != XL_CHART_TYPE.COLUMN_CLUSTERED:
                        warns.append(f"CHART_NATIVE_PREVIEW_REQUIRED({shp.name}): use PowerPoint or LibreOffice")
                        draw.rectangle((x, y, x+w, y+h), fill="#F2F3F5", outline="#4A5260")
                        draw.text((x+w/2, y+h/2), "PowerPoint / LibreOffice", font=lfont,
                                  fill="#292D36", anchor="mm")
                        continue
                    cs = c._chartSpace
                    plot = c.plots[0]
                    cats = [str(cat.label) for cat in plot.categories]
                    series_list = list(plot.series)
                    n_cat = len(cats)
                    n_ser = len(series_list)

                    # Audit East-Asian font lock inside chart XML (catches Chinese/Japanese PowerPoint 宋体 fallback!)
                    missing_ea = [
                        d for d in cs.findall(f".//{qn('a:defRPr')}")
                        if d.find(qn("a:ea")) is None or not d.find(qn("a:ea")).get("typeface")
                    ]
                    if missing_ea:
                        warns.append(f"CHART_MISSING_EA_FONT({shp.name}): {len(missing_ea)} defRPr lack a:ea")

                    # Read real XML chart geometry (gapWidth, overlap, font sizes, numFmt, majorUnit)
                    bc = cs.find(f".//{qn('c:barChart')}")
                    gw_el = bc.find(qn("c:gapWidth")) if bc is not None else None
                    ov_el = bc.find(qn("c:overlap")) if bc is not None else None
                    gap_width = int(gw_el.get("val")) if (gw_el is not None and gw_el.get("val")) else 150
                    overlap = int(ov_el.get("val")) if (ov_el is not None and ov_el.get("val")) else 0

                    def _read_sz(parent_tag, default_pt):
                        node = cs.find(f".//{qn(parent_tag)}")
                        if node is not None:
                            dr = node.find(f".//{qn('a:defRPr')}")
                            if dr is not None and dr.get("sz"):
                                return float(dr.get("sz")) / 100.0
                        return default_pt

                    dl_pt = _read_sz("c:dLbls", 12.0)
                    cat_pt = _read_sz("c:catAx", 12.5)
                    val_pt = _read_sz("c:valAx", 12.0)
                    leg_pt = _read_sz("c:legend", 13.0)

                    nf_el = cs.find(f".//{qn('c:dLbls')}/{qn('c:numFmt')}")
                    num_fmt = nf_el.get("formatCode") if (nf_el is not None and nf_el.get("formatCode")) else "0"
                    suffix = num_fmt.split('"')[1] if '"' in num_fmt and len(num_fmt.split('"')) >= 2 else ""
                    decimals = 1 if "0.0" in num_fmt else 0

                    all_vals = [float(v) for s in series_list for v in s.values if v is not None]
                    vmax = max(all_vals) if all_vals else 100.0
                    major_unit = None
                    try:
                        if c.value_axis.maximum_scale:
                            vmax = float(c.value_axis.maximum_scale)
                        if c.value_axis.major_unit:
                            major_unit = float(c.value_axis.major_unit)
                    except Exception:
                        vmax = vmax * 1.18

                    pad_l, pad_r, pad_t, pad_b = w * 0.09, w * 0.03, h * (0.14 if n_ser > 1 else 0.08), h * 0.16
                    px0, py0, px1, py1 = x + pad_l, y + pad_t, x + w - pad_r, y + h - pad_b
                    pw, ph = max(20, px1 - px0), max(20, py1 - py0)
                    f_cat = get_font(cat_pt * pt_to_px, False)
                    f_val_ax = get_font(val_pt * pt_to_px, False)
                    f_lbl = get_font(dl_pt * pt_to_px, True)
                    f_leg = get_font(leg_pt * pt_to_px, False)

                    # Horizontal gridlines matching real major_unit
                    ticks = []
                    if major_unit and major_unit > 0:
                        t = 0.0
                        while t <= vmax + 1e-6:
                            ticks.append(t)
                            t += major_unit
                    else:
                        step = 20.0 if vmax <= 100 else (100.0 if vmax <= 500 else vmax / 4.0)
                        t = 0.0
                        while t <= vmax + 1e-6:
                            ticks.append(t)
                            t += step
                    for tv in ticks:
                        gy = py1 - (tv / vmax) * ph if vmax else py1
                        draw.line([(px0, gy), (px1, gy)], fill=(223, 227, 230) if tv > 0 else (61, 69, 77), width=1 if tv > 0 else 2)
                        lbl = f"{int(round(tv))}"
                        lw = f_val_ax.getlength(lbl)
                        draw.text((px0 - lw - 10, gy - val_pt * pt_to_px * 0.65), lbl, font=f_val_ax, fill=(96, 103, 110))

                    default_cols = [(180, 188, 196), (61, 69, 77), (184, 74, 57)]
                    ser_cols = []
                    for si, ser in enumerate(series_list):
                        sc = default_cols[si % len(default_cols)]
                        try:
                            if ser.format.fill.type == 1:
                                sc = hex_to_rgb(str(ser.format.fill.fore_color.rgb))
                        except Exception:
                            pass
                        ser_cols.append(sc)
                    if n_ser > 1 and c.has_legend:
                        # Centered top legend matching PowerPoint TOP legend
                        leg_items = [(ser_cols[si], str(ser.name or "")) for si, ser in enumerate(series_list)]
                        total_lw = sum(24 + 8 + f_leg.getlength(nm) + 32 for _, nm in leg_items) - 32
                        lx = px0 + (pw - total_lw) / 2.0
                        ly = y + 10
                        for sc, nm in leg_items:
                            draw.rectangle([lx, ly + 4, lx + 20, ly + 22], fill=sc)
                            draw.text((lx + 28, ly), nm, font=f_leg, fill=(96, 103, 110))
                            lx += 28 + f_leg.getlength(nm) + 32

                    # Exact PowerPoint clustered column bar widths (gapWidth + overlap)
                    group_w = pw / max(1, n_cat)
                    ov_gap_ratio = -overlap / 100.0
                    units = n_ser + max(0, n_ser - 1) * ov_gap_ratio + (gap_width / 100.0)
                    bw_each = group_w / max(0.5, units)
                    inter_gap_px = bw_each * ov_gap_ratio
                    cluster_w = n_ser * bw_each + max(0, n_ser - 1) * inter_gap_px

                    for ci, cat_lbl in enumerate(cats):
                        gx = px0 + ci * group_w + (group_w - cluster_w) / 2.0
                        bar_rects = []
                        lbl_boxes = []
                        for si, ser in enumerate(series_list):
                            val = float(ser.values[ci])
                            bh_px = (val / vmax) * ph if vmax else 0
                            bx0 = gx + si * (bw_each + inter_gap_px)
                            by0 = py1 - bh_px
                            bcol = ser_cols[si]
                            try:
                                pt_obj = ser.points[ci]
                                if pt_obj.format.fill.type == 1:
                                    bcol = hex_to_rgb(str(pt_obj.format.fill.fore_color.rgb))
                            except Exception:
                                pass
                            draw.rectangle([bx0, by0, bx0 + bw_each, py1], fill=bcol)
                            bar_rects.append((bx0, by0, bx0 + bw_each, py1))
                            vtxt = f"{val:.{decimals}f}{suffix}"
                            vw = f_lbl.getlength(vtxt)
                            vh = dl_pt * pt_to_px * 1.3
                            lx0 = bx0 + (bw_each - vw) / 2.0
                            ly0 = by0 - vh - 4
                            draw.text((lx0, ly0), vtxt, font=f_lbl, fill=(38, 42, 46))
                            lbl_boxes.append((lx0, ly0, lx0 + vw, ly0 + vh, vtxt))

                        # Detect label-to-label AND label-to-neighbor-bar collisions!
                        for i in range(len(lbl_boxes)):
                            ax0, ay0, ax1, ay1, atxt = lbl_boxes[i]
                            for j in range(i + 1, len(lbl_boxes)):
                                bx0, by0, bx1, by1, btxt = lbl_boxes[j]
                                if ax1 + 3 > bx0 and bx1 + 3 > ax0 and ay1 > by0 and by1 > ay0:
                                    warns.append(f"CHART_LABEL_OVERLAP({shp.name}): '{atxt}' collides with '{btxt}'")
                            for j, (rx0, ry0, rx1, ry1) in enumerate(bar_rects):
                                if i != j and ax1 + 2 > rx0 and rx1 + 2 > ax0 and ay1 > ry0 and ry1 > ay0:
                                    warns.append(f"CHART_LABEL_HITS_BAR({shp.name}): '{atxt}' touches neighbor bar")

                        # Category x-label (supports multi-line \n!)
                        clines = cat_lbl.split("\n")
                        for cli, cl in enumerate(clines):
                            clw = f_cat.getlength(cl)
                            draw.text(
                                (px0 + ci * group_w + (group_w - clw) / 2.0, py1 + 10 + cli * (cat_pt * pt_to_px * 1.25)),
                                cl, font=f_cat, fill=(38, 42, 46)
                            )
                except Exception as e:
                    warns.append(f"CHART_ERR({shp.name}): {e}")
                continue

            if getattr(shp, "has_table", False) and shp.has_table:
                tbl = shp.table
                cy = y
                for r_idx, row in enumerate(tbl.rows):
                    rh = row.height * sy
                    cx = x
                    for c_idx, col_obj in enumerate(tbl.columns):
                        cw = col_obj.width * sx
                        cell = tbl.cell(r_idx, c_idx)
                        fcol = get_fill_rgb(cell)
                        if fcol:
                            draw.rectangle([cx, cy, cx + cw, cy + rh], fill=fcol)
                        tcPr = cell._tc.find(qn("a:tcPr"))
                        if tcPr is not None:
                            for side, coords in (
                                ("lnT", [(cx, cy), (cx + cw, cy)]),
                                ("lnB", [(cx, cy + rh), (cx + cw, cy + rh)]),
                                ("lnL", [(cx, cy), (cx, cy + rh)]),
                                ("lnR", [(cx + cw, cy), (cx + cw, cy + rh)]),
                            ):
                                bd = get_cell_border(tcPr, side)
                                if bd:
                                    draw.line(coords, fill=bd[0], width=max(1, int(round(bd[1] * pt_to_px))))
                        draw_text_frame(draw, cell.text_frame, cx, cy, cw, rh, sx, sy, pt_to_px, warns, f"Table[{r_idx},{c_idx}]")
                        cx += cw
                    cy += rh
                continue

            if stype == MSO_SHAPE_TYPE.AUTO_SHAPE:
                fcol = get_fill_rgb(shp)
                lspec = get_line_spec(shp)
                if fcol:
                    draw.rectangle([x, y, x + w, y + h], fill=fcol)
                if lspec:
                    draw.rectangle([x, y, x + w, y + h], outline=lspec[0], width=max(1, int(round(lspec[1] * pt_to_px))))
                if shp.has_text_frame:
                    draw_text_frame(draw, shp.text_frame, x, y, w, h, sx, sy, pt_to_px, warns, shp.name)
                continue

            if shp.has_text_frame:
                draw_text_frame(draw, shp.text_frame, x, y, w, h, sx, sy, pt_to_px, warns, shp.name)

        out_png = os.path.join(out_dir, f"s{idx:02d}.png")
        img.save(out_png)
        i = idx - 1
        r, c = divmod(i, cols)
        px = pad + c * (tw + pad)
        py = pad + r * (th + label_h + pad)
        sheet.paste(img.resize((tw, th), Image.Resampling.LANCZOS), (px, py))
        sdraw.rectangle([px, py, px + tw, py + th], outline=(185, 192, 198), width=2)
        sdraw.text((px + 4, py + th + 6), f"Slide {i+1:02d}", font=lfont, fill=(45, 55, 65))
        print(f"RENDERED P{idx:02d}: {out_png}  warns={warns if warns else 'NONE'}")

    os.makedirs(os.path.dirname(os.path.abspath(sheet_path)), exist_ok=True)
    sheet.save(sheet_path)
    print(f"SAVED OVERVIEW SHEET: {sheet_path} ({sheet_w}x{sheet_h})")


if __name__ == "__main__":
    import sys
    if hasattr(sys.stdout, "reconfigure") and not sys.stdout.isatty():
        sys.stdout.reconfigure(encoding="utf-8")
    render_deck(sys.argv[1], sys.argv[2], sys.argv[3])
