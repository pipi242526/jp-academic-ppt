# -*- coding: utf-8 -*-
"""
render_palette_sampler.py — Generate a 10-palette visual sampler sheet (2 cols x 5 rows)
so the user can choose a comfortable Japanese academic color scheme at a glance before building the deck.

Usage:
  uv run --offline --with pillow python3 render_palette_sampler.py \
    --title "2. 研究の概要と特徴" \
    --out "./配色方案样张_10选1.png"
"""
import argparse, os, sys
from PIL import Image, ImageDraw, ImageFont


def _pick_font(candidates):
    for p in candidates:
        if p and os.path.exists(p):
            return p
    return None


FONT_REG = _pick_font([
    "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/meiryo.ttc",
    "C:/Windows/Fonts/meiryo.ttc",
    "C:/Windows/Fonts/YuGothR.ttc",
    "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf",
])
FONT_BLD = _pick_font([
    "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/meiryob.ttc",
    "C:/Windows/Fonts/meiryob.ttc",
    "C:/Windows/Fonts/YuGothB.ttc",
    "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
]) or FONT_REG
FONT_ZH = _pick_font([
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "C:/Windows/Fonts/msyh.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
]) or FONT_REG


def _load_font(path, size, index=0):
    if not path:
        return ImageFont.load_default()
    try:
        return ImageFont.truetype(path, size, index=index)
    except Exception:
        try:
            return ImageFont.truetype(path, size)
        except Exception:
            return ImageFont.load_default()

PALETTES = [
    ("01  石板蓝（Slate Navy）",     "王道学术 / 城市・政策・理工通用", "#2B4C7E", "#F3F6FA", "#C86D2D", "#2B333E", "#5A6572", "#DCE4EC"),
    ("02  浅葱青（Asagi Teal）",     "清爽通透 / 地理・环境・数据",     "#26687A", "#F1F7F8", "#C96A4B", "#263338", "#58686E", "#D9E7EA"),
    ("03  苔青绿（Soft Sage）",      "温和护眼 / 自然・生态・观光",     "#3B6E5C", "#F2F7F5", "#C97B36", "#2A3330", "#5A6662", "#DAE6E1"),
    ("04  温润栗棕（Warm Umber）",   "沉稳人文 / 历史・文化・建筑",     "#6B4E3D", "#F8F5F2", "#3D6B7E", "#332E2B", "#6B615B", "#E8E0DA"),
    ("05  淡墨紫（Muted Indigo）",   "雅致知性 / 文学・社会・教育",     "#524B75", "#F5F4F9", "#C27840", "#2E2C38", "#625F70", "#E2E0EC"),
    ("06  胭脂红（Muted Burgundy）", "传统学院 / 毕业论文・学会风",     "#7D3542", "#FAF3F4", "#3B6778", "#332A2C", "#6B5D60", "#EBDDE0"),
    ("07  银灰极简（Graphite）",     "极致克制 / 零美化纯骨架",         "#3D454D", "#F4F5F6", "#B84A39", "#262A2E", "#60676E", "#DFE3E6"),
    ("08  暖沙橄榄（Olive Sand）",   "日式清新 / 地方创生・地域",       "#5A6E45", "#F5F7F2", "#B86B43", "#2E332A", "#60695A", "#E1E7DA"),
    ("09  雾霾蓝灰（Dusty Blue）",   "现代松弛 / ゼミ讨论・调研",       "#4A6580", "#F3F6F9", "#C77A4A", "#2C343D", "#5E6975", "#DEE5EC"),
    ("10  陶土暖橙（Terracotta）",   "亲和活力 / 地域振兴・企划",       "#A65437", "#FAF4F1", "#355C73", "#362C29", "#6E5E59", "#EDE1DC"),
]


def h2r(h: str):
    h = h.lstrip("#")
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))


def draw_sample_slide(pal, slide_title, big_num, unit, item1, item2):
    _, _, main_h, tint_h, acc_h, ink_h, sub_h, rule_h = pal
    W, H = 960, 540
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)

    main, tint, acc = h2r(main_h), h2r(tint_h), h2r(acc_h)
    ink, sub, rule  = h2r(ink_h), h2r(sub_h), h2r(rule_h)

    f_title = _load_font(FONT_BLD, 27)
    f_h2    = _load_font(FONT_BLD, 21)
    f_body  = _load_font(FONT_REG, 18)
    f_small = _load_font(FONT_REG, 14)
    f_num   = _load_font(FONT_BLD, 54)
    f_unit  = _load_font(FONT_BLD, 22)
    f_cap   = _load_font(FONT_BLD, 14)

    mx = 62
    d.text((mx, 34), slide_title, font=f_title, fill=ink)
    d.line([(mx, 80), (W - mx, 80)], fill=rule, width=2)

    # Left: Soft tint focus block + core figure
    d.rectangle([mx, 118, 428, 418], fill=tint)
    d.text((mx + 26, 148), "主要指標（サンプル）", font=f_small, fill=sub)
    d.text((mx + 26, 184), big_num, font=f_num, fill=acc)
    nw = f_num.getlength(big_num)
    d.text((mx + 34 + nw, 218), unit, font=f_unit, fill=ink)
    d.text((mx + 26, 286), "・基本構成の要点（体言止め）", font=f_body, fill=ink)
    d.text((mx + 26, 322), "・落ち着いた余白と高視認性", font=f_body, fill=ink)

    # Right: Equal parallel items (same primary color!) + harmonious 4-step chart preview
    rx = 476
    d.text((rx, 122), "01", font=f_h2, fill=main)
    d.text((rx + 42, 122), item1, font=f_h2, fill=ink)
    d.text((rx + 42, 156), "並列項目は同色で統一", font=f_body, fill=sub)

    d.text((rx, 208), "02", font=f_h2, fill=main)
    d.text((rx + 42, 208), item2, font=f_h2, fill=ink)
    d.text((rx + 42, 242), "強調色は要点・数値のみに使用", font=f_body, fill=sub)

    by = 414
    bw_total = W - mx - rx
    sw = bw_total / 4
    for i, (sh, alpha) in enumerate([(92, 1.00), (68, 0.72), (44, 0.44), (24, 0.20)]):
        col = tuple(int(main[c] * alpha + 255 * (1 - alpha)) for c in range(3))
        x0 = rx + i * sw
        d.rectangle([x0, by - sh, x0 + sw - 3, by], fill=col)
    d.line([(rx + bw_total * 0.72, by - 76), (rx + bw_total * 0.77, by + 6)], fill=acc, width=3)
    d.text((rx, 426), "図1  図表色階と強調色イメージ", font=f_cap, fill=sub)

    # Bottom footer aligned on single baseline: Left = citation + swatches, Right = plain page num
    sw_x = mx
    for hex_c in (main_h, tint_h, acc_h, ink_h):
        d.rectangle([sw_x, 480, sw_x + 24, 498], fill=h2r(hex_c), outline=(210, 214, 218), width=1)
        sw_x += 31
    d.text((sw_x + 8, 481), f"出典：サンプル資料（メイン {main_h} / 強調 {acc_h}）", font=f_small, fill=sub)
    d.text((W - mx - 20, 481), "4", font=f_small, fill=sub)
    return img


def main():
    ap = argparse.ArgumentParser(description="Render 10 Japanese academic PPT color palettes.")
    ap.add_argument("--title", default="2. 研究対象の概要と特徴", help="Sample Japanese slide title")
    ap.add_argument("--big-num", default="109", help="Sample big number")
    ap.add_argument("--unit", default="万人超", help="Sample small unit")
    ap.add_argument("--item1", default="歴史・背景の整理", help="Sample bullet 1")
    ap.add_argument("--item2", default="空間構造と課題の分析", help="Sample bullet 2")
    ap.add_argument("--out", required=True, help="Output PNG path")
    args = ap.parse_args()

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    cols, rows = 2, 5
    tw, th, pad, hdr_h, top_banner = 960, 540, 34, 46, 110
    sheet_w = cols * tw + (cols + 1) * pad
    sheet_h = top_banner + rows * (th + hdr_h) + (rows + 1) * pad

    sheet = Image.new("RGB", (sheet_w, sheet_h), (242, 244, 246))
    sd = ImageDraw.Draw(sheet)

    zh_bold_idx = 2 if (FONT_ZH and FONT_ZH.endswith("Hiragino Sans GB.ttc")) else 0
    f_big = _load_font(FONT_ZH, 34, index=zh_bold_idx)
    f_sub = _load_font(FONT_ZH, 20, index=0)
    f_lbl = _load_font(FONT_ZH, 22, index=zh_bold_idx)
    f_tag = _load_font(FONT_ZH, 18, index=0)

    sd.text((pad, 26), "日式学术 PPT 配色方案样张（10 选 1）", font=f_big, fill=(35, 42, 50))
    sd.text((pad, 72), "同一套极简去 AI 味版式在不同低饱和学术色板下的实景对比 — 直接报编号即可全局套用", font=f_sub, fill=(90, 100, 112))

    for idx, pal in enumerate(PALETTES):
        r, c = divmod(idx, cols)
        px = pad + c * (tw + pad)
        py = top_banner + pad + r * (th + hdr_h + pad)
        name, tag = pal[0], pal[1]
        sd.text((px + 2, py + 6), name, font=f_lbl, fill=(35, 42, 50))
        nw = f_lbl.getlength(name)
        sd.text((px + nw + 18, py + 10), f"— {tag}", font=f_tag, fill=(95, 105, 116))
        card = draw_sample_slide(pal, args.title, args.big_num, args.unit, args.item1, args.item2)
        sheet.paste(card, (px, py + hdr_h))
        sd.rectangle([px, py + hdr_h, px + tw, py + hdr_h + th], outline=(200, 206, 212), width=2)

    sheet.save(args.out)
    print(f"SAVED SAMPLER: {args.out} ({sheet_w}x{sheet_h})")


if __name__ == "__main__":
    main()
