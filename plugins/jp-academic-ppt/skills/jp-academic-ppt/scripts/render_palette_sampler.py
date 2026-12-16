"""Render a full catalog, shortlist or custom palette with a single content example."""

import argparse
from collections import Counter
import json
import os
from pathlib import Path
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

from PIL import Image, ImageDraw, ImageFont, ImageOps

CATALOG = json.loads(Path(__file__).with_name("palettes.json").read_text(encoding="utf-8"))


def _pick_font(candidates):
    for p in candidates:
        if p and os.path.exists(p):
            return p
    return None


FONT_REG = _pick_font(
    [
        "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/meiryo.ttc",
        "C:/Windows/Fonts/meiryo.ttc",
        "C:/Windows/Fonts/YuGothR.ttc",
        "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf",
    ]
)
FONT_BLD = (
    _pick_font(
        [
            "/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts/meiryob.ttc",
            "C:/Windows/Fonts/meiryob.ttc",
            "C:/Windows/Fonts/YuGothB.ttc",
            "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
            "/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
        ]
    )
    or FONT_REG
)
FONT_ZH = (
    _pick_font(
        [
            "/System/Library/Fonts/Hiragino Sans GB.ttc",
            "C:/Windows/Fonts/msyh.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        ]
    )
    or FONT_REG
)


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


def rgb(h):
    if not re.fullmatch(r"#?[0-9a-fA-F]{6}", h):
        raise ValueError(f"Expected six hex digits, got {h!r}")
    return bytes.fromhex(h.lstrip("#"))


def image_colors(path):
    with Image.open(path) as im:
        sample = ImageOps.exif_transpose(im).convert("RGB")
        sample.thumbnail((240, 240))
        colors = sample.quantize(colors=16).convert("RGB").getcolors()
        return [bytes(c).hex() for _, c in sorted(colors, reverse=True)]


def pptx_colors(path):
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    with ZipFile(path) as z:
        scheme = ET.fromstring(z.read("ppt/theme/theme1.xml")).find(f".//{ns}clrScheme")
        theme = (
            {e.tag.split("}")[-1]: e[0].get("val") for e in scheme if len(e)}
            if scheme is not None
            else {}
        )
        colors = Counter()
        for name in z.namelist():
            if re.fullmatch(r"ppt/(slides/slide|charts/chart)\d+\.xml", name):
                root = ET.fromstring(z.read(name))
                for fill in root.iter(ns + "solidFill"):
                    if len(fill):
                        col = fill[0].get("val")
                        colors[theme.get(col, col)] += 1
    return [c for c in list(colors) + list(theme.values()) if c and re.fullmatch("[0-9a-fA-F]{6}", c)]


def custom_palette(args):
    if args.main:
        primary = rgb(args.main)
    else:
        colors = image_colors(args.from_image) if args.from_image else pptx_colors(args.from_pptx)
        mid = [rgb(c) for c in colors if 35 <= sum(rgb(c)) / 3 <= 225]
        if not mid:
            raise ValueError("No usable foreground color. Supply --main instead.")
        primary = next((c for c in mid if max(c) - min(c) >= 27), mid[0])

    def readable(c):
        light = sum(a * b for a, b in zip(c, (0.213, 0.715, 0.072)))
        return bytes(round(v * min(1, 135 / max(light, 1))) for v in c).hex().upper()

    main = readable(primary)

    def tint(alpha):
        return bytes(round(v * alpha + 255 * (1 - alpha)) for v in rgb(main)).hex().upper()

    accent = args.accent or ("A45530" if primary[0] < primary[2] else "285A61")
    return dict(
        name="自选配色",
        tag="取色预览",
        main=main,
        tint=tint(0.07),
        accent=readable(rgb(accent)),
        ink="282D30",
        sub="535D60",
        rule=tint(0.22),
        bg="FFFFFF",
    )


def line(draw, x, y, width, text, size, color, bold=False, center=False):
    """Keep previews single-line. Ask for shorter input instead of silently clipping."""
    for pt in range(size, max(14, size // 2) - 1, -1):
        font = _load_font(FONT_BLD if bold else FONT_REG, pt)
        length = draw.textlength(text, font=font)
        if length <= width:
            draw.text((x + (width - length) / 2 if center else x, y), text, font=font, fill="#" + color)
            return
    raise ValueError(f"Shorten this sampler text: {text}")


def card(p, args):
    im = Image.new("RGB", (960, 540), "#" + p["bg"])
    draw = ImageDraw.Draw(im)
    line(draw, 58, 30, 844, args.title, 30, p["ink"], True)
    draw.line((58, 86, 902, 86), fill="#" + p["rule"], width=2)
    draw.rectangle((58, 123, 421, 419), fill="#" + p["tint"])
    headline = args.big_num or args.focus or "研究の視点"
    if args.photo:
        with Image.open(args.photo) as source:
            im.paste(
                ImageOps.fit(ImageOps.exif_transpose(source).convert("RGB"), (364, 210)), (58, 123)
            )
        line(draw, 72, 352, 336, headline + (args.unit or ""), 29, p["main"], True, True)
    else:
        line(draw, 72, 211 if args.unit else 233, 336, headline, 54, p["main"], True, True)
        if args.unit:
            line(draw, 72, 302, 336, args.unit, 23, p["ink"], False, True)
    for i, (title, detail) in enumerate(((args.item1, args.detail1), (args.item2, args.detail2))):
        y = 148 + i * 146
        line(draw, 470, y, 53, f"0{i + 1}", 24, p["main"], True)
        line(draw, 529, y, 373, title, 24, p["ink"], True)
        line(draw, 529, y + 53, 373, detail, 20, p["sub"])
    for i, k in enumerate(("main", "tint", "accent", "ink")):
        x = 58 + 49 * i
        draw.rectangle((x, 465, x + 43, 492), fill="#" + p[k], outline="#" + p["rule"])
    line(
        draw,
        274,
        465,
        620,
        f"配色見本     主色  #{p['main']}      強調色  #{p['accent']}",
        16,
        p["sub"],
    )
    return im


def render(items, args, out, title):
    cols = 1 if len(items) == 1 else 2 if len(items) <= 4 else 3
    rows = (len(items) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * 988 + 28, rows * 618 + 102), "#EFF1F0")
    draw = ImageDraw.Draw(sheet)
    font = _load_font(FONT_ZH, 26)
    draw.text((28, 24), title, fill="#252C31", font=_load_font(FONT_ZH, 33))
    for i, (code, p) in enumerate(items):
        row, col = divmod(i, cols)
        x, y = 28 + 988 * col, 90 + 618 * row
        draw.text((x, y), code + "    " + p["name"], font=font, fill="#252C31")
        draw.text((x + 480, y + 3), p["tag"], font=_load_font(FONT_ZH, 20), fill="#515E66")
        sheet.paste(card(p, args), (x, y + 47))
    out.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(out)
    print(f"{len(items)} palettes: {out} ({sheet.width}x{sheet.height})")


def selection(text):
    codes = [c.strip().zfill(2) for c in text.replace("，", ",").split(",")]
    if len(set(codes)) != len(codes) or any(c not in CATALOG for c in codes):
        raise ValueError("Choose distinct IDs from 01 to 18")
    return [(c, CATALOG[c]) for c in codes]


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--out", required=True, type=Path)
    ap.add_argument("--title", default="調査の進め方")
    group = ap.add_mutually_exclusive_group()
    group.add_argument("--big-num")
    group.add_argument("--focus")
    ap.add_argument("--unit")
    ap.add_argument("--item1", default="調査対象")
    ap.add_argument("--item2", default="記録方法")
    ap.add_argument("--detail1", default="どの地域で、誰に聞くか")
    ap.add_argument("--detail2", default="発言と観察を分けて記録")
    ap.add_argument("--photo", type=Path)
    mode = ap.add_mutually_exclusive_group()
    for opt in ("--select", "--recommend", "--main", "--from-image", "--from-pptx"):
        mode.add_argument(opt)
    ap.add_argument("--recommended-out", type=Path)
    ap.add_argument("--accent")
    a = ap.parse_args()
    try:
        picks = selection(a.recommend) if a.recommend else []
        if bool(a.recommended_out) != bool(picks) or (picks and len(picks) != 4):
            ap.error("Use --recommend with four IDs and --recommended-out")
        custom = any((a.main, a.from_pptx, a.from_image))
        if a.accent and not custom:
            ap.error("--accent needs --main, --from-image or --from-pptx")
        targets = [a.out] + ([a.recommended_out] if picks else [])
        sources = [Path(v).resolve() for v in (a.photo, a.from_image, a.from_pptx) if v]
        if any(t.suffix.lower() != ".png" or t.resolve() in sources for t in targets):
            ap.error("Specify a separate .png output")
        if picks and a.out.resolve() == a.recommended_out.resolve():
            ap.error("Use distinct output files")
        if custom:
            p = custom_palette(a)
            render([("自选", p)], a, a.out, "自选配色样张")
            a.out.with_suffix(".json").write_text(
                json.dumps(p, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        else:
            items = selection(a.select) if a.select else list(CATALOG.items())
            render(items, a, a.out, f"日式学术发表   /   {len(items)} 套配色")
            if picks:
                render(picks, a, a.recommended_out, "本次推荐   /   按原编号选择")
    except (ValueError, OSError, KeyError, BadZipFile, ET.ParseError) as e:
        ap.error(str(e))


if __name__ == "__main__":
    main()
