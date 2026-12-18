"""Local reference and candidate metrics. Contact sheets show the source and its visible crop."""
import argparse
from collections import Counter
import hashlib
from io import BytesIO
import json
from pathlib import Path
from statistics import median
from PIL import Image, ImageDraw, ImageOps
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from deck_structure import spoken_text
from preview_fonts import get_font


def inspect_picture(shape, page, seen):
    blob = shape.image.blob
    key = hashlib.sha256(blob).hexdigest()
    with Image.open(BytesIO(blob)) as source:
        image = ImageOps.exif_transpose(source).convert("RGB")
    w, h = image.size
    crop = (shape.crop_left, shape.crop_top, 1-shape.crop_right, 1-shape.crop_bottom)
    if min(crop) < 0 or max(crop) > 1 or shape.rotation:
        raise ValueError("Inspect extended or rotated pictures in PowerPoint")
    region = (round(w*crop[0]), round(h*crop[1]), round(w*crop[2]), round(h*crop[3]))
    piece = image.crop(region)
    ratio = shape.width / max(1, shape.height)
    if min(piece.size) == 0 or ratio <= 0:
        raise ValueError(f"P{page}: empty picture")
    issues = []
    if key in seen:
        issues.append(f"repeat of P{seen[key]}")
    seen.setdefault(key, page)
    if abs(piece.width / piece.height / ratio - 1) > .035:
        issues.append("check distortion")
    if piece.width * piece.height < .55 * w * h:
        issues.append("check cropped detail")
    if piece.width < shape.width / 914400 * 85:
        issues.append("check resolution")
    item = dict(sha256=key, pixels=[w, h], visible=list(piece.size),
                alt=shape._element.nvPicPr.cNvPr.get("descr", ""), review=issues)
    return item, image, piece


def profile(deck, sheet=None):
    prs = Presentation(str(deck))
    width, height = prs.slide_width, prs.slide_height
    rows, seen, thumbs = [], {}, []
    colors, fonts, sizes, titles, credits = (Counter() for _ in range(5))
    for n, slide in enumerate(prs.slides, 1):
        if slide._element.get("show", "1").lower() in ("0", "false", "off"):
            continue
        row = dict(page=n, text=0, notes=len("".join(spoken_text(slide).split())),
                   pictures=[], tables=[], charts=[], picture_pct=0, lines=0)
        left, right = [], []
        for s in slide.shapes:
            if s.left is None or s._element.xpath("./*/p:cNvPr[@hidden='1' or @hidden='true']"):
                continue
            if s.shape_type == MSO_SHAPE_TYPE.LINE:
                row["lines"] += 1
                continue
            if s.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    info, source, crop = inspect_picture(s, n, seen)
                except (OSError, ValueError, AttributeError, KeyError):
                    row["pictures"].append(dict(review=["inspect in native renderer"]))
                    continue
                row["picture_pct"] += round(100*s.width*s.height/(width*height), 1)
                info["side"] = "left" if s.left+s.width/2 < width/2 else "right"
                row["pictures"].append(info)
                if sheet is not None:
                    for im in (source, crop):
                        im.thumbnail((406, 212))
                    thumbs.append((n, source, crop))
            if s.has_chart:
                row["charts"].append(str(s.chart.chart_type))
            if s.has_table:
                row["tables"].append([len(s.table.rows), len(s.table.columns)])
            if s.has_text_frame and not s.text.strip():
                continue
            if .14 < (s.top+s.height/2)/height < .90:
                left.append(s.left / width)
                right.append(1-(s.left+s.width)/width)
            frames = [s.text_frame] if s.has_text_frame else []
            if s.has_table:
                frames = [cell.text_frame for cell in s.table.iter_cells()]
            for frame in frames:
                footer = s.top > height*.90 or s.name.startswith("PhotoCredit_")
                if not footer:
                    row["text"] += len("".join(frame.text.split()))
                for paragraph in frame.paragraphs:
                    for run in paragraph.runs:
                        font = run.font
                        if font.size:
                            target = credits if footer else titles if s.top < .14*height else sizes
                            target[round(font.size.pt, 1)] += 1
                        if font.name:
                            fonts[font.name] += 1
                        if font.color.type is not None and font.color.type == 1:
                            colors[str(font.color.rgb)] += 1
        row["margins_pct"] = [round(min(edges, default=0)*100, 1) for edges in (left, right)]
        rows.append(row)
    if thumbs:
        out = Image.new("RGB", (900, 250*len(thumbs)), "white")
        draw = ImageDraw.Draw(out)
        for j, (num, original, cropped) in enumerate(thumbs):
            for x, image, label in ((10, original, "original"), (460, cropped, "crop")):
                draw.text((x, j*250+2), f"P{num:02d}   {label}", fill="#303945", font=get_font(18, True))
                out.paste(image, (x, j*250+30))
        out.save(sheet)
    body = rows[2:-1] or rows
    stats = {k: median(r[k] for r in body) for k in ("text", "notes")} if body else {}
    return dict(sha256=hashlib.sha256(deck.read_bytes()).hexdigest(), pages=rows, median=stats,
                text_colors=colors.most_common(6), fonts=fonts.most_common(3),
                title_pt=titles.most_common(3), body_pt=sizes.most_common(5), small_pt=credits.most_common(3))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("reference", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--deck", type=Path)
    args = parser.parse_args()
    args.out.mkdir(parents=True, exist_ok=False)
    results = {}
    for label, path in (("reference", args.reference), ("candidate", args.deck)):
        if path:
            results[label] = profile(path, args.out / (label + ".png"))
            print(label, results[label]["median"], results[label]["body_pt"])
    (args.out / "profile.json").write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
