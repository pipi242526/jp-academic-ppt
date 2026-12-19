# -*- coding: utf-8 -*-
"""
prepare_photos.py — Convert user fieldwork photos (including iPhone .HEIC/.HEIF) into upright,
slide-ready JPEGs with silent-black-frame verification and an optional numbered contact sheet.

Usage:
    python3 scripts/prepare_photos.py <src_dir> <out_dir> [--sheet contact_sheet.png] [--max-px 2000]
"""
import argparse
import math
import shutil
import subprocess
import sys
from pathlib import Path
from PIL import Image, ImageDraw, ImageOps, ImageStat

PHOTO_EXTS = {".heic", ".heif", ".jpg", ".jpeg", ".png", ".webp"}


def is_black_frame(im: Image.Image, threshold: float = 1.0) -> bool:
    """Detect silent black output (e.g., sandboxed macOS sips failing HEVC decode)."""
    rgb = im.convert("RGB")
    means = ImageStat.Stat(rgb).mean
    return max(means) < threshold


def decode_heic_to_jpg(src: Path, dst: Path) -> None:
    """Decode HEIC/HEIF safely: prefer ffmpeg software HEVC decode (works in sandboxes),
    falling back to macOS sips or Pillow if available."""
    errors = []
    if shutil.which("ffmpeg"):
        res = subprocess.run(
            ["ffmpeg", "-y", "-v", "error", "-i", str(src), "-frames:v", "1", "-q:v", "3", str(dst)],
            capture_output=True, text=True
        )
        if res.returncode == 0 and dst.is_file():
            with Image.open(dst) as im:
                if not is_black_frame(im):
                    return
                errors.append("ffmpeg produced a black frame")
        else:
            errors.append(f"ffmpeg failed: {res.stderr.strip()}")

    if shutil.which("sips"):
        res = subprocess.run(
            ["sips", "-s", "format", "jpeg", "-s", "formatOptions", "90", str(src), "--out", str(dst)],
            capture_output=True, text=True
        )
        if res.returncode == 0 and dst.is_file():
            with Image.open(dst) as im:
                if not is_black_frame(im):
                    return
                errors.append("sips produced a silent black frame (HEVC hardware decoder unavailable)")
        else:
            errors.append(f"sips failed: {res.stderr.strip()}")

    try:
        with Image.open(src) as im:
            im.convert("RGB").save(dst, format="JPEG", quality=90)
        with Image.open(dst) as im:
            if not is_black_frame(im):
                return
            errors.append("Pillow produced a black frame")
    except Exception as exc:
        errors.append(f"Pillow failed: {exc}")

    if dst.is_file():
        dst.unlink()
    raise RuntimeError(f"Could not decode {src.name}: {'; '.join(errors)}")


def prepare_directory(src_dir: Path, out_dir: Path, *, max_px: int = 2000, quality: int = 88,
                      sheet_path: Path = None, cols: int = 4) -> list[dict]:
    src_dir = Path(src_dir)
    out_dir = Path(out_dir)
    if not src_dir.is_dir():
        raise FileNotFoundError(f"Source directory not found: {src_dir}")
    out_dir.mkdir(parents=True, exist_ok=True)

    sources = sorted(p for p in src_dir.iterdir() if p.is_file() and p.suffix.lower() in PHOTO_EXTS)
    results = []
    for src in sources:
        dst = out_dir / f"{src.stem}.jpg"
        if src.suffix.lower() in (".heic", ".heif"):
            decode_heic_to_jpg(src, dst)
            raw_path = dst
        else:
            raw_path = src

        with Image.open(raw_path) as im:
            im = ImageOps.exif_transpose(im).convert("RGB")
            if is_black_frame(im):
                raise RuntimeError(f"Black or empty image detected: {src.name}")
            im.thumbnail((max_px, max_px))
            im.save(dst, format="JPEG", quality=quality)
            iw, ih = im.size
        results.append({"source": src.name, "output": str(dst), "width": iw, "height": ih})

    if sheet_path and results:
        sheet_path = Path(sheet_path)
        sheet_path.parent.mkdir(parents=True, exist_ok=True)
        cw, ch = 460, 360
        rows = math.ceil(len(results) / cols)
        sheet = Image.new("RGB", (cols * cw, rows * ch), (245, 245, 245))
        draw = ImageDraw.Draw(sheet)
        for idx, item in enumerate(results):
            with Image.open(item["output"]) as im:
                thumb = im.copy()
                thumb.thumbnail((cw - 24, ch - 60))
            r, c = divmod(idx, cols)
            x0, y0 = c * cw, r * ch
            sheet.paste(thumb, (x0 + (cw - thumb.width) // 2, y0 + 10 + (ch - 60 - thumb.height) // 2))
            label = f"{idx + 1:02d} {Path(item['output']).stem} ({item['width']}x{item['height']})"
            draw.text((x0 + 12, y0 + ch - 42), label[:46], fill=(20, 20, 20))
        sheet.save(sheet_path)
    return results


def main():
    ap = argparse.ArgumentParser(description="Convert and verify fieldwork photos (HEIC/JPG/PNG) for slides.")
    ap.add_argument("src_dir")
    ap.add_argument("out_dir")
    ap.add_argument("--sheet", default=None, help="Optional contact sheet PNG path")
    ap.add_argument("--max-px", type=int, default=2000)
    ap.add_argument("--quality", type=int, default=88)
    ap.add_argument("--cols", type=int, default=4)
    args = ap.parse_args()
    items = prepare_directory(
        Path(args.src_dir), Path(args.out_dir),
        max_px=args.max_px, quality=args.quality,
        sheet_path=Path(args.sheet) if args.sheet else None, cols=args.cols
    )
    print(f"Prepared {len(items)} photo(s) in {args.out_dir}")
    if args.sheet and items:
        print(f"Contact sheet: {args.sheet}")


if __name__ == "__main__":
    main()
