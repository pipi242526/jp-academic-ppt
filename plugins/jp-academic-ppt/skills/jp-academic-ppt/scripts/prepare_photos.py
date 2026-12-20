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
from tempfile import TemporaryDirectory
from itertools import count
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
    if dst.exists() or dst.is_symlink():
        raise FileExistsError(dst)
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
            ImageOps.exif_transpose(im).convert("RGB").save(dst, format="JPEG", quality=90)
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
    if src_dir.resolve() == out_dir.resolve():
        raise ValueError("Use a separate output directory to protect source photos")
    if max_px < 1 or cols < 1 or not 1 <= quality <= 100:
        raise ValueError("Use positive size/columns and quality 1..100")
    if sheet_path:
        sheet_path = Path(sheet_path)
        if sheet_path.exists() or sheet_path.is_symlink():
            raise FileExistsError(sheet_path)
        if sheet_path.resolve().parent == src_dir.resolve():
            raise ValueError("Keep the contact sheet outside the source directory")
        sheet_path.parent.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    sources = sorted(p for p in src_dir.iterdir() if p.is_file() and p.suffix.lower() in PHOTO_EXTS)
    results = []
    with TemporaryDirectory() as tmp:
        for i, src in enumerate(sources):
            raw_path = src
            if src.suffix.lower() in (".heic", ".heif"):
                raw_path = Path(tmp) / f"{i}.jpg"
                decode_heic_to_jpg(src, raw_path)
            with Image.open(raw_path) as raw:
                im = ImageOps.exif_transpose(raw).convert("RGB")
            if is_black_frame(im):
                raise RuntimeError(f"Black or empty image detected: {src.name}")
            im.thumbnail((max_px, max_px))
            for number in count(1):
                suffix = "" if number == 1 else f"-{number}"
                dst = out_dir / f"{src.stem}{suffix}.jpg"
                if sheet_path and dst.resolve() == sheet_path.resolve():
                    continue
                try:
                    stream = dst.open("xb")
                except FileExistsError:
                    continue
                try:
                    with stream:
                        im.save(stream, format="JPEG", quality=quality)
                except Exception:
                    dst.unlink(missing_ok=True)
                    raise
                break
            results.append(dict(source=src.name, output=str(dst), width=im.width, height=im.height))

    if sheet_path and results:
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
        with sheet_path.open("xb") as stream:
            sheet.save(stream, format="PNG")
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
