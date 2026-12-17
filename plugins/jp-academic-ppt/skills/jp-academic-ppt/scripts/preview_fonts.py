"""Shared font selection for Pillow previews on all hosts."""

import os
from functools import lru_cache

from PIL import ImageFont


def _pick_font(candidates):
    for p in candidates:
        if p and os.path.exists(p):
            return p
    return None


FONT_REG = _pick_font(
    [
        os.getenv("JP_PPT_FONT"),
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
            os.getenv("JP_PPT_FONT_BOLD"),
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
            os.getenv("JP_PPT_FONT_ZH"),
            "/System/Library/Fonts/Hiragino Sans GB.ttc",
            "C:/Windows/Fonts/msyh.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        ]
    )
    or FONT_REG
)


@lru_cache(maxsize=128)
def load_font(path, size):
    if not path:
        raise OSError("Install a CJK font or set JP_PPT_FONT to a Japanese font file.")
    return ImageFont.truetype(path, size)


def get_font(size_px, bold=False):
    return load_font(FONT_BLD if bold else FONT_REG, max(8, int(round(size_px))))
