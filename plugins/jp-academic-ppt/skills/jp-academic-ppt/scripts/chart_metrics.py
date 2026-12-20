"""Shared estimates in centimetres. Generation and QA use different safety margins."""


def label_width(text: str, size_pt: float, bold: bool = True) -> float:
    """Conservative width estimate (cm) for a chart data label in Meiryo (+8% Mac CoreText safety margin)."""
    em = sum(
        0.32 if ch in ".,:" else (0.95 if ch == "%" else (0.64 if ord(ch) < 128 else 1.04))
        for ch in text
    )
    if bold:
        em *= 1.04
    return em * size_pt * 0.0352778 * 1.08


def bar_geometry(width, categories, series, gap, overlap):
    slot = width * 0.86 / max(1, categories)
    spacing = max(0.0, -overlap / 100.0)
    bar = slot / (max(1, series) + max(0, series - 1) * spacing + gap / 100.0)
    return slot, bar, bar * spacing


def widest_label(series, fmt, default=""):
    suffix = fmt.split('"')[1] if '"' in fmt else ""
    decimals = 1 if "0.0" in fmt else 0
    values = (f"{float(v):.{decimals}f}{suffix}" for row in series for v in row.values if v is not None)
    return max(values, key=lambda v: label_width(v, 1), default=default)
