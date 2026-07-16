"""
heuristic style analysis: raw pptx data -> style_scheme

v1 scope: COLORS ONLY. we pick a single "theme" seed color from the deck (the most
prominent non-neutral color), analogous to how color_agent picks a seed from the
affiliation logo. the full palette is derived later (style_resolver) by reusing
color_agent's palette-generation algorithm, so the output stays consistent.

fonts / sizes / spacing are intentionally left out until the next step.
"""

from typing import Dict, Any, List, Optional, Tuple
from collections import Counter


def _hex_to_rgb(hex_str: str) -> Optional[Tuple[int, int, int]]:
    h = hex_str.lstrip("#")
    if len(h) != 6:
        return None
    try:
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except Exception:
        return None


def _is_neutral(hex_str: str) -> bool:
    """white / near-white, black / near-black, or low-saturation gray -> neutral."""
    rgb = _hex_to_rgb(hex_str)
    if rgb is None:
        return True
    r, g, b = rgb
    mx, mn = max(r, g, b), min(r, g, b)
    if mx >= 235 and mn >= 235:      # near white
        return True
    if mx <= 25:                     # near black
        return True
    if (mx - mn) <= 15:              # gray (no meaningful hue)
        return True
    return False


def _saturation(hex_str: str) -> float:
    rgb = _hex_to_rgb(hex_str)
    if rgb is None:
        return 0.0
    r, g, b = rgb
    mx, mn = max(r, g, b), min(r, g, b)
    return 0.0 if mx == 0 else (mx - mn) / mx


def _collect_candidate_colors(raw: Dict[str, Any]) -> Counter:
    """
    area-weighted tally of non-neutral colors.

    each solid fill contributes its shape area (width*height, in inches^2), so a
    single large banner outweighs several small accent bars — matching how a human
    reads "the main color". text-run colors are intentionally NOT used for the theme
    seed (a text color has no independent area, and it's reserved for v2 font work).
    """
    counter: Counter = Counter()
    for slide in raw.get("slides", []):
        for shape in slide.get("shapes", []):
            fill = shape.get("fill_rgb")
            if not fill or _is_neutral(fill):
                continue
            geom = shape.get("geom_in", {}) or {}
            w, h = geom.get("width"), geom.get("height")
            area = (w * h) if (w and h) else 0.0
            counter[fill.upper()] += area
    return counter


def _pick_theme(counter: Counter) -> Optional[str]:
    """most frequent non-neutral color; ties broken by higher saturation."""
    if not counter:
        return None
    best = sorted(
        counter.items(),
        key=lambda kv: (kv[1], _saturation(kv[0])),
        reverse=True,
    )
    return "#" + best[0][0]


def analyze_style(raw: Dict[str, Any]) -> Dict[str, Any]:
    """produce a v1 style_scheme (colors-only) from raw pptx data."""
    warnings: List[str] = []
    colors: Dict[str, str] = {}

    counter = _collect_candidate_colors(raw)
    theme = _pick_theme(counter)
    if theme:
        colors["theme"] = theme
    else:
        warnings.append("no non-neutral color found in reference deck; color takeover skipped")

    return {
        "colors": colors,
        "fonts": {},              # reserved for next step
        "font_size_ratios": {},   # reserved for next step
        "meta": {
            "source_pptx": raw.get("source"),
            "slide_dims_in": raw.get("slide_dims_in"),
            "coverage": {
                "colors": bool(colors.get("theme")),
                "theme_colors": False,   # theme-XML resolution deferred to v2
                "fonts": False,
                "sizes": False,
            },
            "candidate_colors": [
                {"hex": "#" + h, "area_in2": round(w, 1)} for h, w in counter.most_common(8)
            ],
            "warnings": warnings,
        },
    }
