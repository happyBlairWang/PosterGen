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


# --- background + paired body-text extraction (Step B) ---

DOMINANCE_THRESHOLD = 0.6   # dominant on-background text color must cover >= 60% of chars
SURFACE_MATCH_TOL = 16      # per-channel RGB distance for "surface ≈ background"


def _hex_dist(a: str, b: str) -> int:
    ra, rb = _hex_to_rgb(a), _hex_to_rgb(b)
    if ra is None or rb is None:
        return 999
    return max(abs(ra[i] - rb[i]) for i in range(3))


def _reduce_background(bg_raw: Optional[Dict[str, Any]]) -> Tuple[Optional[str], str]:
    """raw slide-background dict -> (flat hex or None, source label)."""
    if not bg_raw:
        return None, "none"
    ft = bg_raw.get("fill_type")
    lvl = bg_raw.get("source_level")
    if ft == "solid" and bg_raw.get("rgb"):
        return "#" + bg_raw["rgb"].upper(), ("solid" if lvl == "slide" else f"inherited-{lvl}")
    if ft == "gradient":
        stops = [s for s in bg_raw.get("stops", []) if s]
        if not stops:
            return None, "gradient-empty"
        best = max(stops, key=lambda s: _saturation("#" + s))  # most saturated; ties -> first
        return "#" + best.upper(), "gradient-stop"
    return None, ft or "none"   # solid-theme / picture / pattern / none


FULLBLEED_COVERAGE = 0.95   # a shape covering >= 95% of the slide counts as the background


def _fullbleed_background(raw: Dict[str, Any]) -> Optional[str]:
    """when the slide has no real background, treat the largest full-bleed shape as one."""
    dims = raw.get("slide_dims_in") or [None, None]
    W, H = dims[0], dims[1]
    if not W or not H:
        return None
    slide_area = W * H
    best_hex, best_area = None, 0.0
    for slide in raw.get("slides", []):
        for shape in slide.get("shapes", []):
            g = shape.get("geom_in", {}) or {}
            w, h = g.get("width"), g.get("height")
            if not w or not h:
                continue
            area = w * h
            if area < FULLBLEED_COVERAGE * slide_area or area <= best_area:
                continue
            rgb = shape.get("fill_rgb")
            stops = [s for s in (shape.get("fill_stops") or []) if s]
            if rgb:
                best_hex, best_area = "#" + rgb.upper(), area
            elif stops:
                rep = max(stops, key=lambda s: _saturation("#" + s))
                best_hex, best_area = "#" + rep.upper(), area
    return best_hex


def _extract_body_text_color(raw: Dict[str, Any], bg_hex: str) -> Tuple[Optional[str], float]:
    """dominant color (by char count) of text that sits ON the background surface."""
    char_by_color: Counter = Counter()
    total = 0
    for slide in raw.get("slides", []):
        for shape in slide.get("shapes", []):
            surface = shape.get("fill_rgb")
            surface_hex = ("#" + surface.upper()) if surface else bg_hex  # transparent -> bg
            if _hex_dist(surface_hex, bg_hex) > SURFACE_MATCH_TOL:
                continue
            for run in shape.get("text_runs", []):
                if run.get("color_kind") == "rgb" and run.get("color_rgb"):
                    n = len((run.get("text") or "").strip())
                    if n <= 0:
                        continue
                    char_by_color["#" + run["color_rgb"].upper()] += n
                    total += n
    if total == 0:
        return None, 0.0
    color, cnt = char_by_color.most_common(1)[0]
    return color, cnt / total


def _extract_bg_and_body(raw: Dict[str, Any]) -> Dict[str, Any]:
    """
    atomic extraction: (background, body_text) succeed together or not at all.

    fallback conditions (any -> applied=False, neither field emitted):
      1. no flat background color (picture/pattern/theme-ref/none/empty gradient)
      2. no text sits on the background surface
      3. on-background text has no dominant color (< DOMINANCE_THRESHOLD)
    """
    bg_hex, source = _reduce_background(raw.get("slide_background"))
    if not bg_hex:
        # no slide-level background -> try a full-bleed background shape
        fb = _fullbleed_background(raw)
        if fb:
            bg_hex, source = fb, "fullbleed-shape"
    result = {
        "colors": {},
        "meta": {"source": source, "raw": raw.get("slide_background"),
                 "body_text_coverage": 0.0, "applied": False, "fallback_reason": None},
    }
    if not bg_hex:
        result["meta"]["fallback_reason"] = "no_flat_background"
        return result

    body_text, coverage = _extract_body_text_color(raw, bg_hex)
    result["meta"]["body_text_coverage"] = round(coverage, 3)
    if body_text is None:
        result["meta"]["fallback_reason"] = "no_text_on_background"
        return result
    if coverage < DOMINANCE_THRESHOLD:
        result["meta"]["fallback_reason"] = "no_dominant_text_color"
        return result

    result["colors"] = {"background": bg_hex, "body_text": body_text}
    result["meta"]["applied"] = True
    return result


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

    # background + paired body text (atomic)
    bg = _extract_bg_and_body(raw)
    colors.update(bg["colors"])   # adds background+body_text only on success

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
                "background": bg["meta"]["applied"],
                "fonts": False,
                "sizes": False,
            },
            "candidate_colors": [
                {"hex": "#" + h, "area_in2": round(w, 1)} for h, w in counter.most_common(8)
            ],
            "background": bg["meta"],
            "warnings": warnings,
        },
    }
