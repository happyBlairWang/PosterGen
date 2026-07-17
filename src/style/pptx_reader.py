"""
pure python-pptx reader: dumps raw style-relevant data from a reference .pptx

no interpretation happens here. we just walk slides -> shapes -> runs and record
whatever fonts / colors / geometry the deck actually contains. all inheritance is
left unresolved (values may be None); the analyzer decides what to make of it.
"""

from typing import Dict, Any, List, Optional, Tuple
from pptx import Presentation
from pptx.enum.dml import MSO_FILL

EMU_PER_INCH = 914400.0


def _emu_to_in(val) -> Optional[float]:
    if val is None:
        return None
    try:
        return round(val / EMU_PER_INCH, 4)
    except Exception:
        return None


def _shape_fill_info(shape) -> Tuple[Optional[str], List[str]]:
    """
    return (solid_rgb_hex_or_None, gradient_stop_hexes).

    solid fills populate the first element (theme/surface logic stays solid-only);
    gradient stops go in the second so a full-bleed gradient background can still be
    reduced to a color without polluting theme candidates.
    """
    try:
        fill = shape.fill
        if fill.type is None:
            return None, []
        if fill.type == MSO_FILL.SOLID:
            try:
                return str(fill.fore_color.rgb), []  # raises for theme-referenced colors
            except Exception:
                return None, []
        if fill.type == MSO_FILL.GRADIENT:
            stops = []
            try:
                for gs in fill.gradient_stops:
                    try:
                        stops.append(str(gs.color.rgb))
                    except Exception:
                        pass
            except Exception:
                pass
            return None, stops
    except Exception:
        return None, []
    return None, []


def _shape_line(shape) -> Optional[Dict[str, Any]]:
    """return {'rgb', 'width_pt'} for a shape outline, or None."""
    try:
        line = shape.line
        rgb = None
        width_pt = None
        try:
            rgb = str(line.color.rgb)
        except Exception:
            rgb = None
        try:
            if line.width is not None:
                width_pt = round(line.width.pt, 2)
        except Exception:
            width_pt = None
        if rgb is None and width_pt is None:
            return None
        return {"rgb": rgb, "width_pt": width_pt}
    except Exception:
        return None


def _run_color(run) -> Tuple[Optional[str], Optional[str]]:
    """return (color_kind, rgb_hex). kind is 'rgb' | 'theme' | None."""
    try:
        color = run.font.color
        if color is None or color.type is None:
            return (None, None)
        try:
            return ("rgb", str(color.rgb))  # raises for scheme/theme colors
        except Exception:
            return ("theme", None)
    except Exception:
        return (None, None)


def _read_runs(text_frame) -> List[Dict[str, Any]]:
    runs = []
    for para in text_frame.paragraphs:
        line_spacing = None
        alignment = None
        level = None
        try:
            line_spacing = para.line_spacing
        except Exception:
            pass
        try:
            alignment = str(para.alignment) if para.alignment is not None else None
        except Exception:
            pass
        try:
            level = para.level
        except Exception:
            pass

        for run in para.runs:
            text = run.text or ""
            if not text.strip():
                continue
            size_pt = None
            try:
                if run.font.size is not None:
                    size_pt = round(run.font.size.pt, 2)
            except Exception:
                size_pt = None
            color_kind, color_rgb = _run_color(run)
            runs.append({
                "text": text,
                "font_name": run.font.name,
                "size_pt": size_pt,
                "bold": run.font.bold,
                "italic": run.font.italic,
                "color_kind": color_kind,
                "color_rgb": color_rgb,
                "para_level": level,
                "para_alignment": alignment,
                "line_spacing": line_spacing,
            })
    return runs


def _read_bg_fill(fill) -> Optional[Dict[str, Any]]:
    """interpret one background FillFormat. returns None to mean 'inherit / nothing here'."""
    try:
        ftype = fill.type
    except Exception:
        return None
    if ftype is None:
        return None
    if ftype == MSO_FILL.SOLID:
        try:
            return {"fill_type": "solid", "rgb": str(fill.fore_color.rgb), "stops": []}
        except Exception:
            return {"fill_type": "solid-theme", "rgb": None, "stops": []}
    if ftype == MSO_FILL.GRADIENT:
        stops = []
        try:
            for gs in fill.gradient_stops:
                try:
                    stops.append(str(gs.color.rgb))
                except Exception:
                    pass
        except Exception:
            pass
        return {"fill_type": "gradient", "rgb": None, "stops": stops}
    if ftype == MSO_FILL.PICTURE:
        return {"fill_type": "picture", "rgb": None, "stops": []}
    if ftype == MSO_FILL.PATTERNED:
        return {"fill_type": "pattern", "rgb": None, "stops": []}
    # BACKGROUND (inherit) or anything else -> treat as 'nothing at this level'
    return None


def read_slide_background(slide) -> Dict[str, Any]:
    """resolve a slide's background by walking slide -> layout -> master."""
    levels = []
    try:
        levels.append(("slide", slide.background.fill))
    except Exception:
        pass
    try:
        layout = slide.slide_layout
        levels.append(("layout", layout.background.fill))
        levels.append(("master", layout.slide_master.background.fill))
    except Exception:
        pass

    for source_level, fill in levels:
        info = _read_bg_fill(fill)
        if info is not None:
            return {**info, "source_level": source_level}
    return {"fill_type": "none", "rgb": None, "stops": [], "source_level": None}


def read_pptx(path: str) -> Dict[str, Any]:
    """read a reference deck into a raw, uninterpreted style-data dict."""
    prs = Presentation(path)

    slide_w_in = _emu_to_in(prs.slide_width)
    slide_h_in = _emu_to_in(prs.slide_height)

    slides = []
    for s_idx, slide in enumerate(prs.slides):
        shapes = []
        for shape in slide.shapes:
            geom = {
                "left": _emu_to_in(getattr(shape, "left", None)),
                "top": _emu_to_in(getattr(shape, "top", None)),
                "width": _emu_to_in(getattr(shape, "width", None)),
                "height": _emu_to_in(getattr(shape, "height", None)),
            }
            shape_type = None
            try:
                shape_type = str(shape.shape_type) if shape.shape_type is not None else None
            except Exception:
                shape_type = None

            text_runs = []
            if getattr(shape, "has_text_frame", False):
                try:
                    text_runs = _read_runs(shape.text_frame)
                except Exception:
                    text_runs = []

            fill_rgb, fill_stops = _shape_fill_info(shape)
            shapes.append({
                "name": getattr(shape, "name", None),
                "shape_type": shape_type,
                "geom_in": geom,
                "fill_rgb": fill_rgb,
                "fill_stops": fill_stops,
                "line": _shape_line(shape),
                "text_runs": text_runs,
            })
        slides.append({"index": s_idx, "shapes": shapes})

    slide_background = None
    if len(prs.slides) > 0:
        slide_background = read_slide_background(prs.slides[0])

    return {
        "source": path,
        "slide_dims_in": [slide_w_in, slide_h_in],
        "slide_count": len(slides),
        "slide_background": slide_background,
        "slides": slides,
    }
