"""
style precedence resolver: single choke point for "which style value wins".

precedence for every field: style_scheme  >  existing state value  >  config default.

v1 implements COLORS only. font family / size resolvers land in the next step but
will follow the same precedence pattern here so agents keep a single import site.
"""

from typing import Dict, Any, Optional

# color roles that make a color_scheme "complete" for the downstream consumers
# (section_title_designer, font_agent, renderer).
REQUIRED_COLOR_KEYS = ("theme", "mono_light", "mono_dark", "text", "text_on_theme", "contrast")


def get_color(state: Dict[str, Any], role: str, fallback: Optional[str] = None) -> Optional[str]:
    """resolve a single color role: style_scheme.colors > color_scheme > fallback."""
    ss_colors = (state.get("style_scheme") or {}).get("colors", {}) or {}
    if ss_colors.get(role):
        return ss_colors[role]
    cs = state.get("color_scheme") or {}
    if cs.get(role):
        return cs[role]
    return fallback


def color_scheme_is_complete(state: Dict[str, Any]) -> bool:
    """true if state already holds a full color_scheme (so color_agent can skip)."""
    cs = state.get("color_scheme") or {}
    return all(cs.get(k) for k in REQUIRED_COLOR_KEYS)


def build_color_scheme(state: Dict[str, Any]) -> Optional[Dict[str, str]]:
    """
    build a complete color_scheme from an extracted theme seed.

    reuses color_agent's palette-generation algorithm (mono variants + WCAG contrast)
    so a pptx-sourced palette is identical in shape/quality to a logo-sourced one.
    any explicit colors present in style_scheme.colors override the generated ones.
    returns None if no theme seed was extracted.
    """
    theme = get_color(state, "theme", None)
    if not theme:
        return None

    # lazy import avoids a module-load dependency from src.style -> src.agents
    from src.agents.color_agent import ColorAgent

    ca = ColorAgent()
    scheme = ca._generate_color_scheme(theme)
    scheme = ca._add_contrast_color(scheme)

    overrides = (state.get("style_scheme") or {}).get("colors", {}) or {}

    # explicit palette-role overrides (none emitted in v1, but honored if present)
    for key in ("mono_light", "mono_dark", "text_on_theme", "contrast"):
        if overrides.get(key):
            scheme[key] = overrides[key]

    # atomic background + body-text pair: apply both or neither.
    # body_text maps onto color_scheme["text"] — the key font_agent/renderer read for body.
    bg = overrides.get("background")
    body = overrides.get("body_text")
    if bg and body:
        scheme["background"] = bg
        scheme["text"] = body

    return scheme
