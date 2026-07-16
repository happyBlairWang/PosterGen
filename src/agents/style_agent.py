"""
style agent: extract design style from a reference .pptx (path 2 — no vision LLM).

thin orchestrator only. it wires together:
  - pptx_reader   : raw python-pptx dump
  - style_analyzer: heuristics -> style_scheme
  - style_resolver: build a complete color_scheme from the extracted theme seed

v1 extracts COLORS only. if a reference deck is provided and a theme color is found,
this agent populates BOTH state["style_scheme"] and state["color_scheme"], so the
existing downstream consumers pick up the pptx colors with no changes, and color_agent
can skip its logo extraction. if no reference deck is given, this is a no-op passthrough.
"""

import json
from pathlib import Path
from typing import Dict, Any

from src.state.poster_state import PosterState
from src.style.pptx_reader import read_pptx
from src.style.style_analyzer import analyze_style
from src.style.style_resolver import build_color_scheme
from utils.src.logging_utils import log_agent_info, log_agent_success, log_agent_warning, log_agent_error


class StyleAgent:
    def __init__(self):
        self.name = "style_agent"

    def __call__(self, state: PosterState) -> PosterState:
        ref = state.get("reference_pptx_path")

        if not ref or not Path(ref).exists():
            log_agent_info(self.name, "no reference pptx provided; skipping style extraction")
            state["style_scheme"] = None
            state["current_agent"] = self.name
            return state

        log_agent_info(self.name, f"reading reference deck: {Path(ref).name}")
        try:
            raw = read_pptx(ref)
            style_scheme = analyze_style(raw)
            state["style_scheme"] = style_scheme
            state["current_agent"] = self.name

            theme = style_scheme.get("colors", {}).get("theme")
            if theme:
                scheme = build_color_scheme(state)
                if scheme:
                    state["color_scheme"] = scheme
                    log_agent_success(self.name, f"extracted theme {theme} from reference deck")
            else:
                log_agent_warning(self.name, "no usable color found in reference deck; falling back to color_agent")

            self._save(state)

        except Exception as e:
            log_agent_error(self.name, f"style extraction failed: {e}; falling back to color_agent")
            state["style_scheme"] = None
            state["current_agent"] = self.name

        return state

    def _save(self, state: PosterState):
        output_dir = Path(state["output_dir"]) / "content"
        output_dir.mkdir(parents=True, exist_ok=True)
        with open(output_dir / "style_scheme.json", "w", encoding="utf-8") as f:
            json.dump(state.get("style_scheme") or {}, f, indent=2)


def style_agent_node(state: PosterState) -> Dict[str, Any]:
    result = StyleAgent()(state)
    return {
        **state,
        "style_scheme": result.get("style_scheme"),
        "color_scheme": result.get("color_scheme"),
        "current_agent": result.get("current_agent"),
        "errors": result.get("errors", []),
    }
