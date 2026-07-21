"""
Template-fill PoC: drop paper content into a shape-name-marked template pptx.

Reads an already-generated paper's content artifacts (story_board.json,
narrative_content.json, figures.json) plus a marked template, and writes a filled
pptx (+ PNG). Only shapes whose names match the slot convention are touched; every
DECOR_* shape (and anything else) is preserved untouched.

Slot names:  TITLE, AUTHORS, SEC{n}_TITLE, SEC{n}_BODY, SEC{n}_FIG

Run:
  python -m src.template.template_filler \
    --template_pptx ./data/poc_template.pptx \
    --output_dir output/Neural_Encoding_and_Decoding_at_Scale \
    --out output/Neural_Encoding_and_Decoding_at_Scale/filled.pptx [--skip-figures]
"""

import argparse
import json
import re
import subprocess
from pathlib import Path

from pptx import Presentation
from pptx.util import Pt, Emu

from src.layout.text_height_measurement import measure_text_height
from utils.src.logging_utils import log_agent_info, log_agent_success, log_agent_warning, log_agent_error

NAME = "template_filler"
MEASURABLE_FONTS = ("Arial", "Helvetica Neue")   # fonts we have TTFs for
FONT_FLOOR = 12                                   # never shrink below this


def _strip_md(s: str) -> str:
    """PoC: render bullets as plain text (drop ** emphasis markers, keep bullet chars)."""
    return s.replace("**", "")


def _load_content(output_dir: str):
    content = Path(output_dir) / "content"
    sb = json.load(open(content / "story_board.json", encoding="utf-8"))
    sections = sb["spatial_content_plan"]["sections"]
    meta = json.load(open(content / "narrative_content.json", encoding="utf-8")).get("meta", {})
    figs = json.load(open(Path(output_dir) / "assets" / "figures.json", encoding="utf-8"))
    return sections, meta, figs


def _shape_index(slide):
    return {sh.name: sh for sh in slide.shapes}


def _template_style(tf):
    """capture (font_name, size_pt, bold, color_rgb, alignment) from the slot's first run."""
    name, size, bold, color, align = "Arial", 18.0, False, None, None
    try:
        p0 = tf.paragraphs[0]
        align = p0.alignment
        if p0.runs:
            r = p0.runs[0]
            if r.font.name:
                name = r.font.name
            if r.font.size:
                size = r.font.size.pt
            if r.font.bold is not None:
                bold = r.font.bold
            try:
                if r.font.color is not None and r.font.color.type is not None:
                    color = r.font.color.rgb
            except Exception:
                color = None
    except Exception:
        pass
    return name, size, bold, color, align


def _write_lines(tf, lines, name, size, bold, color, align):
    """replace the text frame content, keeping the template's typography."""
    tf.clear()
    tf.word_wrap = True
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        if align is not None:
            p.alignment = align
        if p.runs:
            r = p.runs[0]
            r.font.name = name
            r.font.size = Pt(size)
            r.font.bold = bold
            if color is not None:
                r.font.color.rgb = color


def _fit_size(text, width_in, height_in, font_name, start_size):
    """largest size <= start_size whose measured height fits height_in (floor-capped)."""
    measure_font = font_name if font_name in MEASURABLE_FONTS else "Arial"
    size = int(round(start_size))
    while size >= FONT_FLOOR:
        h = measure_text_height(text, width_in, measure_font, size)["optimal_height"]
        if h <= height_in:
            return size
        size -= 2
    return FONT_FLOOR


def fill_text(slide, sections, meta):
    idx = _shape_index(slide)
    jobs = [("TITLE", [meta.get("poster_title", "")]),
            ("AUTHORS", [meta.get("authors", "")])]
    for n, sec in enumerate(sections, start=1):
        jobs.append((f"SEC{n}_TITLE", [sec.get("section_title", "")]))
        jobs.append((f"SEC{n}_BODY", [_strip_md(x) for x in sec.get("text_content", [])]))

    for slot_name, lines in jobs:
        lines = [l for l in lines if l and l.strip()]
        sh = idx.get(slot_name)
        if sh is None or not sh.has_text_frame:
            log_agent_warning(NAME, f"text slot '{slot_name}' not found; skipping")
            continue
        tf = sh.text_frame
        fname, fsize, fbold, fcolor, falign = _template_style(tf)
        size = fsize
        if slot_name.endswith("_BODY") and lines:
            w_in = Emu(sh.width).inches
            h_in = Emu(sh.height).inches
            size = _fit_size("\n".join(lines), w_in, h_in, fname, fsize)
            if size < fsize:
                log_agent_info(NAME, f"{slot_name}: shrunk font {fsize:.0f}->{size} to fit")
        _write_lines(tf, lines, fname, size, fbold, fcolor, falign)
        log_agent_info(NAME, f"filled text slot '{slot_name}'")


def fill_figures(slide, sections, figs):
    idx = _shape_index(slide)
    for n, sec in enumerate(sections, start=1):
        va = sec.get("visual_assets", [])
        slot = idx.get(f"SEC{n}_FIG")
        if not va:
            if slot is not None:
                log_agent_warning(NAME, f"SEC{n}_FIG slot exists but section has no figure; leaving placeholder")
            continue
        if slot is None:
            log_agent_warning(NAME, f"section {n} has a figure but no SEC{n}_FIG slot; skipping")
            continue
        vid = va[0]["visual_id"]
        key = vid.replace("figure_", "").replace("table_", "")
        info = figs.get(key)
        if not info or not Path(info["path"]).exists():
            log_agent_warning(NAME, f"figure asset for {vid} not found; skipping SEC{n}_FIG")
            continue

        box_x, box_y, box_w, box_h = slot.left, slot.top, slot.width, slot.height
        pad = int(round(0.1 * 914400))       # 0.1" breathing room inside the slot
        avail_w = box_w - 2 * pad
        avail_h = box_h - 2 * pad
        aspect = info.get("aspect") or 1.0   # width / height
        fit_w = avail_w
        fit_h = int(fit_w / aspect)
        if fit_h > avail_h:
            fit_h = avail_h
            fit_w = int(fit_h * aspect)
        off_x = box_x + (box_w - fit_w) // 2
        off_y = box_y + (box_h - fit_h) // 2

        # add the image first (atomic), then remove the marker rectangle
        slide.shapes.add_picture(info["path"], off_x, off_y, fit_w, fit_h)
        sp = slot._element
        sp.getparent().remove(sp)
        log_agent_info(NAME, f"placed {vid} into SEC{n}_FIG")


def _to_png(pptx_path: Path):
    out_dir = pptx_path.parent
    for lo in ["/opt/homebrew/bin/soffice",
               "/Applications/LibreOffice.app/Contents/MacOS/soffice", "soffice", "libreoffice"]:
        try:
            r = subprocess.run([lo, "--headless", "--convert-to", "png", "--outdir",
                                str(out_dir), str(pptx_path)],
                               capture_output=True, text=True, timeout=120)
            if r.returncode == 0:
                png = out_dir / (pptx_path.stem + ".png")
                if png.exists():
                    return str(png)
        except (subprocess.SubprocessError, FileNotFoundError):
            continue
    return None


def main():
    ap = argparse.ArgumentParser(description="Template-fill PoC")
    ap.add_argument("--template_pptx", required=True)
    ap.add_argument("--output_dir", required=True, help="paper output dir with content/ and assets/")
    ap.add_argument("--out", required=True, help="path for the filled pptx")
    ap.add_argument("--skip-figures", action="store_true", help="text only (phase 2a)")
    args = ap.parse_args()

    sections, meta, figs = _load_content(args.output_dir)
    log_agent_info(NAME, f"loaded {len(sections)} sections; title='{meta.get('poster_title','')}'")

    prs = Presentation(args.template_pptx)
    slide = prs.slides[0]

    fill_text(slide, sections, meta)
    if args.skip_figures:
        log_agent_info(NAME, "skipping figures (text-only phase 2a)")
    else:
        fill_figures(slide, sections, figs)

    prs.save(args.out)
    log_agent_success(NAME, f"saved filled pptx: {args.out}")
    png = _to_png(Path(args.out))
    if png:
        log_agent_success(NAME, f"rendered PNG: {png}")
    else:
        log_agent_error(NAME, "PNG conversion failed")


if __name__ == "__main__":
    main()
