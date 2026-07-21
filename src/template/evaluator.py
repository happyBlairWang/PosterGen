"""
Template-fill evaluator.

Stage 1 (objective spec-check): compare a filled pptx against the TEMPLATE it was
built from + the expected story_board content. This is the deterministic bug-catcher:
  - DECOR integrity   (DECOR_* shapes unchanged vs template: existence/geometry/fill/text/z-order)
  - SLOT geometry     (each slot's position/size unchanged vs template)
  - SLOT content      (each text slot == expected story_board content; no leftovers)
  - Typography        (font family/bold/color preserved vs template; size noted if shrunk)
  - Overflow          (measured text height vs slot box height)

Stages 2 (GT structural diff) and 3 (vision LLM) are added later.

Run:  python -m src.template.evaluator --stage 1 \
        --template ./data/poc_template.pptx \
        --filled  output/.../filled_text_only.pptx \
        --output_dir output/...
"""

import argparse
from pptx import Presentation
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE

from src.template.template_filler import _load_content, _strip_md
from src.layout.text_height_measurement import measure_text_height

EMU_PER_IN = 914400.0
GEOM_TOL = 9144          # 0.01"
OVERFLOW_TOL_IN = 0.10   # allow small slack before calling overflow

TEXT_SLOTS = ["TITLE", "AUTHORS"] + \
    [f"SEC{n}_{k}" for n in range(1, 7) for k in ("TITLE", "BODY")]


# ---------- shape readers ----------
def _shapes_by_name(slide):
    d = {}
    for i, sh in enumerate(slide.shapes):
        d.setdefault(sh.name, []).append((i, sh))
    return d


def _text(sh):
    if not sh.has_text_frame:
        return ""
    return "\n".join(p.text for p in sh.text_frame.paragraphs).strip()


def _norm(s):
    return " ".join((s or "").split())


def _geom(sh):
    return (sh.left, sh.top, sh.width, sh.height)


def _geom_in(sh):
    return tuple(round((v or 0) / EMU_PER_IN, 3) for v in _geom(sh))


def _fill_sig(sh):
    try:
        f = sh.fill
        t = f.type
        if t is None:
            return ("inherit",)
        if t == MSO_FILL.SOLID:
            try:
                return ("solid", str(f.fore_color.rgb))
            except Exception:
                return ("solid", "theme")
        if t == MSO_FILL.GRADIENT:
            stops = []
            try:
                for gs in f.gradient_stops:
                    try:
                        stops.append(str(gs.color.rgb))
                    except Exception:
                        stops.append("?")
            except Exception:
                pass
            return ("gradient", tuple(stops))
        if t == MSO_FILL.BACKGROUND:
            return ("none",)
        return (str(t),)
    except Exception:
        return ("err",)


def _first_run_font(sh):
    name = size = bold = color = None
    try:
        for p in sh.text_frame.paragraphs:
            if p.runs:
                r = p.runs[0]
                name = r.font.name
                size = r.font.size.pt if r.font.size else None
                bold = r.font.bold
                try:
                    color = str(r.font.color.rgb) if (r.font.color and r.font.color.type is not None) else None
                except Exception:
                    color = None
                break
    except Exception:
        pass
    return name, size, bold, color


def _geom_close(a, b):
    return all(abs((x or 0) - (y or 0)) <= GEOM_TOL for x, y in zip(a, b))


# ---------- stage 1 ----------
def stage1(template_path, filled_path, output_dir):
    tpl = Presentation(template_path).slides[0]
    fil = Presentation(filled_path).slides[0]
    tmap = _shapes_by_name(tpl)
    fmap = _shapes_by_name(fil)

    sections, meta, figs = _load_content(output_dir)
    expected = {"TITLE": meta.get("poster_title", ""), "AUTHORS": meta.get("authors", "")}
    for n, sec in enumerate(sections, start=1):
        expected[f"SEC{n}_TITLE"] = sec.get("section_title", "")
        expected[f"SEC{n}_BODY"] = "\n".join(_strip_md(x) for x in sec.get("text_content", []))

    issues = []   # (severity, category, shape, detail)

    def add(sev, cat, shape, detail):
        issues.append({"severity": sev, "category": cat, "shape": shape, "detail": detail})

    # --- DECOR integrity ---
    decor_names = [n for n in tmap if n.startswith("DECOR_")]
    for name in decor_names:
        _, tsh = tmap[name][0]
        if name not in fmap:
            add("BUG", "decor-missing", name, "DECOR shape absent in filled output")
            continue
        fi, fsh = fmap[name][0]
        if not _geom_close(_geom(tsh), _geom(fsh)):
            add("BUG", "decor-geometry", name, f"geom {_geom_in(tsh)} -> {_geom_in(fsh)}")
        if _fill_sig(tsh) != _fill_sig(fsh):
            add("BUG", "decor-fill", name, f"fill {_fill_sig(tsh)} -> {_fill_sig(fsh)}")
        if _norm(_text(tsh)) != _norm(_text(fsh)):
            add("BUG", "decor-text", name, f"text '{_text(tsh)}' -> '{_text(fsh)}'")

    # --- z-order of DECOR (something inserted before a decor shape?) ---
    tpl_order = [sh.name for sh in tpl.shapes]
    fil_order = [sh.name for sh in fil.shapes]
    # index of each decor in each order; flag if relative order to slots changed
    for name in decor_names:
        if name in fil_order and name in tpl_order:
            # how many non-decor shapes precede it (paint over-risk)
            fi = fil_order.index(name)
            preceding_new = [x for x in fil_order[:fi] if x not in tpl_order]
            if preceding_new:
                add("WARN", "decor-zorder", name, f"new shapes before it: {preceding_new}")

    # --- SLOT geometry + content + typography + overflow ---
    for name in TEXT_SLOTS:
        if name not in tmap:
            continue
        _, tsh = tmap[name][0]
        if name not in fmap:
            add("BUG", "slot-missing", name, "slot absent in filled output")
            continue
        _, fsh = fmap[name][0]

        # geometry
        if not _geom_close(_geom(tsh), _geom(fsh)):
            add("BUG", "slot-geometry", name, f"geom {_geom_in(tsh)} -> {_geom_in(fsh)}")

        ftext = _text(fsh)
        # leftover placeholder?
        if "{{" in ftext or ftext.strip() == name or "placeholder" in ftext.lower():
            add("BUG", "leftover", name, f"still placeholder: '{ftext[:40]}'")

        # content vs story_board
        exp = expected.get(name)
        if exp is not None:
            if _norm(ftext) != _norm(exp):
                add("WARN", "content-mismatch", name,
                    f"expected '{_norm(exp)[:45]}...' got '{_norm(ftext)[:45]}...'")

        # typography vs template
        tn, ts, tb, tc = _first_run_font(tsh)
        fn, fs, fb, fc = _first_run_font(fsh)
        if fn != tn:
            add("BUG", "typo-font", name, f"font {tn} -> {fn}")
        if fb != tb:
            add("WARN", "typo-bold", name, f"bold {tb} -> {fb}")
        if fc != tc:
            add("WARN", "typo-color", name, f"color {tc} -> {fc}")
        if ts and fs and abs(ts - fs) > 0.5:
            sev = "INFO" if fs < ts else "BUG"   # shrink is allowed; growth is not
            add(sev, "typo-size", name, f"size {ts} -> {fs} ({'shrunk' if fs<ts else 'GREW'})")

        # overflow: measured text height vs box height
        if ftext:
            w_in = (fsh.width or 0) / EMU_PER_IN
            h_in = (fsh.height or 0) / EMU_PER_IN
            font_name = fn if fn in ("Arial", "Helvetica Neue") else "Arial"
            font_size = int(round(fs)) if fs else 18
            try:
                need = measure_text_height(ftext, w_in, font_name, font_size)["optimal_height"]
                if need > h_in + OVERFLOW_TOL_IN:
                    add("BUG", "overflow", name,
                        f"needs {need:.2f}\" but box is {h_in:.2f}\" (font {font_size}pt)")
            except Exception as e:
                add("WARN", "overflow-measure-failed", name, str(e))

    # --- FIGURE placement (SEC{n}_FIG) ---
    def _center_in(pic, rect):
        cx = (pic.left or 0) + (pic.width or 0) / 2
        cy = (pic.top or 0) + (pic.height or 0) / 2
        l, t, w, h = rect
        return l <= cx <= l + w and t <= cy <= t + h

    pics = [sh for sh in fil.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]
    slot_rects = []
    for n, sec in enumerate(sections, start=1):
        fig_name = f"SEC{n}_FIG"
        if fig_name not in tmap:
            continue
        _, tfig = tmap[fig_name][0]
        trect = _geom(tfig)
        slot_rects.append(trect)
        has_fig = bool(sec.get("visual_assets"))

        if not has_fig:
            if fig_name in fmap:
                add("INFO", "figure-empty-slot", fig_name, "section has no figure; marker retained (ok)")
            continue

        # section is supposed to have a figure here
        if fig_name in fmap:
            add("BUG", "figure-marker-remains", fig_name, "marker rectangle not removed (figure not placed)")
        matched = [p for p in pics if _center_in(p, trect)]
        if not matched:
            add("BUG", "figure-missing", fig_name, "no picture found within slot bounds")
        else:
            p = matched[0]
            pl, pt, pw, ph = _geom(p)
            l, t, w, h = trect
            if pl < l - GEOM_TOL or pt < t - GEOM_TOL or pl + pw > l + w + GEOM_TOL or pt + ph > t + h + GEOM_TOL:
                add("WARN", "figure-exceeds-bounds", fig_name,
                    f"picture {_geom_in(p)} exceeds slot {_geom_in(tfig)}")
            else:
                add("INFO", "figure-placed", fig_name, f"picture within slot {_geom_in(p)}")

    # stray pictures not landing in any figure slot
    for p in pics:
        if not any(_center_in(p, r) for r in slot_rects):
            add("WARN", "figure-stray", p.name, f"picture not in any figure slot ({_geom_in(p)})")

    return issues, decor_names


def _print_report(issues, decor_names):
    order = {"BUG": 0, "WARN": 1, "INFO": 2}
    issues = sorted(issues, key=lambda x: order.get(x["severity"], 3))
    bugs = [i for i in issues if i["severity"] == "BUG"]
    print("=" * 74)
    print(f"STAGE 1 — objective spec-check   ({len(decor_names)} DECOR shapes checked)")
    print("=" * 74)
    if not issues:
        print("no issues found.")
    for i in issues:
        print(f"  [{i['severity']:<4}] {i['category']:<20} {i['shape']:<14} {i['detail']}")
    print("-" * 74)
    counts = {}
    for i in issues:
        counts[i["severity"]] = counts.get(i["severity"], 0) + 1
    print("summary:", counts or "clean", f"| {len(bugs)} BUG-level")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--stage", type=int, default=1)
    ap.add_argument("--template", required=True)
    ap.add_argument("--filled", required=True)
    ap.add_argument("--output_dir", required=True)
    args = ap.parse_args()
    if args.stage == 1:
        issues, decor = stage1(args.template, args.filled, args.output_dir)
        _print_report(issues, decor)


if __name__ == "__main__":
    main()
