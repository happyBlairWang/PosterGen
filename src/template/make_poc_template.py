"""
Generate a marked PoC template with deliberately rich, obvious decorations.

The template is a single 48x36" slide with:
  - decorations (names prefixed DECOR_) that the filler must leave untouched:
    gradient background, gradient title banner, a gold "logo" oval, per-column
    accent bars, light column cards, and a bottom wave band.
  - named slot shapes the filler will fill:
    TITLE, AUTHORS, SEC{n}_TITLE, SEC{n}_BODY, SEC{n}_FIG.

Run:  python -m src.template.make_poc_template [out_path]
"""

import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

PAGE_W, PAGE_H = 48.0, 36.0

NAVY = RGBColor(0x12, 0x29, 0x4D)
BODY = RGBColor(0x22, 0x30, 0x3F)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def _no_line(shape):
    shape.line.fill.background()


def _solid(shape, rgb):
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb
    _no_line(shape)


def _gradient(shape, c1, c2, angle=90):
    """apply a 2-stop gradient; fall back to a solid c1 if unsupported."""
    try:
        shape.fill.gradient()
        stops = shape.fill.gradient_stops
        stops[0].position = 0.0
        stops[0].color.rgb = c1
        stops[1].position = 1.0
        stops[1].color.rgb = c2
        try:
            shape.fill.gradient_angle = angle
        except Exception:
            pass
    except Exception:
        shape.fill.solid()
        shape.fill.fore_color.rgb = c1
    _no_line(shape)


def _rect(slide, name, x, y, w, h, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.name = name
    return s


def _textbox(slide, name, x, y, w, h, text, size, color, bold=False, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    r = p.runs[0]
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    r.font.name = "Arial"
    return tb


def _fig_slot(slide, name, x, y, w, h):
    """a visible placeholder rectangle whose bounds define a figure slot."""
    s = _rect(slide, name, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = RGBColor(0xE9, 0xED, 0xF2)
    s.line.color.rgb = RGBColor(0x9A, 0xA6, 0xB2)
    s.line.width = Pt(2)
    # dashed border so it reads as an empty slot
    ln = s.line._get_or_add_ln()
    d = ln.makeelement(qn("a:prstDash"), {"val": "dash"})
    ln.append(d)
    tf = s.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = name
    p.alignment = PP_ALIGN.CENTER
    p.runs[0].font.size = Pt(20)
    p.runs[0].font.color.rgb = RGBColor(0x6A, 0x76, 0x82)
    return s


def build(out_path: str):
    prs = Presentation()
    prs.slide_width = Inches(PAGE_W)
    prs.slide_height = Inches(PAGE_H)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # ---- DECORATIONS (must survive untouched) ----
    bg = _rect(slide, "DECOR_BG", 0, 0, PAGE_W, PAGE_H)
    _gradient(bg, RGBColor(0x0B, 0x1E, 0x3A), RGBColor(0x14, 0x5A, 0x6E), angle=90)

    # bottom wave band
    wave = _rect(slide, "DECOR_WAVE", -1, 33.0, PAGE_W + 2, 4.0, MSO_SHAPE.WAVE)
    _solid(wave, RGBColor(0x0E, 0x3C, 0x4C))

    # gold logo oval, top-left
    logo = _rect(slide, "DECOR_LOGO", 1.0, 0.8, 4.0, 4.0, MSO_SHAPE.OVAL)
    _solid(logo, RGBColor(0xF2, 0xB1, 0x1B))
    lp = logo.text_frame.paragraphs[0]
    lp.text = "LOGO ★"
    lp.alignment = PP_ALIGN.CENTER
    lp.runs[0].font.bold = True
    lp.runs[0].font.size = Pt(20)
    lp.runs[0].font.color.rgb = NAVY

    # title banner (gradient orange->red)
    banner = _rect(slide, "DECOR_BANNER", 5.5, 0.9, 41.5, 4.2, MSO_SHAPE.ROUNDED_RECTANGLE)
    _gradient(banner, RGBColor(0xF3, 0x6B, 0x1C), RGBColor(0xD1, 0x2E, 0x2E), angle=0)

    # three column cards + vivid accent bars
    cards = [(1.0, RGBColor(0xE6, 0x3A, 0x3A)),
             (16.75, RGBColor(0x2E, 0xA0, 0x4E)),
             (32.5, RGBColor(0x7A, 0x4B, 0xC4))]
    card_w, card_top, card_h = 14.5, 6.0, 29.0
    for i, (cx, accent) in enumerate(cards, start=1):
        card = _rect(slide, f"DECOR_CARD{i}", cx, card_top, card_w, card_h, MSO_SHAPE.ROUNDED_RECTANGLE)
        _solid(card, RGBColor(0xF5, 0xF7, 0xFA))
        bar = _rect(slide, f"DECOR_ACCENT{i}", cx, card_top, card_w, 0.45)
        _solid(bar, accent)

    # ---- NAMED SLOTS (filler targets) ----
    _textbox(slide, "TITLE", 6.2, 1.2, 40.0, 2.2, "{{ POSTER TITLE }}", 44, WHITE, bold=True, align=PP_ALIGN.CENTER)
    _textbox(slide, "AUTHORS", 6.2, 3.4, 40.0, 1.3, "{{ authors }}", 22, WHITE, align=PP_ALIGN.CENTER)

    # per-column slot geometry: (section_number, has_fig)
    columns = {
        1.0:   [(1, True), (2, False)],
        16.75: [(3, True), (4, False)],
        32.5:  [(5, True), (6, True)],
    }
    for cx, secs in columns.items():
        tx, tw = cx + 0.5, card_w - 1.0
        y = card_top + 0.7
        # right column packs two figure sections, so use tighter boxes there
        for (n, has_fig) in secs:
            _textbox(slide, f"SEC{n}_TITLE", tx, y, tw, 1.0, f"SEC{n}_TITLE", 28, NAVY, bold=True)
            y += 1.2
            if has_fig:
                fh = 6.0
                _fig_slot(slide, f"SEC{n}_FIG", tx, y, tw, fh)
                y += fh + 0.3
                body_h = 5.0 if len(secs) == 2 and secs[-1][1] else 6.0
            else:
                body_h = 11.0
            _textbox(slide, f"SEC{n}_BODY", tx, y, tw, body_h, f"SEC{n}_BODY placeholder text", 18, BODY)
            y += body_h + 0.5

    prs.save(out_path)
    return out_path


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else "./data/poc_template.pptx"
    path = build(out)
    print(f"wrote template: {path}")


if __name__ == "__main__":
    main()
