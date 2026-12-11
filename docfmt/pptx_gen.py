from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn

def _rgb(h): return RGBColor.from_string(h)

def _text(sl, x, y, w, h, text, font, size, color, bold=False, spacing=None):
    tf = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    tf.word_wrap = True
    tf.text = text
    for p in tf.paragraphs:
        p.font.name, p.font.size, p.font.bold = font, Pt(size), bold
        p.font.color.rgb = _rgb(color)
        if spacing:
            for r in p.runs: r.font._rPr.set("spc", str(spacing))

def _shape(sl, kind, x, y, w, h, fill, line=None):
    sh = sl.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = _rgb(fill)
    if line:
        sh.line.color.rgb = _rgb(line); sh.line.width = Pt(2)
    else:
        sh.line.fill.background()
    return sh

def _slide(prs, s, gradient=False):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    fill = sl.background.fill
    if gradient:
        fill.gradient(); fill.gradient_angle = 45
        for stop, c in zip(fill.gradient_stops, (s["bg"], s["panel"])): stop.color.rgb = _rgb(c)
    else:
        fill.solid(); fill.fore_color.rgb = _rgb(s["bg"])
    glow = _shape(sl, MSO_SHAPE.OVAL, 9.3, -2, 6, 5, s["purple"])
    clr = glow._element.spPr.find(qn("a:solidFill"))[0]
    clr.append(clr.makeelement(qn("a:alpha"), {"val": "18000"}))
    return sl

def _title(prs, s, title, tag):
    sl = _slide(prs, s, True)
    _text(sl, 1, 2, 11, .4, tag, s["s_body"], 14, s["cyan"], spacing=600)
    _text(sl, 1, 2.6, 11, 2, title, s["s_head"], 44, "FFFFFF", True)

def _split(blocks):
    """Group blocks into slides: (title, items, notes)."""
    slides, title, items, notes = [], "Overview", [], []
    def flush():
        if items or notes:
            for i in range(0, max(len(items), 1), 5):
                slides.append((title, items[i:i + 5], notes))
    for kind, val in blocks:
        if kind in ("h1", "h2", "h3"):
            flush(); title, items, notes = val, [], []
        elif kind == "note": notes.append(val)
        elif kind == "table": items += [("p", " | ".join(r)) for r in val]
        elif kind == "code":
            lines = val.split("\n")
            items += [("code", "\n".join(lines[i:i + 3])) for i in range(0, len(lines), 3)]
        else: items.append((kind, val))
    flush()
    return slides

def build_pptx(blocks, spec, out, template=None):
    s = spec
    deck = next((v for k, v in blocks if k == "h1"), "Presentation")
    prs = Presentation(template) if template else Presentation()
    if template:
        for sid in list(prs.slides._sldIdLst):
            prs.part.drop_rel(sid.rId); prs.slides._sldIdLst.remove(sid)
        lay = prs.slide_layouts
        first = prs.slides.add_slide(lay[0])
        if first.shapes.title: first.shapes.title.text = deck
        for title, items, notes in _split(blocks):
            sl = prs.slides.add_slide(lay[min(1, len(lay) - 1)])
            if sl.shapes.title: sl.shapes.title.text = title
            body = [p for p in sl.placeholders if p.placeholder_format.idx != 0]
            if body: body[0].text = "\n".join(v for _, v in items)
            sl.notes_slide.notes_text_frame.text = "\n".join(notes) or title
    else:
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        _title(prs, s, deck, "PRESENTATION")
        accents = [s[k] for k in ("cyan", "lime", "magenta", "yellow")]
        for n, (title, items, notes) in enumerate(_split(blocks), 1):
            sl = _slide(prs, s)
            _text(sl, .8, .35, 8, .3, f"SECTION {n:02d}", s["s_body"], 12, s["violet"], spacing=500)
            _text(sl, .8, .65, 11.5, .9, title, s["s_head"], 30, "FFFFFF", True)
            for i, (kind, val) in enumerate(items):
                y, c = 1.75 + i * 1.08, accents[i % 4]
                badge = _shape(sl, MSO_SHAPE.OVAL, .8, y + .2, .55, .55, c).text_frame
                badge.text = str(i + 1)
                badge.paragraphs[0].font.color.rgb = _rgb(s["bg"])
                badge.paragraphs[0].font.size = Pt(12)
                box = _shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 1.6, y, 10.9, .95, s["panel"], c).text_frame
                box.word_wrap, box.vertical_anchor = True, MSO_ANCHOR.MIDDLE
                box.text = val
                for p in box.paragraphs:
                    p.font.name = s["s_code"] if kind == "code" else s["s_body"]
                    p.font.size = Pt(14 if kind == "code" or len(val) > 90 else 18)
                    p.font.color.rgb = _rgb("FFFFFF")
                if kind == "added":
                    tag = _shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 10.9, y - .08, 1.5, .28, s["lime"]).text_frame
                    tag.text = "added context"
                    tag.margin_top = tag.margin_bottom = 0
                    tag.paragraphs[0].font.size = Pt(10)
                    tag.paragraphs[0].font.color.rgb = _rgb(s["bg"])
            sl.notes_slide.notes_text_frame.text = "\n".join(notes) or "Discuss: " + title
        _title(prs, s, "Thank You", "QUESTIONS & DISCUSSION")
    prs.save(out)
