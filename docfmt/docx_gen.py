from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT as VA
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt, Inches, Mm, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def _style(doc, name):
    try: return doc.styles[name]
    except KeyError:
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = doc.styles["Normal"]
        return st

def _font(st, name, size, align):
    st.font.name, st.font.size = name, Pt(size)
    rf = st.element.rPr.rFonts
    for a in list(rf.attrib):
        if "Theme" in a: del rf.attrib[a]
    for a in ("w:eastAsia", "w:cs"): rf.set(qn(a), name)
    st.paragraph_format.alignment = align

def _field(par, code):
    f = OxmlElement("w:fldSimple"); f.set(qn("w:instr"), code); par._p.append(f)

def _setup(doc, s):
    for sec in doc.sections:
        sec.page_width, sec.page_height = Mm(210), Mm(297)
        for side in ("top", "bottom", "left", "right"):
            setattr(sec, side + "_margin", Inches(s[side]))
        sec.header_distance, sec.footer_distance = Inches(s["hdr"]), Inches(s["ftr"])
    _font(doc.styles["Normal"], s["body"], s["body_size"], AL.JUSTIFY)
    for n in (1, 2, 3):
        st = _style(doc, f"Heading {n}")
        _font(st, s["head"], s[f"h{n}"], AL.JUSTIFY)
        st.font.color.rgb = RGBColor(0, 0, 0)
    _font(_style(doc, "CodeBlock"), s["code"], s["code_size"], AL.LEFT)
    for kind, name in (("hdr", "Header"), ("ftr", "Footer")):
        _font(_style(doc, name), s["body"], s[kind + "_size"], AL.RIGHT)

def build_docx(blocks, spec, out, template=None):
    doc = Document(template) if template else Document()
    first = doc.tables[0].style if template and doc.tables else None
    tstyle = first.name if first is not None else "Table Grid"
    if template:  # keep the template's styles, header and footer; replace only the body
        for el in list(doc.element.body):
            if el.tag != qn("w:sectPr"): doc.element.body.remove(el)
        _style(doc, "CodeBlock").font.name = spec["code"]
    else:
        _setup(doc, spec)
        sec = doc.sections[0]
        sec.header.paragraphs[0].text = next((v for k, v in blocks if k == "h1"), "Document")
        p = sec.footer.paragraphs[0]
        p.add_run("Page "); _field(p, "PAGE"); p.add_run(" of "); _field(p, "NUMPAGES")
    names = {st.name for st in doc.styles}
    for kind, val in blocks:
        if kind in ("h1", "h2", "h3"):
            doc.add_paragraph(val, style=_style(doc, f"Heading {kind[1]}"))
        elif kind == "bullet" and "List Bullet" in names:
            doc.add_paragraph(val, style="List Bullet")
        elif kind == "code":
            doc.add_paragraph(val, style="CodeBlock")
        elif kind == "table":
            t = doc.add_table(rows=len(val), cols=max(map(len, val)))
            if tstyle in names: t.style = tstyle
            pr = t._tbl.tblPr
            for old in pr.findall(qn("w:tblW")): pr.remove(old)
            w = OxmlElement("w:tblW"); w.set(qn("w:type"), "pct"); w.set(qn("w:w"), "5000")
            pr.find(qn("w:tblStyle")).addnext(w) if pr.find(qn("w:tblStyle")) is not None else pr.insert(0, w)
            for r, row in enumerate(val):
                for c, text in enumerate(row):
                    cell = t.cell(r, c); cell.text = text; cell.vertical_alignment = VA.CENTER
                    p = cell.paragraphs[0]
                    p.alignment = AL.CENTER if r == 0 else AL.LEFT
                    p.runs[0].bold = r == 0
        else:
            doc.add_paragraph(("• " if kind == "bullet" else "") + val)
    doc.save(out)
