"""Extract template attributes (styles, tables, sections, fields) from DOCX/PPTX."""
import json, re
from lxml import etree
from docx.oxml.ns import nsmap

PH = re.compile(r"\{\{\s*[^{}]+?\s*\}\}|«[^»]+»|<<[^<>]+>>|\[\[[^\]]+\]\]")
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

def _xp(el, path):
    # unregistered elements are plain lxml nodes, so the prefixes must be passed in
    return etree._Element.xpath(el, path, namespaces=nsmap)

def _local(el): return el.tag.split("}")[-1]
def _attrs(el): return {k.split("}")[-1]: v for k, v in el.attrib.items()}
def _inch(v): return None if v is None else round(int(v) / 914400, 3)

def _theme(part):
    for rel in part.rels.values():
        if rel.reltype.endswith("/theme"):
            root = etree.fromstring(rel.target_part.blob)
            colors = {_local(c): c[0].get("val") if _local(c[0]) == "srgbClr" else c[0].get("lastClr")
                      for s in root.iter(A + "clrScheme") for c in s if len(c)}
            fonts = {k: f.get("typeface") for k in ("majorFont", "minorFont")
                     for e in root.iter(A + k) for f in e.findall(A + "latin")}
            return {"colors": colors, "fonts": fonts}
    return {}

def _inherit(style, get):
    while style is not None:
        v = get(style)
        if v is not None: return v
        style = style.base_style

def _style(st):
    f = lambda n: _inherit(st, lambda s: getattr(s.font, n))
    p = lambda n: _inherit(st, lambda s: getattr(s.paragraph_format, n))
    color = _inherit(st, lambda s: s.font.color.rgb if s.font.color.type is not None else None)
    d = {"based_on": st.base_style.name if st.base_style is not None else None,
         "font": f("name"), "size_pt": f("size").pt if f("size") else None,
         "bold": f("bold"), "italic": f("italic"), "color": str(color) if color else None}
    if st.type == 1:  # paragraph style
        al = p("alignment")
        d["alignment"] = al.name if al is not None else None
        for n in ("space_before", "space_after", "left_indent", "first_line_indent"):
            d[n + "_pt"] = p(n).pt if p(n) is not None else None
        sp = p("line_spacing")
        d["line_spacing"] = getattr(sp, "pt", sp)
        d["keep_with_next"] = p("keep_with_next")
    return {k: v for k, v in d.items() if v is not None}

def _table_style(st):
    el, out = st.element, {}
    for b in _xp(el, "./w:tblPr/w:tblBorders/*"): out["border_" + _local(b)] = _attrs(b)
    for s in _xp(el, "./w:tcPr/w:shd"): out["shading"] = _attrs(s)
    for c in _xp(el, "./w:tblStylePr"):
        out[_attrs(c)["type"]] = {"fill": next(iter(_xp(c, "./w:tcPr/w:shd/@w:fill")), None),
                                  "text_color": next(iter(_xp(c, "./w:rPr/w:color/@w:val")), None),
                                  "bold": bool(_xp(c, "./w:rPr/w:b"))}
    return out

def _fields(root, where):
    from docx.oxml.ns import qn
    found, stack = [], []
    for el in root.iter():
        if el.tag == qn("w:fldSimple"):
            found.append({"type": "field", "code": el.get(qn("w:instr")).strip(), "where": where})
        elif el.tag == qn("w:fldChar"):
            kind = el.get(qn("w:fldCharType"))
            if kind == "begin": stack.append("")
            elif kind == "end" and stack:
                found.append({"type": "field", "code": stack.pop().strip(), "where": where})
        elif el.tag == qn("w:instrText") and stack:
            stack[-1] += el.text or ""
        elif el.tag == qn("w:sdt"):
            pr = el.find(qn("w:sdtPr"))
            if pr is None: continue
            info = {_local(c): c.get(qn("w:val")) for c in pr}
            kinds = [k for k in info if k in ("text", "date", "dropDownList", "comboBox",
                                             "checkbox", "picture", "docPartObj", "richText")]
            found.append({"type": "content_control", "name": info.get("alias") or info.get("tag"),
                          "control": kinds[0] if kinds else "richText", "where": where})
        elif el.tag == qn("w:p"):
            text = "".join(t.text or "" for t in el.iter(qn("w:t")))
            found += [{"type": "placeholder", "name": m, "where": where} for m in PH.findall(text)]
    return found

def extract_docx(path):
    from docx import Document
    doc = Document(path)
    styles = {"headings": {}, "paragraph": {}, "character": {}, "table": {}}
    used = {p.style.name for p in doc.paragraphs if p.style is not None} | {"Normal"}
    for st in doc.styles:
        if st.type == 1:
            if st.name.startswith("Heading") or st.name == "Title": styles["headings"][st.name] = _style(st)
            elif st.name in used or not st.builtin: styles["paragraph"][st.name] = _style(st)
        elif st.type == 2 and not st.builtin: styles["character"][st.name] = _style(st)
        elif st.type == 3: styles["table"][st.name] = {**_style(st), **_table_style(st)}
    sections, fields = [], _fields(doc.element.body, "body")
    for i, s in enumerate(doc.sections, 1):
        info = {"number": i, "start": s.start_type.name, "orientation": s.orientation.name,
                "page_in": [_inch(s.page_width), _inch(s.page_height)],
                "margins_in": {n: _inch(getattr(s, n + "_margin")) for n in ("top", "bottom", "left", "right")},
                "header_distance_in": _inch(s.header_distance), "footer_distance_in": _inch(s.footer_distance),
                "columns": next(iter(_xp(s._sectPr, "./w:cols/@w:num")), "1"),
                "different_first_page": s.different_first_page_header_footer}
        for n in ("header", "footer", "first_page_header", "first_page_footer", "even_page_header", "even_page_footer"):
            hf = getattr(s, n)
            if not hf.is_linked_to_previous:
                info[n] = " | ".join(p.text for p in hf.paragraphs if p.text)
                fields += _fields(hf._element, f"section {i} {n}")
        sections.append(info)
    tables = [{"style": t.style.name if t.style is not None else None, "rows": len(t.rows),
               "columns": len(t.columns), "alignment": t.alignment.name if t.alignment is not None else None,
               "column_widths_in": [_inch(c.width) for c in t.columns],
               "first_row": [c.text for c in t.rows[0].cells] if len(t.rows) else [],
               "cell_fills": sorted(set(_xp(t._tbl, ".//w:tc/w:tcPr/w:shd/@w:fill")))}
              for t in doc.tables]
    return {"theme": _theme(doc.part), "sections": sections, "styles": styles,
            "tables": tables, "fields": fields}

def _shape(sh):
    d = {"name": sh.name, "box_in": [_inch(v) for v in (sh.left, sh.top, sh.width, sh.height)]}
    if sh.is_placeholder:
        d.update(idx=sh.placeholder_format.idx, type=str(sh.placeholder_format.type))
    sizes = sorted({int(e.get("sz")) / 100 for e in sh._element.iter(A + "defRPr", A + "rPr") if e.get("sz")})
    if sizes: d["font_sizes_pt"] = sizes
    fonts = sorted({e.get("typeface") for e in sh._element.iter(A + "latin")})
    if fonts: d["fonts"] = fonts
    return d

def extract_pptx(path):
    from pptx import Presentation
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    prs = Presentation(path)
    fields, tables = [], []
    for n, sl in enumerate(prs.slides, 1):
        for f in sl._element.iter(A + "fld"):
            fields.append({"type": "field", "code": f.get("type"), "where": f"slide {n}"})
        for p in sl._element.iter(A + "p"):
            text = "".join(t.text or "" for t in p.iter(A + "t"))
            fields += [{"type": "placeholder", "name": m, "where": f"slide {n}"} for m in PH.findall(text)]
        for sh in sl.shapes:
            if sh.has_table:
                t = sh.table
                tables.append({"slide": n, "rows": len(t.rows), "columns": len(t.columns),
                               "style_id": next((e.text for e in sh._element.iter(A + "tableStyleId")), None),
                               "first_row_style": t.first_row, "banded_rows": t.horz_banding})
    sections = [{"name": s.get("name"), "slides": sum(1 for e in s.iter() if _local(e) == "sldId")}
                for s in prs.part._element.iter("{http://schemas.microsoft.com/office/powerpoint/2010/main}section")]
    return {"slide_in": [_inch(prs.slide_width), _inch(prs.slide_height)],
            "theme": _theme(prs.slide_master.part), "sections": sections,
            "layouts": [{"master": i, "name": l.name, "placeholders": [_shape(p) for p in l.placeholders]}
                        for i, m in enumerate(prs.slide_masters, 1) for l in m.slide_layouts],
            "tables": tables, "fields": fields}

def extract(path):
    ext = str(path).lower().rsplit(".", 1)[-1]
    if ext not in ("docx", "pptx"): raise ValueError("Template must be .docx or .pptx")
    return (extract_docx if ext == "docx" else extract_pptx)(path)

def report(data, depth=0):
    pad, lines = "  " * depth, []
    items = data.items() if isinstance(data, dict) else enumerate(data, 1)
    for k, v in items:
        if isinstance(v, (dict, list)) and v and (isinstance(v, dict) or isinstance(v[0], dict)):
            lines += [f"{pad}{k}:", report(v, depth + 1)]
        else:
            lines.append(f"{pad}{k}: {v if v not in ([], {}) else 'none'}")
    return "\n".join(lines)

def save_json(data, path):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, default=str, ensure_ascii=False)
