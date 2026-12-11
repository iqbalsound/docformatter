"""Fill a template in place: only the information provided is replaced."""
import copy, re
from pathlib import Path
from .extract import PH

LABEL = re.compile(r"^\s*([A-Za-z][^:\t_]{0,40}?)\s*:\s*")

def norm(s):
    return " ".join(s.split()).strip(" :{}«»<>[]").lower()

def parse_info(text):
    """'Key: value' lines first, then optional '# Heading' blocks with new body text."""
    values, sections, head = {}, {}, None
    for line in text.splitlines():
        s = line.strip()
        if s.startswith("#"):
            head = norm(s.lstrip("#")); sections[head] = []
        elif head is not None:
            if s: sections[head].append(s)
        elif m := re.match(r"([^:=]+)[:=](.*)", s):
            if m[2].strip(): values[norm(m[1])] = m[2].strip()
    return values, {k: v for k, v in sections.items() if v}

class Doc:
    def __init__(self, path):
        self.pptx = str(path).lower().endswith(".pptx")
        if self.pptx:
            from pptx import Presentation
            from pptx.oxml.ns import qn
            self.file = Presentation(path)
            self.roots = [s._element for s in self.file.slides]
        else:
            from docx import Document
            from docx.oxml.ns import qn
            self.file = Document(path)
            self.roots = [self.file.element.body]
            for sec in self.file.sections:
                for n in ("header", "footer", "first_page_header", "first_page_footer",
                          "even_page_header", "even_page_footer"):
                    hf = getattr(sec, n)
                    if not hf.is_linked_to_previous: self.roots.append(hf._element)
        self.qn, self.P = qn, qn("a:p" if self.pptx else "w:p")
        self.T = qn("a:t" if self.pptx else "w:t")

    def texts(self, el):
        def owner(t):
            while t.tag != self.P: t = t.getparent()
            return t
        return [t for t in el.iter(self.T) if el.tag != self.P or owner(t) is el]

    def text(self, el):
        return "".join(t.text or "" for t in self.texts(el))

    def splice(self, el, start, end, value):
        """Replace characters start:end, keeping each run's own formatting."""
        pos, done = 0, False
        for t in self.texts(el):
            s = t.text or ""; a, b = pos, pos + len(s); pos = b
            if not done and a <= start <= b and (start < b or start == end):
                t.text = s[:start - a] + value + s[max(end - a, 0):]; done = True
            elif done and a < end:
                t.text = s[max(end - a, 0):]
            else:
                continue
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve") if not self.pptx else None
        return done

    def set_all(self, el, value):
        ts = self.texts(el)
        if ts:
            self.splice(el, 0, len(self.text(el)), value)
        else:  # empty cell: add a run to its first paragraph
            p = next(el.iter(self.P))
            r = p.makeelement(self.qn("a:r" if self.pptx else "w:r"), {})
            t = r.makeelement(self.T, {}); t.text = value; r.append(t)
            end = p.find(self.qn("a:endParaRPr")) if self.pptx else None
            end.addprevious(r) if end is not None else p.append(r)

    def controls(self):
        if self.pptx: return
        q = self.qn
        for root in self.roots:
            for sdt in root.iter(q("w:sdt")):
                pr, body = sdt.find(q("w:sdtPr")), sdt.find(q("w:sdtContent"))
                if pr is None or body is None: continue
                name = pr.find(q("w:alias"))
                name = pr.find(q("w:tag")) if name is None else name
                if name is not None: yield name.get(q("w:val")), pr, body

    def label_cells(self):
        tr, tc = (self.qn(f"{'a' if self.pptx else 'w'}:{n}") for n in ("tr", "tc"))
        for root in self.roots:
            for row in root.iter(tr):
                cells = row.findall(tc)
                for a, b in zip(cells, cells[1:]):
                    label = self.text(a).strip()
                    if label and (label.endswith(":") or len(cells) == 2 or not self.text(b).strip(" _")):
                        yield norm(label), a, b

    def paragraphs(self):
        for root in self.roots:
            yield from root.iter(self.P)

    def level(self, p):
        st = p.find(f"{self.qn('w:pPr')}/{self.qn('w:pStyle')}")
        m = re.match(r"(?:Heading(\d)|Title)", st.get(self.qn("w:val")) if st is not None else "")
        return int(m[1] or 0) if m else None

def fields(path):
    d, names, heads = Doc(path), {}, []
    add = lambda n: names.setdefault(norm(n), n.strip(" :{}«»<>[]"))
    for name, _, _ in d.controls() or []: add(name)
    for key, _, _ in d.label_cells(): add(key.title())
    for p in d.paragraphs():
        text = d.text(p)
        for m in PH.findall(text): add(m)
        if (m := LABEL.match(text)) and (len(text) < 80): add(m[1])
        if not d.pptx and d.level(p) is not None and text.strip(): heads.append(text.strip())
    if d.pptx:
        heads = [s.shapes.title.text for s in d.file.slides if s.shapes.title and s.shapes.title.text]
    return list(names.values()), heads

def _body_docx(d, heading, lines):
    q = d.qn
    for p in d.roots[0].iter(d.P):
        lvl = d.level(p)
        if lvl is None or norm(d.text(p)) != heading: continue
        old, el = [], p.getnext()
        while el is not None and el.tag != q("w:sectPr"):
            if el.tag == d.P:
                next_level = d.level(el)
                if next_level is not None and next_level <= lvl: break
                if next_level is not None: break  # keep sub-headings and their text
                keep = any(next(el.iter(q(n)), None) is not None
                           for n in ("w:sectPr", "w:drawing", "w:fldChar", "w:fldSimple"))
                if not keep and d.text(el).strip(): old.append(el)
            el = el.getnext()
        model, last = (old[0] if old else None), (old[-1] if old else p)
        for line in lines:
            new = copy.deepcopy(model) if model is not None else p.makeelement(d.P, {})
            if model is not None:
                run = next(r for r in new.iter(q("w:r")) if r.find(d.T) is not None)
                rpr = run.find(q("w:rPr"))
                for child in list(new):
                    if child.tag != q("w:pPr"): new.remove(child)
                run = new.makeelement(q("w:r"), {})
                if rpr is not None: run.append(rpr)
                new.append(run)
                t = run.makeelement(d.T, {}); run.append(t); t.text = line
            else:
                d.set_all(new, line)
            last.addnext(new); last = new
        for el in old: el.getparent().remove(el)
        return True
    return False

def _body_pptx(d, heading, lines):
    for slide in d.file.slides:
        title = slide.shapes.title
        if title is None or norm(title.text) != heading: continue
        for sh in slide.placeholders:
            if sh.placeholder_format.idx != 0 and sh.has_text_frame:
                ps = sh.text_frame._txBody.findall(d.P)
                model = copy.deepcopy(ps[0])
                for p in ps: p.getparent().remove(p)
                for line in lines:
                    new = copy.deepcopy(model)
                    d.set_all(new, line)
                    sh.text_frame._txBody.append(new)
                return True
    return False

def fill(template, info, out):
    if Path(template).suffix.lower() != Path(out).suffix.lower():
        raise ValueError("Output type must match the template")
    d = Doc(template)
    values, sections = parse_info(info)
    done = set()
    for heading, lines in sections.items():  # before values, so headings still match
        if (_body_pptx if d.pptx else _body_docx)(d, heading, lines): done.add("# " + heading)
    for name, pr, body in d.controls() or []:
        key = norm(name)
        if key in values and d.texts(body):
            d.set_all(body, values[key]); done.add(key)
            flag = pr.find(d.qn("w:showingPlcHdr"))
            if flag is not None: pr.remove(flag)
    labels = set()  # label cells whose neighbour was filled must stay unchanged
    for key, label, cell in d.label_cells():
        if key in values:
            d.set_all(cell, values[key]); done.add(key); labels.update(label.iter(d.P))
    for p in d.paragraphs():
        for m in reversed(list(PH.finditer(d.text(p)))):
            key = norm(m[0])
            if key in values and d.splice(p, m.start(), m.end(), values[key]): done.add(key)
        text = d.text(p)
        if p not in labels and (m := LABEL.match(text)) and (key := norm(m[1])) in values and values[key] != text[m.end():]:
            gap = re.compile(r"_{2,}").search(text, m.end())
            start, end = (gap.start(), gap.end()) if gap else (m.end(), len(text))
            lead = "" if text[:start].endswith((" ", "\t")) else " "
            if d.splice(p, start, end, lead + values[key]): done.add(key)
    d.file.save(out)
    wanted = set(values) | {"# " + h for h in sections}
    return sorted(done), sorted(wanted - done)
