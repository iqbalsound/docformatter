"""List every editable area of a template and change only the ones edited."""
import re
from pathlib import Path
from .fill import Doc

MARK = re.compile(r"(?i)(?:total|max(?:imum|\.)?|obtained)?\s*\bmarks?\s*[:=\-]?\s*(\d+(?:\.\d+)?)"
                  r"|(\d+(?:\.\d+)?)\s*marks?\b|[\[(]\s*(\d+(?:\.\d+)?)\s*[\])]\s*$")
NUMBER = re.compile(r"\d+(?:\.\d+)?")

def scan(d):
    """Return (areas, table titles). Order is stable, so an area's id survives a rescan."""
    areas, titles, seen = [], {}, set()
    ns = "a" if d.pptx else "w"
    tbl, tr, tc = (d.qn(f"{ns}:{n}") for n in ("tbl", "tr", "tc"))

    def add(p, group, where, header="", column=False, total_row=False, counted=False):
        if any(a.tag.endswith("}Fallback") for a in p.iterancestors()):
            return
        seen.add(p)
        text = d.text(p)
        kind = "marks" if column and NUMBER.search(text) else "table" if group.startswith("Table") else "text"
        areas.append(dict(id=len(areas), p=p, span=None, group=group, where=where, header=header,
                          kind=kind, value=text, total=total_row, column=column))
        for m in MARK.finditer(text):
            if column: break
            n = next(i for i in (1, 2, 3) if m[i])
            areas.append(dict(id=len(areas), p=p, span=m.span(n), group="Marks in text",
                              where=f"{where}: {text[:45]}", header=header, kind="marks", value=m[n],
                              total=bool(re.search(r"(?i)total|max", m[0])), column=False, counted=counted))

    for r, root in enumerate(d.roots):
        place = f"Slide {r + 1}" if d.pptx else "Body" if r == 0 else "Header/footer"
        for table in root.iter(tbl):
            n = len(titles) + 1
            group = f"Table {n}"
            rows = table.findall(tr)
            top = []
            for i, row in enumerate(rows):
                col, first = 0, d.text(row).lower()
                for cell in row.findall(tc):
                    text = " ".join(d.text(p) for p in cell.findall(f".//{d.P}")).strip()
                    if i == 0:
                        top.append((col, text))
                    header = next((h for c, h in reversed(top) if c <= col), "")
                    merged = cell.get("hMerge") or cell.get("vMerge")
                    v = cell.find(f"{d.qn('w:tcPr')}/{d.qn('w:vMerge')}") if not d.pptx else None
                    if v is not None and v.get(d.qn("w:val")) != "restart": merged = True
                    if not merged:
                        for k, p in enumerate(cell.findall(d.P)):
                            add(p, group, f"Row {i + 1}, Col {col + 1}" + (f" ({k + 1})" if k else ""), header,
                                i > 0 and "mark" in header.lower(), "total" in first,
                                i > 0 and any("mark" in h.lower() for _, h in top))
                    span = None if d.pptx else cell.find(f"{d.qn('w:tcPr')}/{d.qn('w:gridSpan')}")
                    col += int(span.get(d.qn("w:val"))) if span is not None else 1
            titles[group] = " | ".join(h for _, h in top)
        for p in root.iter(d.P):
            if p not in seen and d.text(p).strip():
                add(p, place, "Text")
    return areas, titles

def summary(areas, edits):
    parts, totals = [], []
    for a in areas:
        if a["kind"] != "marks" or a.get("counted"): continue  # counted in the marks column
        m = NUMBER.search(edits.get(a["id"], a["value"]))
        if m: (totals if a["total"] else parts).append(float(m[0]))
    return (f"Question marks found: {sum(parts):g} ({len(parts)} entries). "
            f"Total stated: {', '.join(f'{t:g}' for t in totals) or 'none found'}")

def _change(d, p, new):
    old = d.text(p)
    if not d.texts(p):
        return d.set_all(p, new)
    a = 0
    while a < min(len(old), len(new)) and old[a] == new[a]: a += 1
    b = 0
    while b < min(len(old), len(new)) - a and old[-1 - b] == new[-1 - b]: b += 1
    d.splice(p, a, len(old) - b, new[a:len(new) - b])  # only the changed characters

def apply(template, edits, out):
    if Path(template).suffix.lower() != Path(out).suffix.lower():
        raise ValueError("Output type must match the template")
    d = Doc(template)
    areas, _ = scan(d)
    chosen = [a for a in areas if a["id"] in edits]
    whole = {a["p"] for a in chosen if a["span"] is None}
    for a in sorted(chosen, key=lambda a: a["span"] or (0, 0), reverse=True):
        if a["span"] is None: _change(d, a["p"], edits[a["id"]])
        elif a["p"] not in whole: d.splice(a["p"], *a["span"], edits[a["id"]])
    d.file.save(out)
