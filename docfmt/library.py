"""Library of saved templates and format profiles, plus app settings."""
import json, shutil
from pathlib import Path

STORE = Path.home() / ".docfmt"

def _dir(name):
    name = Path(name.strip()).name
    if name in ("", ".", ".."): raise ValueError("Invalid name")
    return STORE / name

def entries():
    out = []
    for d in sorted(STORE.glob("*")):
        if d.is_dir():
            tpl = next(d.glob("template.*"), None)
            out.append((d.name, f"{tpl.suffix[1:].upper()} template" if tpl else "Format profile"))
    return out

def exists(name): return _dir(name).exists()

def save(name, spec="", template=None, attributes=None):
    d = _dir(name)
    data = Path(template).read_bytes() if template else None  # read before clearing the entry
    suffix = Path(template).suffix.lower() if template else ""
    d.mkdir(parents=True, exist_ok=True)
    for old in [*d.glob("template.*"), d / "attributes.json"]: old.unlink(missing_ok=True)
    (d / "spec.txt").write_text(spec, encoding="utf-8")
    if data: (d / f"template{suffix}").write_bytes(data)
    if attributes: (d / "attributes.json").write_text(json.dumps(attributes, indent=2, default=str), encoding="utf-8")

def auto_save(path, data):
    """Keep a loaded template in the library without overwriting a different one."""
    path = Path(path)
    name, n = path.stem, 1
    while exists(name):
        old = load(name)[1]
        if old and Path(old).suffix == path.suffix.lower() and Path(old).read_bytes() == path.read_bytes():
            return name
        n += 1
        name = f"{path.stem} ({n})"
    save(name, spec_from(data), str(path), data)
    return name

def load(name):
    d = _dir(name)
    spec, tpl = d / "spec.txt", next(d.glob("template.*"), None)
    return (spec.read_text(encoding="utf-8") if spec.exists() else ""), (str(tpl) if tpl else None)

def delete(name): shutil.rmtree(_dir(name))

def spec_from(data):
    """Describe extracted attributes in the wording parse_spec understands."""
    fonts = data.get("theme", {}).get("fonts", {})
    if "slide_in" in data:
        return f"Headings in {fonts.get('majorFont') or 'Calibri'}, body in {fonts.get('minorFont') or 'Calibri'}."
    sec = data["sections"][-1]
    lines = ["Margins " + " ".join(f"{k.title()} {v}" for k, v in sec["margins_in"].items() if v is not None)]
    body = data["styles"]["paragraph"].get("Normal", {})
    lines.append(f"Regular Text {body.get('font') or fonts.get('minorFont') or 'Calibri'} {round(body.get('size_pt') or 11)}")
    heads = [data["styles"]["headings"].get(f"Heading {n}", {}) for n in (1, 2, 3)]
    sizes = [str(round(h["size_pt"])) for h in heads if h.get("size_pt")]
    if sizes:
        lines.append(f"Headings {heads[0].get('font') or fonts.get('majorFont') or 'Calibri'} {', '.join(sizes)}")
    for label, key in (("Header", "header_distance_in"), ("Footer", "footer_distance_in")):
        if sec.get(key) is not None: lines.append(f"{label} space {sec[key]}")
    return "\n".join(lines)
