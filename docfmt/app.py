import argparse, os, shutil, subprocess, sys
from pathlib import Path
from . import library
from .spec import parse_spec
from .content import parse, SAMPLE
from .docx_gen import build_docx
from .pptx_gen import build_pptx
from .extract import extract, report, save_json


def to_pdf(path):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    win = Path(os.environ.get("PROGRAMFILES", "C:/Program Files")) / "LibreOffice/program/soffice.exe"
    exe = exe or (str(win) if win.exists() else None)
    if not exe: raise RuntimeError("PDF export needs LibreOffice")
    env = {k: v for k, v in os.environ.items() if k != "LD_LIBRARY_PATH"}
    out = Path(path).resolve()
    subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", str(out.parent), str(out)],
                   check=True, env=env, timeout=180)
    return out.with_suffix(".pdf")

def generate(text, out, spec_text="", template=None, pdf=False):
    out = Path(out)
    kind = out.suffix.lower()
    if kind not in (".docx", ".pptx"): raise ValueError("Output must end in .docx or .pptx")
    if template and Path(template).suffix.lower() != kind:
        raise ValueError(f"Template must be a {kind} file")
    build = build_docx if kind == ".docx" else build_pptx
    build(parse(text.strip() or SAMPLE), parse_spec(spec_text), str(out), template)
    if pdf: to_pdf(out)
    return out

def save_profile(name, spec_text, template=None):
    library.save(name, spec_text, template)

def load_profile(name, kind):
    spec, tpl = library.load(name)
    return spec, tpl if tpl and tpl.endswith(kind) else None

def analyze(path):
    return report(extract(path))

def main():
    if len(sys.argv) == 1:
        from .gui import run
        return run()
    a = argparse.ArgumentParser(prog="docfmt")
    a.add_argument("content", help="TXT or MD file")
    a.add_argument("-o", "--out")
    a.add_argument("--analyze", action="store_true", help="report template attributes; -o saves JSON")
    a.add_argument("--spec", help="format description file")
    a.add_argument("--template")
    a.add_argument("--profile")
    a.add_argument("--save-profile")
    a.add_argument("--fill", action="store_true", help="replace only the info given in CONTENT inside --template")
    a.add_argument("--pdf", action="store_true")
    x = a.parse_args()
    if x.analyze:
        data = extract(x.content)
        if x.out: save_json(data, x.out)
        return print(report(data))
    if not x.out: a.error("-o/--out is required")
    if x.fill:
        from .fill import fill
        if not x.template: a.error("--fill needs --template")
        done, missing = fill(x.template, Path(x.content).read_text(encoding="utf-8-sig"), x.out)
        if x.pdf: to_pdf(x.out)
        return print("Replaced:", done, "\nNot found:", missing)
    spec = Path(x.spec).read_text(encoding="utf-8") if x.spec else ""
    tpl = x.template
    if x.profile:
        pspec, ptpl = load_profile(x.profile, Path(x.out).suffix.lower())
        spec, tpl = spec or pspec, tpl or ptpl
    if x.save_profile: save_profile(x.save_profile, spec, tpl)
    print(generate(Path(x.content).read_text(encoding="utf-8-sig"), x.out, spec, tpl, x.pdf))
