"""Turn a plain-language format description into settings."""
import re

DEFAULT = dict(
    top=.3, bottom=.3, right=.3, left=.7, hdr=.3, ftr=.3, hdr_size=9, ftr_size=9,
    body="Aptos", body_size=12, head="Aptos", h1=18, h2=16, h3=14, code="Aptos Mono", code_size=12,
    bg="0A0E2A", panel="141A4D", purple="7C3AED", violet="A78BFA", cyan="00F0FF",
    lime="39FF14", magenta="FF2EE6", yellow="F7FF00",
    s_head="Trebuchet MS", s_body="Calibri", s_code="Courier New")

def parse_spec(text):
    s, t = dict(DEFAULT), " ".join(text.split())
    def find(rx):
        return re.search(rx, t, re.I)
    for key, rx in [("top", "top"), ("bottom", "bottom"), ("right", "right"), ("left", "left"),
                    ("hdr", "header space"), ("ftr", "footer space")]:
        m = find(rf"\b{rx}\s+(\d*\.?\d+)")
        if m: s[key] = float(m[1])
    for key, size, rx in [("body", "body_size", r"regular text"), ("code", "code_size", r"codes?(?: and configs)?")]:
        m = find(rf"\b{rx}:? ([A-Za-z][A-Za-z ]*?) (\d+)")
        if m: s[key], s[size] = m[1].strip(), int(m[2])
    m = find(r"headings:? ([A-Za-z][A-Za-z ]*?) (\d+(?:(?:, ?| and )\d+)*)")
    if m:
        sizes = sorted((int(x) for x in re.findall(r"\d+", m[2])), reverse=True)
        s["head"] = m[1].strip()
        s["h1"], s["h2"], s["h3"] = (sizes + [sizes[-1]] * 2)[:3]
    for key, rx in [("hdr_size", "header"), ("ftr_size", "footer")]:
        m = find(rf"{rx} space [\d.]+ font [A-Za-z ]+? (\d+)")
        if m: s[key] = int(m[1])
    for key in ("bg", "panel", "purple", "violet", "cyan", "lime", "magenta", "yellow"):
        name = r"background[^#]{0,20}" if key == "bg" else key + r"s?\s*\(?\s*"
        m = find(name + r"#\s*([0-9A-F]{6})")
        if m: s[key] = m[1].upper()
    for key, rx in [("s_head", "headings in"), ("s_body", "body in"), ("s_code", "code in")]:
        m = find(rf"{rx} ([A-Za-z ]+?)(?: bold|[,.]|$)")
        if m: s[key] = m[1].strip()
    return s
