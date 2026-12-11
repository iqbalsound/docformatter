"""Small Markdown/TXT parser: headings, bullets, tables, code, notes."""
import re

def parse(text):
    blocks, lines, i = [], text.replace("\r", "").split("\n"), 0
    while i < len(lines):
        raw = lines[i]; line = raw.strip(); i += 1
        if not line:
            continue
        if line.startswith("```"):
            code = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i]); i += 1
            i += 1
            blocks.append(("code", "\n".join(code)))
        elif m := re.match(r"(#{1,3})\s+(.*)", line):
            blocks.append((f"h{len(m[1])}", m[2]))
        elif line.startswith("|"):
            rows = [line]
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(lines[i].strip()); i += 1
            cells = [[c.strip() for c in r.strip("|").split("|")] for r in rows
                     if not re.fullmatch(r"[|:\- ]+", r)]
            if cells: blocks.append(("table", cells))
        elif m := re.match(r"(?:[-*]|\d+\.)\s+(.*)", line):
            blocks.append(("bullet", m[1]))
        elif line.lower().startswith("note:"):
            blocks.append(("note", line[5:].strip()))
        elif line.startswith("+ "):
            blocks.append(("added", line[2:]))
        else:
            blocks.append(("p", line.replace("**", "")))
    return blocks

SAMPLE = """# Sample Document
This sample shows how your saved format is applied to headings, text, lists, tables and code.
## Key Points
- Content comes from pasted text, TXT or Markdown
- Formatting comes from your template or description
+ Lines starting with + are marked as added context
Note: Lines starting with Note: become speaker notes in slides.
## Comparison
| Format | Output |
|---|---|
| DOCX | Report |
| PPTX | Slides |
### Configuration
```
sudo apt update
sudo apt install libreoffice
```
"""
