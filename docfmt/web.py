"""Bridge used by the browser version (Pyodide)."""
import json
from . import app, areas, fill
from .fill import Doc

def scan(path):
    found, titles = areas.scan(Doc(path))
    data = app.extract(path)
    keys = ("id", "group", "where", "header", "kind", "value")
    return json.dumps({"areas": [{k: a[k] for k in keys} for a in found], "titles": titles,
                       "fields": fill.fields(path)[0], "summary": areas.summary(found, {}),
                       "report": app.report(data), "data": data}, default=str)

def save(template, edits, info, out):
    edits = {int(k): v for k, v in json.loads(edits).items()}
    if edits:
        middle = "/tmp/edited." + template.rsplit(".", 1)[1]
        areas.apply(template, edits, middle)
        template = middle
    return json.dumps(fill.fill(template, info, out))

def generate(text, out, spec, template):
    app.generate(text, out, spec, template or None)
