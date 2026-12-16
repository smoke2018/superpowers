"""Build the translated PDF from specs + translation JSON files."""
import json, os, sys
from reportlab.pdfgen import canvas

sys.path.insert(0, "/workspace/work")
from render import render_page, PAGE_W, PAGE_H

SPEC = "/workspace/work/spec"
TR = "/workspace/work/tr"
OUT = "/workspace/work/out"


def build(pages, out_path):
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    alltr = json.load(open(f"{TR}/pages.json")) if os.path.exists(f"{TR}/pages.json") else {}
    c = canvas.Canvas(out_path, pagesize=(PAGE_W, PAGE_H))
    c.setTitle("新编简明英语语言学教程（英译中）")
    for p in pages:
        sp = f"{SPEC}/page-{p:03d}.json"
        if not os.path.exists(sp):
            continue
        spec = json.load(open(sp))
        tp = f"{TR}/page-{p:03d}.json"
        trans = json.load(open(tp)) if os.path.exists(tp) else alltr.get(str(p), {})
        render_page(c, spec, trans)
    c.save()
    print("wrote", out_path, os.path.getsize(out_path) // 1024, "KB")


if __name__ == "__main__":
    a = int(sys.argv[1]); b = int(sys.argv[2]) if len(sys.argv) > 2 else a
    out = sys.argv[3] if len(sys.argv) > 3 else f"{OUT}/sample.pdf"
    build(range(a, b + 1), out)
