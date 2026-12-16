import csv, json, os, re, sys
import numpy as np

TSV = "/workspace/work/tsv"
PX2PT = 595.276 / 2096.0


def load(page):
    f = f"{TSV}/page-{page:03d}.tsv"
    rows = list(csv.DictReader(open(f), delimiter='\t', quoting=csv.QUOTE_NONE))
    words = []
    for r in rows:
        if r['level'] != '5' or not r['text'].strip():
            continue
        words.append(dict(text=r['text'], left=int(r['left']), top=int(r['top']),
                          width=int(r['width']), height=int(r['height']),
                          conf=float(r['conf']), block=int(r['block_num']),
                          par=int(r['par_num']), line=int(r['line_num'])))
    lines = {}
    for w in words:
        k = (w['block'], w['par'], w['line'])
        lines.setdefault(k, []).append(w)
    out = []
    for k, ws in lines.items():
        ws.sort(key=lambda w: w['left'])
        out.append(dict(
            key=list(k),
            text=' '.join(w['text'] for w in ws),
            x0=min(w['left'] for w in ws), x1=max(w['left'] + w['width'] for w in ws),
            y0=min(w['top'] for w in ws), y1=max(w['top'] + w['height'] for w in ws),
            h=max(w['height'] for w in ws),
            block=k[0], par=k[1], line=k[2],
            conf=min(w['conf'] for w in ws),
        ))
    out.sort(key=lambda l: (l['y0'], l['x0']))
    return out, rows[0]


def paras(lines):
    """group lines into paragraph blocks: same (block,par) merged; then split by indent/short-line rules"""
    groups = {}
    for l in lines:
        groups.setdefault((l['block'], l['par']), []).append(l)
    return groups


if __name__ == '__main__':
    pg = int(sys.argv[1]) if len(sys.argv) > 1 else 1
    lines, hdr = load(pg)
    print("page", pg, "size", hdr['width'], hdr['height'], "lines", len(lines))
    for (b, p), ls in sorted(paras(lines).items()):
        x0 = min(l['x0'] for l in ls); x1 = max(l['x1'] for l in ls)
        y0 = min(l['y0'] for l in ls); y1 = max(l['y1'] for l in ls)
        print(f"-- blk{b} par{p} x[{x0},{x1}] y[{y0},{y1}] lines={len(ls)} h={max(l['h'] for l in ls)}")
        for l in ls:
            print(f"    y{l['y0']:5d} x[{l['x0']:5d},{l['x1']:5d}] h{l['h']:3d} | {l['text']}")
