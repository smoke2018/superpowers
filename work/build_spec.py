"""Analyse OCR geometry + page images -> layout spec JSON (blocks with types, sizes, positions)."""
import csv, json, os, re, sys, statistics
from collections import Counter

import numpy as np
from PIL import Image

TSV = "/workspace/work/tsv"
IMG = "/workspace/work/img"
OUT = "/workspace/work/spec"
os.makedirs(OUT, exist_ok=True)

PAGE_W, PAGE_H = 595.276, 861.957
PX2PT = PAGE_W / 2096.0

from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
pdfmetrics.registerFont(TTFont("LS", "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"))
pdfmetrics.registerFont(TTFont("LSB", "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf"))
BASE = 10.5


def load_lines(pdf_page):
    idx = pdf_page - 1
    rows = list(csv.DictReader(open(f"{TSV}/page-{idx:03d}.tsv"), delimiter='\t', quoting=csv.QUOTE_NONE))
    lines = {}
    for r in rows:
        if r['level'] != '5' or not r['text'].strip():
            continue
        k = (int(r['block_num']), int(r['par_num']), int(r['line_num']))
        lines.setdefault(k, []).append(r)
    out = []
    for k, ws in lines.items():
        ws.sort(key=lambda w: int(w['left']))
        out.append(dict(
            words=[(w['text'], int(w['left']), int(w['top']), int(w['width']), int(w['height'])) for w in ws],
            text=' '.join(w['text'] for w in ws),
            x0=min(int(w['left']) for w in ws), x1=max(int(w['left']) + int(w['width']) for w in ws),
            y0=min(int(w['top']) for w in ws), y1=max(int(w['top']) + int(w['height']) for w in ws),
        ))
    out.sort(key=lambda l: (l['y0'], l['x0']))
    return out


def banner_bands(pdf_page):
    idx = pdf_page - 1
    a = np.asarray(Image.open(f"{IMG}/page-{idx:03d}.jpg").convert("L"))
    dark = a < 128
    rowfrac = dark.mean(axis=1)
    raw, inb = [], False
    for y, fr in enumerate(rowfrac):
        if fr > 0.45 and not inb:
            inb, y0 = True, y
        elif fr <= 0.45 and inb:
            inb = False
            if y - y0 > 8:
                raw.append((y0, y))
    if inb:
        raw.append((y0, a.shape[0]))
    raw = [b for b in raw if b[1] - b[0] < 250]
    merged = []
    for b in raw:
        if merged and b[0] - merged[-1][1] < 45:
            merged[-1] = (merged[-1][0], b[1])
        else:
            merged.append(b)
    # banner bar extent in x (dark pixels within the band)
    out = []
    for y0, y1 in merged:
        strip = dark[y0:y1]
        cols = np.where(strip.mean(axis=0) > 0.5)[0]
        if len(cols) == 0:
            continue
        out.append(dict(y0=y0, y1=y1, x0=int(cols.min()), x1=int(cols.max())))
    return out


def est_size(text, measured_px, bold=False):
    if not text.strip():
        return None
    f = "LSB" if bold else "LS"
    w = pdfmetrics.stringWidth(text, f, BASE)
    if w <= 0:
        return None
    return round(BASE * (measured_px * PX2PT) / w, 2)


HEAD_NUM = re.compile(r'^\s*(\d+(?:\.\d+)*\.?|\d+\))\s+(.+)$')
NUM_ONLY = re.compile(r'^\s*(\d+(?:\.\d+)*\.?|\d+\))\s*$')
EX_NUM = re.compile(r'^\s*\((\d+[-–]\d+)\)\s*(.*)$')
LIST_NUM = re.compile(r'^\s*(\d+\.|[a-z]\))\s+')


def build(pdf_page):
    lines = load_lines(pdf_page)
    bands = banner_bands(pdf_page)
    for l in lines:
        cy = (l['y0'] + l['y1']) / 2
        l['banner'] = any(b['y0'] - 12 <= cy <= b['y1'] + 12 for b in bands)
        l['footer'] = l['y0'] > 2855 and not l['banner']
    body = [l for l in lines if not l['banner'] and not l['footer']]
    if not body:
        return None
    right_margin = max(l['x1'] for l in body)
    lefts = Counter(round(l['x0'] / 15) * 15 for l in body)
    base_left = lefts.most_common(1)[0][0]

    gaps = [body[i + 1]['y0'] - body[i]['y1'] for i in range(len(body) - 1)
            if 0 < body[i + 1]['y0'] - body[i]['y1'] < 120]
    gap_med = statistics.median(gaps) if gaps else 18
    leads = [body[i + 1]['y0'] - body[i]['y0'] for i in range(len(body) - 1)
             if 30 < body[i + 1]['y0'] - body[i]['y0'] < 90]
    leading = statistics.median(leads) if leads else 59

    # body font size: use unstretched (short) lines
    sizes = []
    for l in body:
        if l['x1'] < right_margin - 30 and len(l['text']) > 25:
            s = est_size(l['text'], l['x1'] - l['x0'])
            if s and 8 < s < 20:
                sizes.append(s)
    body_size = statistics.median(sizes) if sizes else 11.0

    # ---------- group lines into blocks
    blocks, cur = [], None

    def close():
        nonlocal cur
        if cur:
            blocks.append(cur)
            cur = None

    for l in body:
        new = cur is None
        if not new:
            prev = cur['lines'][-1]
            gap = l['y0'] - prev['y1']
            short_prev = prev['x1'] < right_margin - 30
            indented = l['x0'] > cur['x0'] + 35 and not short_prev
            marker = bool(EX_NUM.match(l['text'])) or bool(LIST_NUM.match(l['text']))
            if cur['kind'] == 'example' and not marker and l['x0'] >= cur['x0']:
                new = False   # hanging-indent continuation of an example
            elif short_prev or gap > gap_med * 1.5 or indented or marker:
                new = True
        if new:
            close()
            cur = dict(lines=[l], x0=l['x0'], x1=l['x1'], y0=l['y0'], y1=l['y1'], kind='body')
        else:
            cur['lines'].append(l)
            cur['x1'] = max(cur['x1'], l['x1'])
            cur['y1'] = l['y1']
    close()

    # ---------- merge "7.5.1" number block with its title block (same row band)
    merged = []
    i = 0
    while i < len(blocks):
        b = blocks[i]
        nxt = blocks[i + 1] if i + 1 < len(blocks) else None
        if nxt and (nxt['y0'] < b['y1'] + 12 and b['y0'] < nxt['y1'] + 12):
            b_num = NUM_ONLY.match(b['lines'][0]['text'])
            n_num = NUM_ONLY.match(nxt['lines'][0]['text'])
            if b_num and nxt['x0'] > b['x1']:
                num_b, ttl_b = b, nxt
            elif n_num and b['x0'] > nxt['x1']:
                num_b, ttl_b = nxt, b
            else:
                num_b = None
            if num_b is not None:
                new = dict(b)
                new['lines'] = (b['lines'] + nxt['lines']) if num_b is b else (nxt['lines'] + b['lines'])
                new['x0'] = min(b['x0'], nxt['x0'])
                new['x1'] = max(b['x1'], nxt['x1'])
                new['num_x0'] = num_b['x0']
                new['title_x0'] = ttl_b['x0']
                new['merged_num'] = True
                merged.append(new)
                i += 2
                continue
        merged.append(b)
        i += 1
    blocks = merged

    # ---------- classify blocks
    out = []
    for b in blocks:
        txt = ' '.join(l['text'] for l in b['lines'])
        first = b['lines'][0]['text']
        nlines = len(b['lines'])
        cands = [est_size(l['text'], l['x1'] - l['x0']) for l in b['lines']
                 if l['x1'] < right_margin - 30 and len(l['text']) > 12]
        cands = [c for c in cands if c]
        size = statistics.median(cands) if cands else body_size
        kind, num, title = 'body', None, txt
        if b.get('merged_num'):
            kind, num = 'heading', NUM_ONLY.match(b['lines'][0]['text']).group(1)
            title = ' '.join(l['text'] for l in b['lines'][1:])
            size = est_size(title, b['x1'] - b.get('title_x0', b['x0']), bold=True) or size
            b['num_x0'], b['title_x0'] = b.get('num_x0', b['x0']), b.get('title_x0', b['x0'])
        else:
            m = EX_NUM.match(first)
            if m:
                kind, num, title = 'example', m.group(1), m.group(2)
            else:
                m = HEAD_NUM.match(first)
                hsize = est_size(first, b['x1'] - b['x0'], bold=True)
                if m and (size > body_size * 1.08 or (hsize and hsize > body_size * 1.08)):
                    kind, num, title = 'heading', m.group(1), m.group(2)
                    size = hsize or size
        # style hints
        style = 'body'
        if kind == 'body' and nlines == 1 and b['x0'] > base_left + 30 and b['x1'] < right_margin - 60:
            style = 'display'
        if kind == 'body' and b['x0'] > base_left + 30:
            style = 'quote'
        if kind == 'heading':
            style = 'heading'
        if kind == 'example':
            style = 'example'
        # table rows / display lists: a line split by wide gaps into cells
        cells = []
        for l in b['lines']:
            ws = sorted(l['words'], key=lambda w: w[1])
            row = [l['x0']]
            for a, bb in zip(ws, ws[1:]):
                if bb[1] - (a[1] + a[3]) > 80:
                    row.append(bb[1])
            cells.append(row)
        # an example label "(7-7)" occupies its own cell
        m0 = EX_NUM.match(b['lines'][0]['text'])
        if m0:
            ws = sorted(b['lines'][0]['words'], key=lambda w: w[1])
            for w in ws:
                if w[0].startswith('(') and w[0].endswith(')'):
                    cells[0] = [cells[0][0], w[1] + w[3]] + cells[0][1:]
                    break
        b['cells'] = cells
        col2 = None
        for l in b['lines']:
            ws = sorted(l['words'], key=lambda w: w[1])
            gap, boundary = 0, None
            for a, bb in zip(ws, ws[1:]):
                g = bb[1] - (a[1] + a[3])
                if g > gap:
                    gap, boundary = g, bb[1]
            if gap > 80:
                col2 = boundary
                break
        if col2 and kind == 'body':
            style = 'table'
            b['col2_x'] = col2
        b.update(kind=kind, style=style, num=num, title=title, size=round(size, 2),
                 text=txt, nlines=nlines, y0=b['lines'][0]['y0'], y1=max(l['y1'] for l in b['lines']))
        out.append(b)

    banners = []
    for l in lines:
        if not l['banner']:
            continue
        band = next((b for b in bands if b['y0'] - 12 <= (l['y0'] + l['y1']) / 2 <= b['y1'] + 12), None)
        banners.append(dict(text=l['text'], x0=l['x0'], x1=l['x1'], y0=l['y0'], y1=l['y1'],
                            bar=[band['x0'], band['y0'], band['x1'], band['y1']] if band else None))
    footers = [dict(text=l['text'], x0=l['x0'], x1=l['x1'], y0=l['y0'], y1=l['y1'])
               for l in lines if l['footer']]
    return dict(page=pdf_page, page_w=PAGE_W, page_h=PAGE_H, base_left=base_left,
                right_margin=right_margin, body_size=round(body_size, 2), leading=leading,
                gap_med=gap_med, banners=banners, footers=footers, blocks=out)


if __name__ == '__main__':
    a = int(sys.argv[1]); b = int(sys.argv[2]) if len(sys.argv) > 2 else 80
    for p in range(a, b + 1):
        s = build(p)
        if s:
            json.dump(s, open(f"{OUT}/page-{p:03d}.json", "w"), ensure_ascii=False, indent=1)
    print("specs written", a, b)
