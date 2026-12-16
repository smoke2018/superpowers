"""Render translated pages into a PDF that mirrors the original book's layout."""
import io, json, os, re, sys

from PIL import Image
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

WORK = "/workspace/work"
IMG = f"{WORK}/img"
FONT_DIR = f"{WORK}/fonts"
PAGE_W, PAGE_H = 595.276, 861.957
PX2PT = PAGE_W / 2096.0

# ---------------------------------------------------------------- fonts
_F = {}


def fonts():
    if _F:
        return _F
    pdfmetrics.registerFont(TTFont("LS", "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"))
    pdfmetrics.registerFont(TTFont("LSB", "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf"))
    pdfmetrics.registerFont(TTFont("LSI", "/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf"))
    pdfmetrics.registerFont(TTFont("LSBI", "/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf"))
    pdfmetrics.registerFont(TTFont("NS", f"{FONT_DIR}/NotoSerifSC-Regular.ttf"))
    pdfmetrics.registerFont(TTFont("NSB", f"{FONT_DIR}/NotoSerifSC-Bold.ttf"))
    pdfmetrics.registerFont(TTFont("NSK", f"{FONT_DIR}/NotoSansSC-Bold.ttf"))
    _F.update(LS="LS", LSB="LSB", LSI="LSI", LSBI="LSBI", NS="NS", NSB="NSB", NSK="NSK")
    return _F


def is_cjk(ch):
    o = ord(ch)
    return (0x2E80 <= o <= 0x9FFF or 0x3000 <= o <= 0x303F or 0xFF00 <= o <= 0xFFEF
            or 0x3400 <= o <= 0x4DBF or o in (0x2018, 0x2019, 0x201C, 0x201D, 0x2014, 0x2026))


def font_for(ch, style):
    f = fonts()
    if is_cjk(ch):
        if style == 'b':
            return f["NSB"]
        if style == 'i':
            return f["NS"]      # no italic CJK: use regular
        if style == 'bi':
            return f["NSB"]
        return f["NS"]
    if style == 'b':
        return f["LSB"]
    if style == 'i':
        return f["LSI"]
    if style == 'bi':
        return f["LSBI"]
    return f["LS"]


# ------------------------------------------------------------- markup
TOKEN = re.compile(r'(\*\*|\*)')


def parse_markup(text):
    """`**bold**` / `*italic*` -> [(text, style)]"""
    out, bold, ital = [], False, False
    buf = ""
    i = 0
    while i < len(text):
        if text.startswith("**", i):
            if buf:
                out.append((buf, ('b' if bold else '') + ('i' if ital else '')))
                buf = ""
            bold = not bold
            i += 2
            continue
        if text[i] == '*':
            if buf:
                out.append((buf, ('b' if bold else '') + ('i' if ital else '')))
                buf = ""
            ital = not ital
            i += 1
            continue
        buf += text[i]
        i += 1
    if buf:
        out.append((buf, ('b' if bold else '') + ('i' if ital else '')))
    return out


NO_START = set("，。、；：？！）］｝」』〉》”’%‰…·—～")
NO_END = set("（［｛「『〈《“‘")


def atoms(text):
    """[(text, style, width, cjk, glue)] atoms; glue=True means it may not start a line"""
    at = []
    for seg, st in parse_markup(text):
        buf = ""
        bufst = st
        for ch in seg:
            if ch == ' ':
                if buf:
                    at.append((buf, bufst, buf))
                    buf = ""
                at.append((" ", st, ch))
                continue
            if is_cjk(ch):
                if buf:
                    at.append((buf, bufst, buf))
                    buf = ""
                at.append((ch, st, ch))
            else:
                if not buf:
                    bufst = st
                buf += ch
        if buf:
            at.append((buf, bufst, buf))
    out = []
    for t, st, raw in at:
        w = 0.0
        for ch in raw:
            w += pdfmetrics.stringWidth(ch, font_for(ch, st), 12)
        out.append(dict(text=raw, style=st, w=w, cjk=is_cjk(raw[0]) if raw else False,
                        space=(raw == ' ')))
    return out


def measure(atoms_list, size):
    tot = 0.0
    for a in atoms_list:
        tot += a['w'] * size / 12.0
    return tot


def break_lines(atoms_list, width, first_indent, size, align='justify'):
    """greedy line breaking with CJK rules (避头尾); returns list of lines (list of atoms)"""
    lines = []
    cur = []
    cur_w = 0.0
    limit = width - first_indent
    first = True
    for a in atoms_list:
        aw = a['w'] * size / 12.0
        if cur and cur_w + aw > limit + 0.01:
            new_line = []
            if a['text'] and a['text'][0] in NO_START:
                if len(cur) >= 2:
                    moved = cur.pop()
                    cur_w -= moved['w'] * size / 12.0
                    new_line.append(moved)
                else:
                    cur.append(a)
                    cur_w += aw
                    lines.append(cur)
                    cur, cur_w = [], 0.0
                    limit = width
                    first = False
                    continue
            while cur and cur[-1]['text'] and cur[-1]['text'][-1] in NO_END:
                moved = cur.pop()
                cur_w -= moved['w'] * size / 12.0
                new_line.insert(0, moved)
            lines.append(cur)
            cur = new_line + [a]
            cur_w = sum(x['w'] * size / 12.0 for x in cur)
            limit = width
            first = False
        else:
            cur.append(a)
            cur_w += aw
    if cur:
        lines.append(cur)
    return lines


def draw_line(c, atoms_line, x, y, size, extra=0.0, align='left', width=0.0):
    """draw one line; extra = extra px to distribute (justification)"""
    if not atoms_line:
        return
    c.setFillColorRGB(0, 0, 0)
    natural = sum(a['w'] * size / 12.0 for a in atoms_line)
    gaps = max(0, len(atoms_line) - 1)
    if align == 'justify' and extra > 0 and gaps:
        per = extra / gaps
    else:
        per = 0.0
    cx = x
    if align == 'right':
        cx = x + (width - natural)
    elif align == 'center':
        cx = x + (width - natural) / 2
    for i, a in enumerate(atoms_line):
        st = a['style']
        f = font_for(a['text'][0], st) if a['text'] else fonts()["NS"]
        c.setFont(f, size)
        c.drawString(cx, y, a['text'])
        cx += a['w'] * size / 12.0 + per

# ---------------------------------------------------------------- page rendering
BODY_SIZE = 13.0
HEAD_SIZE = 13.6
BANNER_SIZE = 19.0
CHAPTER_SIZE = 36.0
FOOT_SIZE = 9.6
EXAMPLE_SIZE = 12.6


def px(v):
    return v * PX2PT


def crop_icon(page, bar):
    """crop the little book graphic that sits at the left of a banner bar.
    Returns (ImageReader, (x0,x1) relative to bar x0) or None."""
    x0, y0, x1, y1 = bar
    im = Image.open(f"{IMG}/page-{page - 1:03d}.jpg").convert("L")
    import numpy as np
    top = max(0, y0 - 120)
    # the graphic sticks out above the bar: find its dark pixels there
    lim = x0 + int((x1 - x0) * 0.4)
    above = np.asarray(im.crop((x0, top, lim, max(top + 10, y0 - 8))))
    darkhit = (above < 140).mean(axis=0) > 0.05
    cols = np.where(darkhit)[0]
    if len(cols) == 0:
        return None
    cx0 = max(0, int(cols.min()) - 14)
    cx1 = min(x1 - x0, int(cols.max()) + 14)
    if cx1 - cx0 > (x1 - x0) * 0.4:
        return None
    full = im.crop((x0 + cx0, top, x0 + cx1, y1)).convert("RGB")
    buf = io.BytesIO()
    full.save(buf, format="PNG")
    buf.seek(0)
    return ImageReader(buf), (cx0, cx1), top


def banner_text_clusters(page, bar, icon_end, text_rows):
    """x positions of the white text clusters inside a banner bar"""
    import numpy as np
    x0, y0, x1, y1 = bar
    im = Image.open(f"{IMG}/page-{page - 1:03d}.jpg").convert("L")
    ty0 = max(y0, text_rows[0])
    ty1 = min(y1 - 4, text_rows[1])
    if ty1 <= ty0:
        return []
    a = np.asarray(im.crop((x0 + icon_end, ty0, x1, ty1)))
    colhit = (a > 170).mean(axis=0) > 0.02
    raw = []
    start = None
    gap = 0
    for i, hit in enumerate(colhit):
        if hit:
            if start is None:
                start = i
            gap = 0
        else:
            if start is not None:
                gap += 1
                if gap > 22:
                    raw.append([start, i - gap])
                    start = None
    if start is not None:
        raw.append([start, len(colhit)])
    merged = []
    for c in raw:
        if merged and c[0] - merged[-1][1] < 45:
            merged[-1][1] = c[1]
        else:
            merged.append(c)
    return [(a0 + icon_end, a1 + icon_end) for a0, a1 in merged]


def draw_banner(c, spec, trans, page):
    bars = spec.get('banners') or []
    tb = trans.get('banners') or []
    for i, b in enumerate(bars):
        bar = b.get('bar')
        if not bar:
            continue
        bx0, by0, bx1, by1 = bar
        c.setFillColorRGB(0, 0, 0)
        c.rect(px(bx0), PAGE_H - px(by1), px(bx1 - bx0), px(by1 - by0), stroke=0, fill=1)
        ic = crop_icon(page, bar)
        icon_end = 0
        if ic:
            reader, (cx0, cx1), top = ic
            icon_end = cx1
            c.drawImage(reader, px(bx0 + cx0), PAGE_H - px(by1), px(cx1 - cx0), px(by1 - top),
                        mask=None, preserveAspectRatio=False)
        txt = tb[i] if i < len(tb) else b['text']
        if not txt:
            continue
        num, title = txt, ''
        if '|' in txt:
            num, title = [s.strip() for s in txt.split('|', 1)]
        clusters = banner_text_clusters(page, bar, icon_end + 45, (b['y0'], b['y1']))
        size = BANNER_SIZE
        base_y = PAGE_H - px((b['y0'] + b['y1']) / 2) - size * 0.32
        num_x = px(clusters[0][0]) if (num and clusters) else px(b['x0'])
        if num:
            c.setFillColorRGB(1, 1, 1)
            c.setFont(fonts()["NSB"], size)
            c.drawString(num_x, base_y, num)
        if title:
            if clusters and (not num or len(clusters) > 1):
                tx = px(clusters[1][0]) if (num and len(clusters) > 1) else px(clusters[0][0])
            else:
                tx = num_x + pdfmetrics.stringWidth(num, fonts()["NSB"], size) + size * 0.45
            c.setFillColorRGB(1, 1, 1)
            c.setFont(fonts()["NSB"], size)
            c.drawString(tx, base_y, title)


def draw_footer(c, spec, trans):
    txt = trans.get('footer')
    if not txt:
        return
    fs = spec.get('footers') or []
    if not fs:
        return
    left_most = min(fs, key=lambda f: f['x0'])
    right_most = max(fs, key=lambda f: f['x1'])
    y = PAGE_H - px((left_most['y0'] + left_most['y1']) / 2) - FOOT_SIZE * 0.32
    c.setFillColorRGB(0, 0, 0)
    c.setFont(fonts()["NSB"], FOOT_SIZE)
    if left_most['x0'] < 900:                       # verso: page number | book title
        x = px(left_most['x0'])
    else:                                           # recto: chapter title | page number
        x = px(right_most['x1']) - pdfmetrics.stringWidth(txt, fonts()["NSB"], FOOT_SIZE)
    c.drawString(x, y, txt)


def block_metrics(spec, b):
    """(left, width, indent) in points for a body-type block"""
    base_left = spec['base_left']
    right = spec['right_margin']
    style = b['style']
    if style == 'display' or style == 'quote':
        left = px(b['x0'])
        width = px(right) - left
        indent = 0
    else:
        left = px(base_left)
        width = px(right) - left
        indent = px(b['x0']) - left
    return left, width, indent


def fit_size(spec, b, text, avail, base=BODY_SIZE, floor=11.0):
    """largest font size (<= base) at which the translation fits the block"""
    if b['kind'] in ('heading', 'example') or b['style'] == 'table':
        return base
    left, width, indent = block_metrics(spec, b)
    leading = px(spec['leading'])
    ats = atoms(text)
    size = base
    while True:
        lines = break_lines(ats, width, indent, size, 'justify')
        need = (len(lines) - 1) * leading + size * 0.95
        if need <= avail + 0.5 or size <= floor:
            return size
        size -= 0.25


def draw_block(c, spec, b, text, avail=None, size=None):
    """render one translated block; returns number of lines drawn"""
    if not text:
        return 0
    base_left = spec['base_left']
    right = spec['right_margin']
    leading = px(spec['leading'])
    style = b['style']
    kind = b['kind']
    if kind == 'heading':
        size = HEAD_SIZE
        num, title = b.get('num'), b.get('title')
        num_x = px(b.get('num_x0', b['x0']))
        title_x = px(b.get('title_x0', b['x0']))
        if b.get('num') and text.strip().startswith(tuple('0123456789')):
            # translated text may carry its own numbering; fall back to spec pieces
            pass
        if b.get('num') and '|' in text:
            npart, tpart = [s.strip() for s in text.split('|', 1)]
            c.setFont(fonts()["NSB"], size)
            c.setFillColorRGB(0, 0, 0)
            if abs(num_x - title_x) < 2:
                c.drawString(px(b['x0']), PAGE_H - px(b['y0']) - size * 0.80, text.replace('|', ' ', 1))
            else:
                c.drawString(num_x, PAGE_H - px(b['y0']) - size * 0.80, npart)
                c.drawString(title_x, PAGE_H - px(b['y0']) - size * 0.80, tpart)
            return 1
        c.setFont(fonts()["NSB"], size)
        c.setFillColorRGB(0, 0, 0)
        c.drawString(title_x if b.get('num') else px(b['x0']),
                     PAGE_H - px(b['y0']) - size * 0.80, text)
        return 1

    if kind == 'example':
        size = EXAMPLE_SIZE
        num = b.get('num')
        cellx = b.get('cells') or [[b['x0']]]
        row = cellx[0] if cellx else [b['x0']]
        y = PAGE_H - px(b['y0']) - size * 0.86
        if '|' in text:
            # multi-cell example (e.g. dialogue columns)
            parts = text.split('|')
            c.setFillColorRGB(0, 0, 0)
            if num:
                c.setFont(fonts()["LS"], size)
                c.drawString(px(row[0]), y, "(%s)" % num)
            for i, part in enumerate(parts):
                part = part.strip()
                if not part:
                    continue
                cx = px(row[i + 1]) if i + 1 < len(row) else px(row[-1])
                ats = atoms(part)
                lines = break_lines(ats, px(right) - cx, 0, size, 'left')
                for j, ln in enumerate(lines):
                    draw_line(c, ln, cx, y - j * leading, size, 0, 'left', px(right) - cx)
            return 1
        tx = px(b['x0'])
        if num:
            c.setFont(fonts()["LS"], size)
            c.setFillColorRGB(0, 0, 0)
            c.drawString(tx, y, "(%s)" % num)
            tx += px(135)
            cont = px(163)
        else:
            cont = px(0)
        box_w = px(right) - tx
        ats = atoms(text)
        lines = break_lines(ats, box_w, 0, size, 'justify')
        for i, ln in enumerate(lines):
            lx = tx if i == 0 else tx + (cont - px(135) if num else 0)
            w = box_w if i == 0 else box_w - (cont - px(135) if num else 0)
            nat = sum(a['w'] * size / 12.0 for a in ln)
            extra = max(0.0, w - nat) if i < len(lines) - 1 else 0.0
            draw_line(c, ln, lx, y - i * leading, size, extra, 'justify', w)
        return len(lines)

    size = size or BODY_SIZE
    centered = False
    if style in ('table', 'display') and 'cells' in b:
        rows = text.split('\n')
        cellx = b['cells']
        y = PAGE_H - px(b['y0']) - size * 0.86
        c.setFillColorRGB(0, 0, 0)
        for ri, row in enumerate(rows):
            xs = cellx[ri] if ri < len(cellx) else [b['x0']]
            parts = row.split('|')
            right_align_last = '||' in row
            if right_align_last:
                parts = [p for p in row.split('||')[0].split('|')]
            for ci, part in enumerate(parts):
                part = part.strip()
                if not part:
                    continue
                cx = px(xs[ci]) if ci < len(xs) else px(xs[-1])
                avail = px(right) - cx
                ats = atoms(part)
                lines = break_lines(ats, avail, 0, size, 'left')
                for i, ln in enumerate(lines):
                    draw_line(c, ln, cx, y - ri * leading - i * leading, size, 0, 'left', avail)
            if right_align_last:
                tail = row.split('||')[1].strip()
                if tail:
                    cx = px(b.get('col2_x', xs[-1] if xs else b['x0']))
                    ats = atoms(tail)
                    lines = break_lines(ats, px(right) - cx, 0, size, 'left')
                    for i, ln in enumerate(lines):
                        nat = sum(a['w'] * size / 12.0 for a in ln)
                        draw_line(c, ln, px(b['x1']) - nat, y - ri * leading - i * leading, size, 0, 'left', 0)
        return len(rows)
    if style == 'display':
        left = px(b['x0'])
        width = px(right) - left
        indent = 0
    elif style == 'quote':
        left = px(b['x0'])
        width = px(right) - left
        indent = 0
        if b['nlines'] == 1 and abs((b['x0'] - base_left) - (right - b['x1'])) < 110:
            centered = True
    else:
        left = px(base_left)
        width = px(right) - left
        indent = px(b['x0']) - left
    ats = atoms(text)
    lines = break_lines(ats, width, indent, size, 'justify')
    # shrink slightly when the translation no longer fits the original block
    def need(n, sz):
        return (n - 1) * leading + sz * 0.95
    if avail:
        while need(len(lines), size) > avail + 0.5 and size > 11.0:
            size -= 0.25
            lines = break_lines(ats, width, indent, size, 'justify')
        if need(len(lines), size) > avail + 0.5:
            print(f"  ! overflow page {spec['page']} block y={b['y0']}: "
                  f"{len(lines)} lines need {need(len(lines), size):.1f}pt > {avail:.1f}pt")
    if style == 'display' and abs((b['x0'] - base_left) - (right - b['x1'])) < 70:
        centered = True
    y = PAGE_H - px(b['y0']) - size * 0.86
    for i, ln in enumerate(lines):
        lx = left + (indent if i == 0 else 0)
        w = width - (indent if i == 0 else 0)
        nat = sum(a['w'] * size / 12.0 for a in ln)
        extra = max(0.0, w - nat) if i < len(lines) - 1 else 0.0
        al = 'center' if centered else ('justify' if style != 'display' else 'left')
        draw_line(c, ln, lx, y - i * leading, size, extra, al, w)
    return len(lines)


def draw_chapter_panel(c, page, trans):
    """chapter-opening page: reproduce the left graphic panel + 第N章 label"""
    im = Image.open(f"{IMG}/page-{page - 1:03d}.jpg")
    import numpy as np
    a = np.asarray(im.convert("L"))
    dark = a < 150
    colfrac = dark[:900].mean(axis=0)
    panel_w = int(np.where(colfrac > 0.5)[0].max()) if (colfrac > 0.5).any() else 537
    # panel height: rows where the left columns stay dark
    rowfrac = dark[:, :panel_w - 10].mean(axis=1)
    rows = np.where(rowfrac > 0.55)[0]
    panel_h = int(rows.max()) + 1 if len(rows) else 780
    panel = im.crop((0, 0, panel_w + 4, panel_h)).convert("RGB")
    buf = io.BytesIO()
    panel.save(buf, format="PNG")
    buf.seek(0)
    c.drawImage(ImageReader(buf), 0, PAGE_H - px(panel_h), px(panel_w + 4), px(panel_h),
                preserveAspectRatio=False)
    label = trans.get('chapter_label')
    if label:
        pass


def render_page(c, spec, trans):
    page = spec['page']
    c.setFillColorRGB(1, 1, 1)
    c.rect(0, 0, PAGE_W, PAGE_H, stroke=0, fill=1)
    if trans.get('chapter_open'):
        draw_chapter_panel(c, page, trans)
    # chapter title (big display type)
    ct = trans.get('chapter_title')
    if ct:
        for b in spec['blocks']:
            txt = b['text'].strip()
            if b['nlines'] == 1 and len(txt) > 4 and txt.upper() == txt and not txt.isdigit():
                c.setFillColorRGB(0, 0, 0)
                c.setFont(fonts()["NSB"], CHAPTER_SIZE)
                c.drawString(px(b['x0']), PAGE_H - px(b['y0']) - CHAPTER_SIZE * 0.82, ct)
                cl = trans.get('chapter_label')
                if cl:
                    c.setFont(fonts()["NSB"], 24)
                    c.drawString(px(b['x0']), PAGE_H - px(b['y0']) + 46, cl)
                break
    draw_banner(c, spec, trans, page)
    blocks = trans.get('blocks') or []
    spec_blocks = spec['blocks']
    # room available for each block and the page-wide font size
    avail_list = []
    footers = spec.get('footers') or []
    foot_y = min((f['y0'] for f in footers), default=None)
    for i, b in enumerate(spec_blocks):
        if i + 1 < len(spec_blocks):
            limit_y = min(spec_blocks[i + 1]['y0'], b['y0'] + 1400)
            if foot_y:
                limit_y = min(limit_y, foot_y - 30)
        else:
            limit_y = (foot_y - 12) if foot_y else 2850
        avail_list.append(px(limit_y - b['y0']) - 2)
    sizes = []
    for i, b in enumerate(spec_blocks):
        txt = blocks[i] if i < len(blocks) else ''
        if not txt:
            continue
        sizes.append((i, fit_size(spec, b, txt, avail_list[i])))
    body_sizes = [s for i, s in sizes if spec_blocks[i]['kind'] not in ('heading', 'example')]
    page_size = min(body_sizes) if body_sizes else BODY_SIZE
    for i, b in enumerate(spec_blocks):
        txt = blocks[i] if i < len(blocks) else ''
        if not txt:
            continue
        sz = page_size if b['kind'] not in ('heading', 'example') else None
        draw_block(c, spec, b, txt, avail_list[i], sz)
    draw_footer(c, spec, trans)
    c.showPage()
