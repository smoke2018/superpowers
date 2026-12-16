"""Subset + CFF->TTF (cu2qu) conversion of Noto CJK fonts for reportlab."""
import os
from fontTools.ttLib import TTFont, newTable
from fontTools import subset
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.pens.cu2quPen import Cu2QuPen

OUT = "/workspace/work/fonts"
os.makedirs(OUT, exist_ok=True)

UNICODES = []
for a, b in [(0x20, 0x7F), (0xA0, 0x100), (0x100, 0x250), (0x250, 0x2B0), (0x2B0, 0x300),
             (0x300, 0x370), (0x370, 0x400), (0x2000, 0x2070), (0x2070, 0x20D0), (0x20D0, 0x2100),
             (0x2100, 0x2150), (0x2150, 0x2200), (0x2200, 0x2300), (0x2300, 0x2400), (0x2500, 0x2600),
             (0x25A0, 0x2600), (0x2600, 0x27C0), (0x3000, 0x3040), (0x31C0, 0x3200), (0x3200, 0x3300),
             (0x3400, 0x3500), (0x4E00, 0xA000), (0xF900, 0xFB00), (0xFE30, 0xFF00), (0xFF00, 0xFFF0)]:
    UNICODES += list(range(a, b))


def subset_font(src, dst):
    f = TTFont(src)
    opts = subset.Options()
    opts.desubroutinize = True
    opts.drop_tables += ['DSIG']
    opts.notdef_outline = True
    opts.recalc_bounds = True
    opts.recalc_average_width = True
    opts.glyph_names = False
    s = subset.Subsetter(options=opts)
    s.populate(unicodes=UNICODES)
    s.subset(f)
    f.save(dst)


def cff_to_ttf(src, dst, max_err=1.0):
    font = TTFont(src)
    gs = font.getGlyphSet()
    order = font.getGlyphOrder()
    glyf = newTable("glyf")
    glyf.glyphOrder = order
    glyf.glyphs = {}
    for gn in order:
        pen = TTGlyphPen(None)
        qpen = Cu2QuPen(pen, max_err=max_err, reverse_direction=True)
        try:
            gs[gn].draw(qpen)
        except Exception:
            pen.glyphs = {}
        glyf.glyphs[gn] = pen.glyph()
    font["glyf"] = glyf
    loca = newTable("loca")
    loca.glyphOrder = order
    font["loca"] = loca
    for t in ("CFF ", "VORG"):
        if t in font:
            del font[t]
    font.sfntVersion = "\x00\x01\x00\x00"
    font["head"].indexToLocFormat = 1
    maxp = font["maxp"]
    maxp.tableVersion = 0x00010000
    for attr, default in (("maxZones", 1), ("maxTwilightPoints", 0), ("maxStorage", 0),
                          ("maxFunctionDefs", 0), ("maxInstructionDefs", 0),
                          ("maxStackElements", 0), ("maxSizeOfInstructions", 0),
                          ("maxComponentElements", 0)):
        if not hasattr(maxp, attr):
            setattr(maxp, attr, default)
    font.save(dst)


JOBS = [
    ("/usr/share/fonts/opentype/noto-cjk-otf/NotoSerifCJKsc-Regular.otf", "NotoSerifSC-Regular"),
    ("/usr/share/fonts/opentype/noto-cjk-otf/NotoSerifCJKsc-Bold.otf", "NotoSerifSC-Bold"),
    ("/usr/share/fonts/opentype/noto-cjk-otf/NotoSansCJKsc-Bold.otf", "NotoSansSC-Bold"),
]

if __name__ == "__main__":
    for src, name in JOBS:
        if not os.path.exists(src):
            print("missing", src)
            continue
        base = f"{OUT}/{name}"
        sub, ttf = base + "-sub.otf", base + ".ttf"
        if not os.path.exists(sub):
            print("subsetting", src, flush=True)
            subset_font(src, sub)
        if not os.path.exists(ttf):
            print("converting", sub, flush=True)
            cff_to_ttf(sub, ttf)
        print("ok", ttf, os.path.getsize(ttf) // 1024, "KB")
