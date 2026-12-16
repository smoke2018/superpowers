"""Subset + CFF->TTF (cu2qu) conversion of Noto Serif CJK SC for reportlab."""
import os, sys
from fontTools.ttLib import TTFont, newTable
from fontTools import subset
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.pens.cu2quPen import Cu2QuPen

OUT = "/workspace/work/fonts"
os.makedirs(OUT, exist_ok=True)

UNICODES = []
UNICODES += list(range(0x0020, 0x007F))
UNICODES += list(range(0x00A0, 0x0100))
UNICODES += list(range(0x0100, 0x0250))
UNICODES += list(range(0x0250, 0x02B0))   # IPA
UNICODES += list(range(0x02B0, 0x0300))   # spacing modifiers
UNICODES += list(range(0x0300, 0x0370))   # combining diacritics
UNICODES += list(range(0x0370, 0x0400))   # greek
UNICODES += list(range(0x2000, 0x2070))   # general punctuation
UNICODES += list(range(0x2070, 0x20D0))
UNICODES += list(range(0x20D0, 0x2100))
UNICODES += list(range(0x2100, 0x2150))
UNICODES += list(range(0x2150, 0x2200))   # number forms
UNICODES += list(range(0x2200, 0x2300))   # math operators
UNICODES += list(range(0x2300, 0x2400))   # misc technical
UNICODES += list(range(0x2500, 0x2600))   # box drawing
UNICODES += list(range(0x25A0, 0x2600))
UNICODES += list(range(0x2600, 0x27C0))
UNICODES += list(range(0x3000, 0x3040))   # CJK punctuation
UNICODES += list(range(0x31C0, 0x3200))
UNICODES += list(range(0x3200, 0x3300))   # enclosed CJK
UNICODES += list(range(0x3400, 0x3500))   # ext A (rarely used; keep some)
UNICODES += list(range(0x4E00, 0xA000))   # CJK unified
UNICODES += list(range(0xF900, 0xFB00))   # compat ideographs
UNICODES += list(range(0xFE30, 0xFE50))
UNICODES += list(range(0xFF00, 0xFFF0))   # fullwidth forms
UNICODES += list(range(0xFE30, 0xFF00))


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
    return dst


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
        except Exception as e:
            print("skip", gn, e)
            pen.glyphs = {}
        glyf.glyphs[gn] = pen.glyph()
    font["glyf"] = glyf
    loca = newTable("loca")
    loca.glyphOrder = order
    font["loca"] = loca
    # remove CFF-specific tables
    for t in ("CFF ", "VORG"):
        if t in font:
            del font[t]
    font.sfntVersion = "\x00\x01\x00\x00"   # TrueType sfnt version
    head = font["head"]
    head.indexToLocFormat = 1
    maxp = font["maxp"]
    maxp.tableVersion = 0x00010000
    for attr, default in (("maxZones", 1), ("maxTwilightPoints", 0), ("maxStorage", 0),
                          ("maxFunctionDefs", 0), ("maxInstructionDefs", 0),
                          ("maxStackElements", 0), ("maxSizeOfInstructions", 0),
                          ("maxComponentElements", 0,)):
        if not hasattr(maxp, attr):
            setattr(maxp, attr, default)
    font.save(dst)
    print("saved", dst, os.path.getsize(dst) // 1024, "KB", len(order), "glyphs")


if __name__ == "__main__":
    jobs = [
        ("/usr/share/fonts/opentype/noto-cjk-otf/NotoSerifCJKsc-Regular.otf", "NotoSerifSC-Regular", False),
        ("/usr/share/fonts/opentype/noto-cjk-otf/NotoSerifCJKsc-Bold.otf", "NotoSerifSC-Bold", False),
        ("/usr/share/fonts/opentype/noto-cjk-otf/NotoSansCJKsc-Bold.otf", "NotoSansSC-Bold", True),
    ]
    for src, name, skip_sub in jobs:
        base = f"{OUT}/{name}"
        sub = base + "-sub.otf"
        ttf = base + ".ttf"
        if not os.path.exists(sub):
            print("subsetting", src, flush=True)
            subset_font(src, sub)
        if not os.path.exists(ttf):
            print("converting", sub, flush=True)
            cff_to_ttf(sub, ttf)
        else:
            print("exists", ttf)
