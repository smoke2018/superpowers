import glob, os, json
import numpy as np
from PIL import Image

IMG = "/workspace/work/img"
out = {}
for f in sorted(glob.glob(f"{IMG}/page-*.jpg")):
    n = int(os.path.basename(f).split("-")[1].split(".")[0])
    if n > 80:
        continue
    im = Image.open(f).convert("L")
    a = np.asarray(im)
    H, W = a.shape
    dark = a < 128
    # horizontal dark bands (banner bars): rows where dark pixel fraction is high
    rowfrac = dark.mean(axis=1)
    bands = []
    inb = False
    for y, fr in enumerate(rowfrac):
        if fr > 0.45 and not inb:
            inb, y0 = True, y
        elif fr <= 0.45 and inb:
            inb = False
            if y - y0 > 8:
                bands.append((y0, y))
    if inb:
        bands.append((y0, H))
    # bounding box of all dark content
    ys, xs = np.where(dark)
    bbox = (int(xs.min()), int(ys.min()), int(xs.max()), int(ys.max())) if len(xs) else None
    # gray-level histogram to detect photos/figures (continuous tone)
    hist = np.histogram(a, bins=16, range=(0, 256))[0]
    mid = hist[4:12].sum() / max(1, a.size)
    out[n] = {"size": [W, H], "bands": bands, "bbox": bbox, "midtone_ratio": round(float(mid), 4)}

with open("/workspace/work/structure.json", "w") as fh:
    json.dump(out, fh, indent=1)

for n in sorted(out):
    d = out[n]
    print(n, "bands", [(round(a / H, 3), round(b / H, 3)) for a, b in d["bands"]],
          "bbox", [round(v / (H if k % 2 else d['size'][0]), 3) for k, v in enumerate(d["bbox"])] if d["bbox"] else None,
          "mid", d["midtone_ratio"])
