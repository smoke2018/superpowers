"""Print a per-page work list (blocks with geometry + OCR text) for translation."""
import json, sys

SPEC = "/workspace/work/spec"

for p in range(int(sys.argv[1]), int(sys.argv[2]) + 1):
    s = json.load(open(f"{SPEC}/page-{p:03d}.json"))
    print(f"\n{'='*100}\nPAGE {p}  (body {s['body_size']}pt, leading {s['leading']}px, "
          f"base_left {s['base_left']}, right {s['right_margin']})")
    for i, b in enumerate(s['blocks']):
        print(f"[{i:2d}] {b['kind']}/{b['style']:8s} x[{b['x0']:5d},{b['x1']:5d}] "
              f"y[{b['y0']:5d},{b['y1']:5d}] n={b['nlines']} num={b['num']}")
        for ln in b.get('_lines', []):
            print("      ", ln)
        print("      >>", b['text'])
    for i, b in enumerate(s['banners']):
        print(f"[B{i}] banner x[{b['x0']},{b['x1']}] y[{b['y0']},{b['y1']}] bar={b['bar']} >> {b['text']}")
    for i, f in enumerate(s['footers']):
        print(f"[F{i}] footer x[{f['x0']},{f['x1']}] y[{f['y0']},{f['y1']}] >> {f['text']}")
