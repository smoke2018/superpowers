import os, subprocess, glob
from concurrent.futures import ProcessPoolExecutor

SRC = "/workspace/.uploads/51650b9d-9f6e-4e87-a260-518a97d615b7_新编简明英语语言学教程 戴炜栋 何兆熊主编_99-179.pdf"
IMG = "/workspace/work/img"
TSV = "/workspace/work/tsv"
TXT = "/workspace/work/txt"
os.makedirs(IMG, exist_ok=True)
os.makedirs(TSV, exist_ok=True)
os.makedirs(TXT, exist_ok=True)

# extract original jpegs (lossless) for pages 1..80
if not glob.glob(f"{IMG}/page-*.jpg"):
    subprocess.run(["pdfimages", "-f", "1", "-l", "80", "-j", SRC, f"{IMG}/page"], check=True)

files = sorted(glob.glob(f"{IMG}/page-*.jpg"))
files = [f for f in files if int(os.path.basename(f).split("-")[1].split(".")[0]) <= 80]


def run(f):
    n = int(os.path.basename(f).split("-")[1].split(".")[0])
    base = os.path.basename(f).split(".")[0]
    tsv = f"{TSV}/{base}.tsv"
    txt = f"{TXT}/{base}.txt"
    if not os.path.exists(tsv):
        subprocess.run(["tesseract", f, f"{TSV}/{base}", "-l", "eng", "--psm", "3", "tsv"],
                       check=True, capture_output=True)
    if not os.path.exists(txt):
        subprocess.run(["tesseract", f, f"{TXT}/{base}", "-l", "eng", "--psm", "3"],
                       check=True, capture_output=True)
    return base


if __name__ == "__main__":
    with ProcessPoolExecutor(max_workers=2) as ex:
        for r in ex.map(run, files):
            print("done", r, flush=True)
