"""Extract original page images from the scan and OCR them (eng) with coordinates."""
import os, subprocess, glob, sys
from concurrent.futures import ProcessPoolExecutor

SRC = "/workspace/.uploads/51650b9d-9f6e-4e87-a260-518a97d615b7_新编简明英语语言学教程 戴炜栋 何兆熊主编_99-179.pdf"
IMG = "/workspace/work/img"
TSV = "/workspace/work/tsv"
TXT = "/workspace/work/txt"


def main():
    for d in (IMG, TSV, TXT):
        os.makedirs(d, exist_ok=True)
    if not glob.glob(f"{IMG}/page-*.jpg"):
        subprocess.run(["pdfimages", "-f", "1", "-l", "80", "-j", SRC, f"{IMG}/page"], check=True)
    files = [f for f in sorted(glob.glob(f"{IMG}/page-*.jpg"))
             if int(os.path.basename(f).split("-")[1].split(".")[0]) <= 79]

    def run(f):
        base = os.path.basename(f).split(".")[0]
        if not os.path.exists(f"{TSV}/{base}.tsv"):
            subprocess.run(["tesseract", f, f"{TSV}/{base}", "-l", "eng", "--psm", "3", "tsv"],
                           check=True, capture_output=True)
        if not os.path.exists(f"{TXT}/{base}.txt"):
            subprocess.run(["tesseract", f, f"{TXT}/{base}", "-l", "eng", "--psm", "3"],
                           check=True, capture_output=True)
        return base

    with ProcessPoolExecutor(max_workers=2) as ex:
        for i, r in enumerate(ex.map(run, files)):
            print("done", r, flush=True)


if __name__ == "__main__":
    main()
