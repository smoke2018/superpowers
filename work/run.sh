#!/bin/sh
# 重建流程：OCR -> 版面分析 -> 渲染 PDF
# 用法: sh run.sh <起始页> <结束页> [输出PDF]
set -e
cd /workspace/work
A=${1:-1}; B=${2:-10}; OUT=${3:-/workspace/work/out/sample.pdf}

if [ ! -f fonts/NotoSerifSC-Regular.ttf ]; then
  python3 mkfonts.py
fi
if [ ! -f tsv/page-000.tsv ]; then
  python3 ocr.py
fi
python3 build_spec.py 1 80
python3 build.py "$A" "$B" "$OUT"
