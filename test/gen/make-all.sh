#!/bin/bash
# 시험 견본(test/samples) 전부 다시 만들기 — 모두 지어낸 공개용 내용. 저장소 맨 위에서: bash test/gen/make-all.sh
# 큰 견본(big20k·big100k.xlsx · big200.docx · pptx-big.pptx)은 시험이 없으면 스스로 만든다.
set -e
cd "$(dirname "$0")/../.."
node test/gen/make-samples.cjs      # 엑셀·csv(xls 는 LibreOffice 필요)
node test/gen/make-pivot.cjs        # pivot.xlsx · macro.xlsm
node test/gen/make-shapes.cjs       # shapes.xlsx
node test/gen/make-docs.mjs         # t.md · t.pdf · t.zip
node test/gen/make-docx-samples.mjs # t·chart·math·notes·spell.docx
node test/gen/make-pptx-samples.mjs # 파워포인트 견본 · 그림·소리·동영상
node test/gen/make-hwp-samples.mjs  # t.hwp · t.hwpx · zz-ax.hwp · hwp-chart.hwpx
