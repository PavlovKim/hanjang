#!/bin/bash
# hwp 시험 전부 차례로(16개 + 쪽 수 같음 · 캐시 같음 · 200쪽 성능): build/rhwp-src/run-hwp-tests.sh <기록 폴더>
cd "$(dirname "$0")/../.."
out=${1:-/tmp/hwp-tests}; mkdir -p "$out"
for f in hwp hwp-features hwp-chart-new hwp-shapes hwp-picture hwp-table hwp-hf hwp-page hwp-style hwp-keys hwp-extras hwp-pdf hwp-compat hwp-ai hwp-format hwp-spell hwp-reflow hwp-cache hwp-perf; do
  timeout 900 node test/$f.test.mjs > "$out/$f.log" 2>&1; rc=$?
  echo "$f rc=$rc $(grep -c '  FAIL' "$out/$f.log") fail / $(grep -c '  ok' "$out/$f.log") ok"
done
