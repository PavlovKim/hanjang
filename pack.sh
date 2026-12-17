#!/bin/bash
# vsix 만들기: ./pack.sh [editor|viewer|all]  (기본 all)
#   → $OUTDIR/hanjang-editor-<버전>.vsix · hanjang-viewer-<버전>.vsix
# 한장 에디터와 한장 뷰어는 같은 코드다. 뷰어는 package.json 을 바꿔 묶는다(build/variant.py):
#   이름 hanjang-viewer · 명령/보기 앞머리 hanjangViewer · 새 문서·AI 없음 → 확장이 보기 전용으로 연다.
set -e
R=$(cd "$(dirname "$0")" && pwd)
V=$(python3 -c "import json;print(json.load(open('$R/ext/package.json'))['version'])")
OUTDIR=${OUTDIR:-$R/dist}
mkdir -p "$OUTDIR"
one() {
  local KIND=$1 OUT="$OUTDIR/hanjang-$1-$V.vsix"
  local T; T=$(mktemp -d)
  mkdir -p "$T/extension"
  cp -r "$R/ext/." "$T/extension/"
  cp "$R/LICENSE" "$T/extension/LICENSE.txt" 2>/dev/null || true
  python3 "$R/build/variant.py" "$KIND" "$T/extension" "$T/unused.vsixmanifest"
  for f in "$T"/extension/media/ed/*.js "$T"/extension/media/lib/fx*.js "$T"/extension/media/lib/spell/*.js "$T"/extension/media/app.js "$T"/extension/extension.js; do node --check "$f"; done
  [ -f "$T/extension/ai.js" ] && node --check "$T/extension/ai.js"
  # 묶기는 공식 도구(vsce)로 — 형식 목록·공개 표시 등 마켓 규격을 맞춘다(직접 zip 으로 묶은 건 마켓이 TF400898 로 거부)
  rm -f "$OUT"; (cd "$T/extension" && npx -y @vscode/vsce@4.1.1 package --no-dependencies --no-update-package-json -o "$OUT" </dev/null >/dev/null)
  rm -rf "$T"
  echo "$OUT $(du -h "$OUT" | cut -f1)"
}
case "${1:-all}" in
  editor) one editor ;;
  viewer) one viewer ;;
  all) one editor; one viewer ;;
  *) echo "쓰는 법: ./pack.sh [editor|viewer|all]"; exit 1 ;;
esac
