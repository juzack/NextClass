#!/usr/bin/env bash
# work/의 Apps Script 원본을 dist/apps-script/로 복사한다(배포본 갱신).
# 사용: bash dist/build.sh        (저장소 루트 어디서 실행해도 됨)
# 테스트가 실패하면 복사하지 않는다.
set -euo pipefail

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
SRC="$ROOT/work"
OUT="$ROOT/dist/apps-script"
FILES=(Core.js Sheets.js Import.js Relations.js Adjust.js RelationSidebar.html ReportUpload.html AdjustDialog.html ProgressDialog.html appsscript.json)

(cd "$SRC" && node --test tests/ >/dev/null) || { echo "테스트 실패: 배포본을 갱신하지 않았습니다. (cd work && node --test tests/)"; exit 1; }

mkdir -p "$OUT"
for f in "${FILES[@]}"; do cp "$SRC/$f" "$OUT/$f"; done
# 예전 빌드에만 있던 파일 정리
for f in "$OUT"/*; do
  name="$(basename "$f")"
  [[ " ${FILES[*]} .clasp.json " == *" $name "* ]] || rm -f "$f"
done

echo "dist/apps-script 갱신 완료 (${#FILES[@]}개 파일)"
echo "다음: 템플릿 시트에 반영하려면 dist/RELEASE.md 의 '3. 코드 갱신' 참고"
