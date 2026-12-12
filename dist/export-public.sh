#!/usr/bin/env bash
# 공개 저장소용 깨끗한 사본을 만든다(개발 기록·분석 자료·시트 ID 없이 지금 커밋된 내용만).
# 사용: bash dist/export-public.sh <빈 폴더>
#   그다음 그 폴더에서: git init -b main && git add . && git commit -m "NextClass vX.Y.Z" 후 GitHub에 push
set -euo pipefail

OUT="${1:?사용: bash dist/export-public.sh <빈 폴더>}"
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
cd "$ROOT"

# 공개할 경로 (analysis/, bench/, versions/, deploy/는 넣지 않는다)
PATHS=(README.md CONTRIBUTING.md CHANGELOG.md LICENSE .gitignore .github work dist)
INCLUDE=()
for p in "${PATHS[@]}"; do
  [ -n "$(git ls-files -- "$p")" ] && INCLUDE+=("$p")
done

if [ -n "$(git status --porcelain -- "${INCLUDE[@]}")" ]; then
  echo "커밋하지 않은 변경이 있습니다. 먼저 커밋하세요:"; git status --short -- "${INCLUDE[@]}"; exit 1
fi
mkdir -p "$OUT"
if [ -n "$(ls -A "$OUT")" ]; then echo "빈 폴더가 아닙니다: $OUT"; exit 1; fi

git archive HEAD "${INCLUDE[@]}" | tar -x -C "$OUT"

# 민감 정보 점검: 이메일, 구글 문서·스크립트 ID 모양의 긴 값, 바로가기·clasp 설정 파일
BAD=0
if find "$OUT" \( -name '*.gsheet' -o -name '.clasp.json' -o -name '.clasprc.json' \) | grep -q .; then
  echo "올리면 안 되는 파일이 있습니다:"; find "$OUT" \( -name '*.gsheet' -o -name '.clasp.json' -o -name '.clasprc.json' \); BAD=1
fi
# 모든 도메인의 이메일을 잡는다. 공개 문의 이메일은 사용자 결정(2026-12-13)으로 안내 페이지에만 허용한다.
CONTACT='juzack@jbedu\.kr'
EMAILS="$(grep -rIoE '[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}' "$OUT" | grep -vE '@(users\.noreply\.github\.com|example\.(com|org))$' \
  | grep -vE "^$OUT/dist/guide/index\.html:$CONTACT\$" || true)"
if [ -n "$EMAILS" ]; then
  echo "$EMAILS"; echo "↑ 이메일 주소입니다."; BAD=1
fi
# 사본 만들기 링크(/d/<ID>/copy)는 공개용이므로 허용하고, 그 밖의 문서·스크립트 ID만 잡는다
IDS="$(grep -rIoE '/d/1[A-Za-z0-9_-]{40,}(/[a-z]+)?|"scriptId": *"1[A-Za-z0-9_-]{40,}' "$OUT" | grep -v '/copy$' || true)"
if [ -n "$IDS" ]; then
  echo "$IDS"; echo "↑ 구글 시트·스크립트 ID입니다(사본 만들기 /copy 링크가 아님)."; BAD=1
fi
[ "$BAD" = 0 ] && echo "공개용 사본을 만들었습니다: $OUT ($(find "$OUT" -type f | wc -l)개 파일)" || { echo "점검을 통과하지 못했습니다. 위 파일을 확인하세요."; exit 1; }
