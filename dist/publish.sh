#!/usr/bin/env bash
# 공개 GitHub 저장소에 새 버전을 올린다. 공개용 폴더를 따로 두지 않는다(매번 임시 폴더에 받아서 교체).
# 사용: bash dist/publish.sh 1.0.1
#   준비: 작업 저장소에 커밋 완료, CHANGELOG.md에 "## v1.0.1" 절, gh 로그인(gh auth login)
# 하는 일: 테스트·배포본 확인 → 공개 저장소 받기 → 내용 교체(export-public.sh) → 커밋 → 태그 → push → Release
set -euo pipefail

VER="${1:?사용: bash dist/publish.sh <버전, 예: 1.0.1>}"
VER="${VER#v}"; TAG="v$VER"
REPO="juzack/NextClass"
AUTHOR_NAME="juzack"
AUTHOR_EMAIL="65143629+juzack@users.noreply.github.com"   # GitHub 비공개 주소: 실제 메일이 기록에 남지 않게

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
cd "$ROOT"

GH="$(command -v gh || true)"
[ -z "$GH" ] && [ -x "/c/Program Files/GitHub CLI/gh.exe" ] && GH="/c/Program Files/GitHub CLI/gh.exe"
[ -n "$GH" ] || { echo "gh(GitHub CLI)를 찾을 수 없습니다."; exit 1; }
"$GH" auth status >/dev/null 2>&1 || { echo "gh 로그인이 필요합니다: gh auth login"; exit 1; }

# 1) 버전 절 확인
NOTES="$(awk -v t="## $TAG" 'index($0,t)==1{f=1;next} f&&/^## /{exit} f' CHANGELOG.md)"
[ -n "$(echo "$NOTES" | tr -d '[:space:]')" ] || { echo "CHANGELOG.md에 '## $TAG' 절이 없습니다."; exit 1; }
if "$GH" release view "$TAG" --repo "$REPO" >/dev/null 2>&1; then echo "$TAG 는 이미 올라가 있습니다."; exit 1; fi

# 2) 배포본이 최신인지 (build.sh가 테스트도 돌림)
bash dist/build.sh >/dev/null
if [ -n "$(git status --porcelain -- dist/apps-script)" ]; then
  echo "dist/apps-script가 work/와 달랐습니다. 갱신된 배포본을 커밋한 뒤 다시 실행하세요."; exit 1
fi

TMP="$(mktemp -d)"; trap 'rm -rf "$TMP"' EXIT
# 3) 공개용 사본 만들기 (민감 정보 점검 포함)
bash dist/export-public.sh "$TMP/export" >/dev/null
# 4) 공개 저장소 받아서 내용 교체
"$GH" repo clone "$REPO" "$TMP/repo" -- -q
cd "$TMP/repo"
git rm -rq --ignore-unmatch . >/dev/null
cp -r "$TMP/export/." .
git config user.name "$AUTHOR_NAME"; git config user.email "$AUTHOR_EMAIL"; git config core.autocrlf false
git add -A
if git diff --cached --quiet; then echo "공개 저장소와 달라진 것이 없습니다."; exit 1; fi
echo "바뀌는 파일:"; git diff --cached --stat | tail -n 15
git commit -q -m "NextClass $TAG"
git tag "$TAG"
git push -q origin HEAD:main "$TAG"
# 5) Release
{
  echo "**사본 만들기:** https://docs.google.com/spreadsheets/d/1nYnsg4j5DRVtyoqkfCe4c1dauG4gjwM8zRopIgnOUb0/copy"
  echo "**안내 페이지:** https://juzack.github.io/NextClass/"
  echo
  echo "쓰던 시트는 Apps Script 파일을 dist/apps-script/의 것으로 다시 붙여넣고 ① 초기 설정을 누르세요."
  echo
  echo "$NOTES"
} > "$TMP/notes.md"
"$GH" release create "$TAG" --repo "$REPO" --title "NextClass $TAG" --notes-file "$TMP/notes.md" >/dev/null
echo "올렸습니다: https://github.com/$REPO/releases/tag/$TAG"
echo "템플릿 시트는 따로: cd dist/apps-script && clasp push -f, 그다음 템플릿에서 ① 초기 설정"
