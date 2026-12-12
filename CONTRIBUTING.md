# 개발·기여 안내

NextClass는 구글 시트에 붙는 Apps Script 프로그램입니다. 실행 환경은 구글 시트이고, 계산 부분은 Node 테스트로 검증합니다.

## 폴더 구성

| 경로 | 내용 |
|---|---|
| `work/` | Apps Script 원본. `Core.js`(배정 계산, 시트 접근 없음), `Sheets.js`(시트·메뉴·화면), `Import.js`(통지표), `Relations.js`(관계 편집), `Adjust.js`(배정 조정 창), `*.html`(창·사이드바) |
| `work/CONTRACT.md` | 모듈 구조, 함수 계약, 변경 이력 |
| `work/tests/` | Node 테스트 |
| `dist/apps-script/` | 배포본 (`work/`에서 `bash dist/build.sh`로 복사) |
| `dist/guide/` | 안내 페이지 (GitHub Pages로 공개) |
| `dist/docs/` | 문서, 소개 안내문, README 그림 |
| `dist/RELEASE.md` | 템플릿 시트와 GitHub 배포 절차 |
| `.github/workflows/` | 테스트, 안내 페이지 배포 |

## 테스트

```bash
cd work && node --test tests/
```

Node 18 이상이 필요합니다. 테스트는 구글 서비스(SpreadsheetApp 등)를 흉내 낸 가짜 객체로 돌아갑니다. push와 Pull Request마다 GitHub Actions에서도 실행됩니다.

## 내 시트에서 시험하기

1. 사본 만들기로 내 시트를 만들거나, 새 시트에 [README의 직접 설치하기](README.md#직접-설치하기-사본-링크를-쓸-수-없을-때)대로 붙여넣습니다.
2. [clasp](https://github.com/google/clasp)를 쓰면 `work/` 파일을 바로 올릴 수 있습니다: `.clasp.json`에 그 시트의 스크립트 ID를 넣고 `clasp push -f`.
3. 가상 데이터(연습 메뉴)로 시험하고, 실제 학생 정보가 담긴 시트는 이슈나 PR에 올리지 마세요.

## 고칠 때

- `work/`를 고치고 테스트를 추가합니다. `dist/apps-script/`는 직접 고치지 않습니다.
- 메뉴·화면이 바뀌면 `README.md`, `dist/guide/index.html`, 시트 안 [사용안내] 탭 문구(`Sheets.js`)를 함께 맞춥니다.
- 바뀐 점은 `CHANGELOG.md`에 적습니다.
