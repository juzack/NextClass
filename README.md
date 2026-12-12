# NextClass

진급 반편성 도우미. 구글 시트와 Apps Script로 만든 진급 반편성 도구입니다.

- **사용자**: [dist/README.md](dist/README.md)에서 사본 만들기 링크와 사용법을 보세요. 소개 페이지: https://juzack.github.io/NextClass/
- **관리자(배포)**: [dist/RELEASE.md](dist/RELEASE.md)  (GitHub 공개 저장소는 `bash dist/export-public.sh`로 만든 깨끗한 사본을 올립니다)
- **변경 내역**: [CHANGELOG.md](CHANGELOG.md)
- **다른 학교 소개 글**: [dist/docs/소개_안내문.md](dist/docs/소개_안내문.md)

## 폴더 구성

| 경로 | 내용 |
|---|---|
| `work/` | Apps Script 원본(개발용)과 테스트 |
| `work/CONTRACT.md` | 모듈 구조와 함수 계약 |
| `work/tests/` | Node 테스트 (`cd work && node --test tests/`) |
| `dist/` | 배포용: 사용자 README, 문서, `apps-script/` 배포본, 배포 안내 |
| `deploy/` | 개발 시트에 clasp push 하는 로컬 폴더 (git 제외) |
| `.github/workflows/` | 테스트, 안내 페이지(GitHub Pages) 배포 |
| `analysis/`, `bench/`, `versions/` | 개발 기록·실험 (공개 저장소에 넣지 않음) |

## 개발 흐름

```bash
cd work && node --test tests/                 # 테스트
cp work/*.js work/*.html work/appsscript.json deploy/ && (cd deploy && clasp push -f)   # 개발 시트에 반영
bash dist/build.sh                            # 배포본 갱신 (dist/RELEASE.md 참고)
```

## 라이선스

[MIT](LICENSE)
