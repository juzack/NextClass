# 배포 관리 안내 (관리자용)

공개 저장소 https://github.com/juzack/NextClass 의 README와 안내 페이지 https://juzack.github.io/NextClass/ 에 있는 <b>사본 만들기 링크</b>로 배포합니다. 구글 시트의 `/copy` 링크로 사본을 만들면 시트에 붙은 Apps Script도 함께 복사됩니다. 따라서 배포할 것은 <b>학생 정보가 없는 템플릿 시트 하나</b>와 그 링크입니다.

```
개발 시트(실제 작업용, 비공개) ── deploy/ 로 clasp push
템플릿 시트(배포용, 빈 시트)    ── dist/apps-script/ 로 clasp push ── /copy 링크 → README
```

개발 시트를 그대로 공유하지 마세요. 학생 정보나 작업 기록이 사본에 함께 복사됩니다.

## 0. 공개 저장소 구성 (처음 한 번)

> 2026-12-12에 `juzack/NextClass`로 만들어 v1.0.0을 올렸습니다. 이후 버전은 3절의 `bash dist/publish.sh <버전>` 한 줄로 올립니다. 아래는 저장소를 새로 만들 때의 기록입니다.

이 작업 저장소를 그대로 GitHub에 올리지 않습니다. 개발 기록에 시트 바로가기(`.gsheet`: 문서 ID·계정 이메일), clasp 설정(스크립트 ID), 분석 자료가 남아 있기 때문입니다. 대신 <b>공개용 저장소를 따로 만들고, 커밋된 현재 내용만 깨끗하게 옮깁니다.</b>

```
작업 저장소 (이 폴더, 비공개)  ── bash dist/export-public.sh ──▶  공개 저장소 폴더 ── git push ──▶ GitHub (public)
  work/ dist/ analysis/ ...                                         work/ dist/ .github/ README CHANGELOG
```

1. GitHub에서 <b>새 저장소</b>를 만듭니다(예: `NextClass`, Public, README·.gitignore·라이선스 추가 안 함).
2. 커밋 이메일이 공개되지 않게 GitHub <b>Settings → Emails → Keep my email addresses private</b>를 켜고, 표시된 `…@users.noreply.github.com` 주소를 씁니다.
3. 공개용 사본을 만들고 올립니다.
   ```bash
   bash dist/build.sh                               # 테스트 + 배포본 갱신 (그다음 커밋)
   bash dist/export-public.sh ../NextClass-public   # 공개 경로만, 민감 정보 점검 포함
   cd ../NextClass-public
   git init -b main
   git config user.email "<id>+<name>@users.noreply.github.com"
   git add . && git commit -m "NextClass v1.0.0"
   git remote add origin https://github.com/<계정>/NextClass.git
   git push -u origin main
   git tag v1.0.0 && git push origin v1.0.0
   ```
4. 저장소 <b>Settings → Pages → Source: GitHub Actions</b>. `dist/guide/`가 `https://<계정>.github.io/NextClass/`로 열립니다(`.github/workflows/pages.yml`). README의 안내 페이지 링크를 이 주소로 바꿉니다.
5. <b>Releases → Draft a new release</b>에서 `v1.0.0` 태그를 고르고 CHANGELOG의 해당 절을 붙여넣습니다.
6. 저장소 오른쪽 About에 설명·안내 페이지 주소를 넣고, Issues를 켜 두면 다른 학교의 문의·제안을 받을 수 있습니다.

라이선스: 다른 사람이 고쳐 쓰는 것을 허용하려면 `LICENSE` 파일(예: MIT)을 작업 저장소에 추가·커밋한 뒤 내보내세요. 없으면 "보기·사본 사용만" 가능한 것으로 받아들여집니다.

## 1. 템플릿 시트 만들기 (처음 한 번)

1. 새 구글 시트를 만들고 이름을 `NextClass`로 정합니다(사본 이름은 "NextClass의 사본"이 됩니다). Apps Script 프로젝트 이름도 `NextClass`로 바꿉니다(권한 승인 창에 이 이름이 보입니다).
2. <b>확장 프로그램 → Apps Script</b>를 열고 <b>프로젝트 설정</b>에서 <b>스크립트 ID</b>를 복사합니다.
3. `dist/apps-script/.clasp.json.example`을 `dist/apps-script/.clasp.json`으로 복사하고 `scriptId`를 붙여넣습니다. 이 파일은 git에 올라가지 않습니다.
4. 코드를 올립니다.
   ```bash
   bash dist/build.sh          # 테스트 후 work/ → dist/apps-script/ 복사
   cd dist/apps-script && clasp push -f
   ```
   clasp를 쓰지 않으면 README.md의 "직접 설치하기" 순서대로 붙여넣어도 됩니다.
5. 시트를 새로고침하고 <b>[반편성] → ① 초기 설정</b>을 실행해 탭을 만들어 둡니다. 가상 데이터는 넣지 않습니다.
6. 점검: [학생명단]이 비어 있는지, [설정]이 기본값인지, 다른 탭이나 숨긴 탭에 남은 자료가 없는지 확인합니다.

## 2. 공유하고 링크 만들기

1. 템플릿 시트에서 <b>공유 → 일반 액세스 → 링크가 있는 모든 사용자 → 뷰어</b>로 바꿉니다.
   - 학교 계정(Workspace)은 외부 공유가 막혀 있을 수 있습니다. 다른 학교에도 배포하려면 개인 계정으로 템플릿을 만드세요.
2. 주소창의 시트 주소에서 `/edit…` 부분을 `/copy`로 바꿉니다.
   ```
   https://docs.google.com/spreadsheets/d/<시트ID>/edit#gid=0
   → https://docs.google.com/spreadsheets/d/<시트ID>/copy
   ```
3. `README.md`와 `dist/guide/index.html`의 사본 만들기 링크를 `<시트ID>`로 바꿉니다.
4. 로그인하지 않은 창(시크릿 창)에서 링크를 열어 사본 만들기 → 메뉴 표시 → ① 초기 설정 → 가상 데이터 → 자동 배정까지 해 봅니다.

## 3. 코드 갱신 (새 버전 배포)

1. `work/`에서 수정하고 테스트합니다: `cd work && node --test tests/`
2. `bash dist/build.sh`로 배포본을 갱신합니다(테스트가 실패하면 복사하지 않음).
3. `cd dist/apps-script && clasp push -f`로 템플릿 시트에 올립니다.
4. 템플릿 시트에서 <b>① 초기 설정</b>을 한 번 실행해 [사용안내]·[설정] 서식을 새 버전으로 맞춥니다.
5. `CHANGELOG.md` 맨 위에 새 버전 절(예: `## v1.1.0`)을 쓰고 작업 저장소에 커밋합니다.
6. 공개 저장소에 올립니다. 임시 폴더에 받아 내용을 바꾸고 커밋·태그·Release까지 한 번에 합니다(공개용 폴더를 남겨 둘 필요 없음).
   ```bash
   bash dist/publish.sh 1.1.0
   ```
   Release 설명에 CHANGELOG의 절을 붙여넣습니다. 새 파일이 생긴 버전이면 "Apps Script에 ○○ 파일을 추가하세요"를 꼭 적습니다.

버전 번호: 기능 추가·화면 변화는 둘째 자리(v1.1.0), 오류 수정만이면 셋째 자리(v1.0.1), 설정 탭 구조가 크게 바뀌어 예전 시트와 맞지 않으면 첫째 자리(v2.0.0).

이미 사본을 만든 사용자의 시트는 바뀌지 않습니다. 링크는 그대로이므로 README를 고칠 필요는 없습니다.

## 4. 배포 전 점검표

- [ ] `node --test tests/` 전부 통과
- [ ] `dist/apps-script/`가 `work/`와 같음 (`bash dist/build.sh` 실행)
- [ ] 템플릿 시트에 학생 정보 없음
- [ ] 시크릿 창에서 사본 만들기 → 권한 승인 → 자동 배정 확인
- [ ] README의 사본 링크가 `/copy`로 끝남
- [ ] 저장소에 `.gsheet`, `.clasprc.json`, `.clasp.json`이 올라가지 않음 (`export-public.sh`가 점검)
- [ ] CHANGELOG에 새 버전 절, README·guide에 바뀐 메뉴·화면 반영
- [ ] 공개 저장소 커밋 이메일이 noreply 주소
