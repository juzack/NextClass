'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var Core = require('../Core.js');

// Import.js uses the Apps Script global RB; install it before requiring the module.
global.RB = require('../Core.js').RB;
var Import = require('../Import.js');

test('rbReadXlsxSheets reads shared strings, inline strings, strips rPh and parses numbers', function () {
  var files = {
    'xl/workbook.xml': '<workbook xmlns:r="rel"><sheets><sheet name="학생명단" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/sharedStrings.xml': '<sst><si><t>공유 문자열</t></si><si><r><t>홍</t></r><rPh sb="0" eb="1"><t>phonetic 잔여</t></rPh><r><t>길동</t></r></si></sst>',
    'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="1">' +
      '<c r="A1" t="s"><v>0</v></c>' +
      '<c r="B1" t="s"><v>1</v></c>' +
      '<c r="C1" t="inlineStr"><is><t>직접 입력</t></is></c>' +
      '<c r="D1"><v>93.5</v></c>' +
      '<c r="E1" t="b"><v>1</v></c>' +
      '</row></sheetData></worksheet>'
  };
  var sheets = Import.rbReadXlsxSheets(files, ['학생명단']);
  assert.equal(sheets['학생명단'].A1, '공유 문자열');
  assert.equal(sheets['학생명단'].B1, '홍길동');
  assert.equal(sheets['학생명단'].C1, '직접 입력');
  assert.equal(sheets['학생명단'].D1, 93.5);
  assert.equal(sheets['학생명단'].E1, true);
});

test('rbReportRecords prefers J8, excludes transfer rows and preserves null scores/averages', function () {
  var sheets = {
    '기본정보': { J8: 4 },
    '학생명단': {
      A3: 7, B3: '홍길동', C3: 95, D3: '상', E3: 85, F3: '중', G3: null, H3: '결시',
      A4: 8, B4: '전출', C4: 100, E4: 100,
      A5: 9, B5: '결시학생', D5: '결시', F5: '결시', H5: '결시'
    }
  };
  var result = Import.rbReportRecords(sheets, '9반_통지표.xlsx');
  assert.equal(result.cls, 4, 'J8 overrides the filename class');
  assert.equal(result.recs.length, 2, '전출 row is excluded');
  assert.equal(result.recs[0].no, 7);
  assert.equal(result.recs[0].scores['국어'], 95);
  assert.equal(result.recs[0].scores['영어'], null);
  assert.equal(result.recs[0].avg, 90);
  assert.equal(result.recs[1].name, '결시학생');
  assert.equal(result.recs[1].avg, null);
  assert.equal(result.recs[1].scores['국어'], null);
});

test('rbReportRecords infers class from filename and uses row number when student number is absent', function () {
  var result = Import.rbReportRecords({
    '학생명단': { B3: '학생', C3: 80, E3: 70, G3: 90 }
  }, '7반_통지표.xlsx');
  assert.equal(result.cls, 7);
  assert.equal(result.recs.length, 1);
  assert.equal(result.recs[0].no, 1);
  assert.equal(result.recs[0].avg, 80);
});

test('rbRankLevels gives ties the same rank and applies upper/lower percentage cutoffs', function () {
  var recs = [
    { name: '상1', avg: 100 }, { name: '상2', avg: 100 },
    { name: '중1', avg: 90 }, { name: '중2', avg: 80 },
    { name: '중3', avg: 70 }, { name: '중4', avg: 60 },
    { name: '중5', avg: 50 }, { name: '중6', avg: 40 },
    { name: '하1', avg: 30 }, { name: '하2', avg: 20 },
    { name: '결시', avg: null }
  ];
  Import.rbRankLevels(recs, 20, 20);
  assert.equal(recs[0].pct, recs[1].pct);
  assert.equal(recs[0].level, '상');
  assert.equal(recs[1].level, '상');
  assert.equal(recs[2].level, '중');
  assert.equal(recs[8].level, '하');
  assert.equal(recs[9].level, '하');
  assert.equal(recs[10].pct, undefined);
  assert.equal(recs[10].level, undefined);
  assert.equal(recs.filter(function (r) { return r.level === '상'; }).length, 2);
  assert.equal(recs.filter(function (r) { return r.level === '하'; }).length, 2);
});

test('rbFolderId_ accepts folder URLs, query IDs and raw IDs, rejects unrelated text', function () {
  var id = 'abcDEF_1234567890-xyz';
  assert.equal(Import.rbFolderId_('https://drive.google.com/drive/folders/' + id), id);
  assert.equal(Import.rbFolderId_('https://example.test/open?id=' + id), id);
  assert.equal(Import.rbFolderId_(id), id);
  assert.equal(Import.rbFolderId_('not a folder URL'), null);
});

test('rbRawRowsToRecs_ restores saved rows and rbMergeReportBatches_ replaces only re-read classes', function () {
  var Import = require('../Import.js');
  var rows = [
    [1, 1, '가', 90, 'A', 80, 'B', '', '', 85, 50, '중', '1반.xlsx'],
    [2, 1, '나', 70, 'C', 60, 'D', 50, 'E', 60, 100, '하', '2반.xlsx'],
    ['', '', '', '', '', '', '', '', '', '', '', '', ''],
    ['가져오기 기록', '', '']
  ];
  var old = Import.rbRawRowsToRecs_(rows);
  assert.equal(old.length, 2);
  assert.equal(old[0].scores['영어'], null);
  assert.equal(old[0].avg, 85);
  assert.equal(old[1].levels['영어'], 'E');
  var fresh = [{ cls: 2, no: 1, name: '나', scores: {}, levels: {}, avg: 75, file: '2반_새.xlsx' }, { cls: 3, no: 1, name: '다', scores: {}, levels: {}, avg: 50, file: '3반.xlsx' }];
  var m = Import.rbMergeReportBatches_(old, fresh, ['2', '3']);
  assert.deepEqual(m.recs.map(function (r) { return r.cls + ':' + r.file; }), ['1:1반.xlsx', '2:2반_새.xlsx', '3:3반.xlsx']);
  assert.deepEqual(m.keptClasses, [1]);
});

test('rbReportCapacity_ expands curK and rowsPerClass up to limits without shrinking or handling non-numeric classes', function () {
  var recs = [
    { cls: 7, no: 32, name: '가상학생1' },
    { cls: 2, no: 15, name: '가상학생2' }
  ];
  var res = Import.rbReportCapacity_(recs, { curK: 6, rowsPerClass: 30, k: 6 });
  assert.equal(res.curK, 7);
  assert.equal(res.rowsPerClass, 32);
  assert.equal(res.changed.length, 2);
  assert.deepEqual(res.changed[0], { key: '현재 학년 반 수', label: '현재 학년 반 수', from: 6, to: 7 });
  assert.deepEqual(res.changed[1], { key: '명단 칸 수(반당)', label: '명단 칸 수', from: 30, to: 32 });

  // 설정값을 줄이지 않는다
  var noShrink = Import.rbReportCapacity_([{ cls: 3, no: 20 }], { curK: 6, rowsPerClass: 30 });
  assert.equal(noShrink.curK, 6);
  assert.equal(noShrink.rowsPerClass, 30);
  assert.equal(noShrink.changed.length, 0);

  // 상한(반 수 30, 칸 수 60)을 넘거나 숫자가 아닌 반 번호("사랑반")는 늘리지 않는다
  var overLimit = Import.rbReportCapacity_([
    { cls: 31, no: 61 },
    { cls: '사랑반', no: 40 },
    { cls: 5, no: 65 }
  ], { curK: 6, rowsPerClass: 30 });
  assert.equal(overLimit.curK, 6);
  assert.equal(overLimit.rowsPerClass, 30);
  assert.equal(overLimit.changed.length, 0);

  // 상한 초과 기록과 정상 확장 기록이 섞여 있으면 정상 범위까지만 확장한다
  var mixed = Import.rbReportCapacity_([
    { cls: 31, no: 61 },
    { cls: 8, no: 35 }
  ], { curK: 6, rowsPerClass: 30 });
  assert.equal(mixed.curK, 8);
  assert.equal(mixed.rowsPerClass, 35);
  assert.equal(mixed.changed.length, 2);
});

test('rbMissingInReports_ flags named roster students missing from included classes without touching other classes', function () {
  var rosterRows = [
    [1, 1, '가상일'],
    [1, 2, '가상이'],
    [1, 3, ''],
    [2, 1, '가상삼'],
    ['사랑반', 1, '가상사']
  ];
  var recs = [
    { cls: 1, no: 1, name: '가상일' }
  ];
  var issues = Import.rbMissingInReports_(rosterRows, { cur: 0, no: 1, name: 2 }, recs);
  assert.deepEqual(issues, [
    ['통지표에 없음', '1-02 가상이', '전학 등 확인']
  ]);
  // 원본 명단은 건드리지 않는다
  assert.equal(rosterRows[1][2], '가상이');
  assert.equal(rosterRows[3][2], '가상삼');
});

test('rbCountMissingGender_ counts rows with non-empty name and empty gender across the whole roster', function () {
  var rows = [
    ['가상일', ''],
    ['가상이', '남'],
    ['가상삼', '  '],
    ['', ''],
    ['가상사', '여']
  ];
  assert.equal(Import.rbCountMissingGender_(rows, 0, 1), 2);
  assert.equal(Import.rbCountMissingGender_([['가상일', '남']], 0, 1), 0);
});

test('rbMatchReportToRoster_ handles (가) prefilled, (나) mixed, (다) empty rosters flexibly', function () {
  // (가) 1반은 교사가 미리 입력 (띄어쓰기 차이 포함), (다) 2반은 빈 명단 → (나) 반마다 섞여도 동작
  var roster = [
    [1, 1, '가상 하나'],
    [1, 2, '가상둘'],
    [2, 1, ''],
    [2, 2, '']
  ];
  var recs = [
    { cls: 1, no: 1, name: '가상하나' },
    { cls: 1, no: 2, name: '가상둘' },
    { cls: 2, no: 1, name: '가상셋' },
    { cls: 2, no: 2, name: '가상넷' }
  ];
  var res = Import.rbMatchReportToRoster_(recs, roster);
  assert.equal(res.issues.length, 0);
  assert.deepEqual(res.matches.map(function (m) { return [m.rec.name, m.rowIndex, m.how]; }), [
    ['가상하나', 0, 'exact'],
    ['가상둘', 1, 'exact'],
    ['가상셋', 2, 'filled'],
    ['가상넷', 3, 'filled']
  ]);
});

test('rbMatchReportToRoster_ matches shifted numbers without duplicating into empty slots and links to rbMissingInReports_', function () {
  var roster = [
    [1, 1, '가상하나'],
    [1, 2, '가상둘'],
    [1, 3, ''],
    [1, 4, '가상전출']
  ];
  // 통지표에서는 가상하나가 3번(빈 줄), 가상둘이 1번(다른 이름 줄)으로 번호가 어긋난 상황
  var recs = [
    { cls: 1, no: 1, name: '가상둘' },
    { cls: 1, no: 3, name: '가상하나' }
  ];
  var res = Import.rbMatchReportToRoster_(recs, roster);
  assert.deepEqual(res.matches.map(function (m) { return [m.rec.name, m.rowIndex, m.how]; }), [
    ['가상둘', 1, 'moved'],
    ['가상하나', 0, 'moved']
  ]);
  assert.deepEqual(res.issues, [
    ['번호 다름', '1-01 가상둘', '명단 2번 / 통지표 1번 → 명단 줄에 반영'],
    ['번호 다름', '1-03 가상하나', '명단 1번 / 통지표 3번 → 명단 줄에 반영']
  ]);

  // 실제로 반영된 명단 줄 기준으로 통지표에 없음 대조: 가상전출만 남고, 번호 다름으로 맞춘 학생은 제외
  var matchedIdx = res.matches.map(function (m) { return m.rowIndex; });
  var missing = Import.rbMissingInReports_(roster, { cur: 0, no: 1, name: 2 }, recs, matchedIdx);
  assert.deepEqual(missing, [
    ['통지표에 없음', '1-04 가상전출', '전학 등 확인']
  ]);
});

test('rbMatchReportToRoster_ skips duplicate names, prioritizes exact match on collision, and logs name mismatch', function () {
  var roster = [
    [1, 1, '가상동명'],
    [1, 2, '가상동명'],
    [1, 3, ''],
    [1, 4, '가상단독'],
    [1, 5, '가상기존']
  ];
  var recs = [
    // 1-01은 정확 일치 → 매칭됨
    { cls: 1, no: 1, name: '가상동명' },
    // 1-03은 빈 줄이지만 같은 반에 '가상동명'이 2명 → 추측하지 않고 동명이인 확인
    { cls: 1, no: 3, name: '가상동명' },
    // 1-02에 '가상단독'이 먼저 나오고 1-04에 '가상단독' 정확 일치가 나중에 나와도, 정확 일치(1-04)가 우선하고 1-02는 매칭 충돌
    { cls: 1, no: 2, name: '가상단독' },
    { cls: 1, no: 4, name: '가상단독' },
    // 1-05는 다른 이름이고 같은 반에 '가상타인' 없음 → 이름 불일치
    { cls: 1, no: 5, name: '가상타인' }
  ];
  var res = Import.rbMatchReportToRoster_(recs, roster);
  assert.deepEqual(res.matches.map(function (m) { return [m.rec.cls + '-' + m.rec.no, m.rowIndex, m.how]; }), [
    ['1-1', 0, 'exact'],
    ['1-4', 3, 'exact']
  ]);
  assert.deepEqual(res.issues.map(function (it) { return [it[0], it[1]]; }), [
    ['동명이인 확인', '1-03 가상동명'],
    ['매칭 충돌', '1-02 가상단독'],
    ['이름 불일치', '1-05']
  ]);
});

test('rbNormalizeRec_ turns scores/avg lost in transport (undefined) back into null, and rbRankLevels skips them', function () {
  // google.script.run 전달 뒤: 결시 null이 빠져 undefined가 된 기록
  var absent = Import.rbNormalizeRec_({ cls: 1, no: 25, name: '가결시', scores: {}, levels: { '국어': '결시' } });
  assert.equal(absent.avg, null);
  assert.deepEqual(absent.scores, { '국어': null, '수학': null, '영어': null });
  assert.equal(absent.levels['국어'], '결시');
  var normal = Import.rbNormalizeRec_({ cls: 1, no: 1, name: '가학생', scores: { '국어': 90, '수학': 80 }, avg: 85 });
  assert.equal(normal.scores['국어'], 90);
  assert.equal(normal.scores['영어'], null);
  assert.equal(normal.avg, 85);

  var recs = [normal, { cls: 1, no: 2, name: '나', avg: 70 }, { cls: 1, no: 3, name: '다', avg: undefined }];
  Import.rbRankLevels(recs, 30, 30);
  assert.equal(recs[0].pct, 50);
  assert.equal(recs[2].pct, undefined, '평균이 없는 학생은 순위에 넣지 않는다');
  assert.equal(recs[2].level, undefined);
});

test('rbNameMismatches_ lists only slots whose roster name is not a real student of that class', function () {
  var cols = { cur: 0, no: 1, name: 2 };
  var roster = [
    [1, 1, '연습이름'],   // 통지표 1번 '권가' → 바꿀 대상
    [1, 2, '나학생'],     // 이름 같음 → 대상 아님
    [1, 3, '다학생'],     // 통지표 3번은 '라학생', 다학생은 통지표 4번(번호만 다름) → 대상 아님
    [1, 4, ''],           // 빈 줄 → 대상 아님(가져오기가 채움)
    [1, 5, '마연습'],     // 통지표 5번 '나학생'은 이미 명단 2번에 있음 → 대상 아님
    [2, 1, '연습둘']      // 2반은 통지표 없음 → 대상 아님
  ];
  var recs = [
    { cls: 1, no: 1, name: '권가' }, { cls: 1, no: 2, name: '나 학생' }, { cls: 1, no: 3, name: '라학생' },
    { cls: 1, no: 4, name: '다학생' }, { cls: 1, no: 5, name: '나학생' }
  ];
  var list = Import.rbNameMismatches_(recs, roster, cols);
  assert.deepEqual(list.map(function (x) { return [x.tag, x.oldName, x.newName, x.rowIndex]; }), [['1-01', '연습이름', '권가', 0]]);
});
