'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var fs = require('node:fs');
var path = require('node:path');
var vm = require('node:vm');
var Core = require('../Core.js');

function coordinates(args) {
  if (typeof args[0] === 'string') {
    var match = /^([A-Z]+)(\d+)$/.exec(args[0]);
    if (!match) throw new Error('지원하지 않는 범위: ' + args[0]);
    var col = 0;
    for (var i = 0; i < match[1].length; i++) col = col * 26 + match[1].charCodeAt(i) - 64;
    return { row: Number(match[2]), col: col, rows: 1, cols: 1 };
  }
  return { row: args[0], col: args[1], rows: args[2] || 1, cols: args[3] || 1 };
}

function Sheet(name, rows) {
  this.name = name;
  this.rows = rows || [];
}
Sheet.prototype.getLastRow = function () { return this.rows.length; };
Sheet.prototype.getLastColumn = function () {
  return this.rows.reduce(function (max, row) { return Math.max(max, row.length); }, 0);
};
Sheet.prototype.getRange = function () { return new Range(this, coordinates(arguments)); };
Sheet.prototype.clear = function () { this.rows = []; return this; };
Sheet.prototype.setFrozenRows = function () { return this; };
Sheet.prototype.cell = function (row, col) {
  return this.rows[row - 1] && this.rows[row - 1][col - 1] !== undefined ? this.rows[row - 1][col - 1] : '';
};
Sheet.prototype.setCell = function (row, col, value) {
  while (this.rows.length < row) this.rows.push([]);
  while (this.rows[row - 1].length < col) this.rows[row - 1].push('');
  this.rows[row - 1][col - 1] = value;
};

function Range(sheet, area) { this.sheet = sheet; this.area = area; }
Range.prototype.getValues = function () {
  var rows = [];
  for (var r = 0; r < this.area.rows; r++) {
    var row = [];
    for (var c = 0; c < this.area.cols; c++) row.push(this.sheet.cell(this.area.row + r, this.area.col + c));
    rows.push(row);
  }
  return rows;
};
Range.prototype.setValue = function (value) {
  this.sheet.setCell(this.area.row, this.area.col, value);
  return this;
};
Range.prototype.setValues = function (values) {
  assert.equal(values.length, this.area.rows);
  for (var r = 0; r < values.length; r++) {
    assert.equal(values[r].length, this.area.cols);
    for (var c = 0; c < values[r].length; c++) this.sheet.setCell(this.area.row + r, this.area.col + c, values[r][c]);
  }
  return this;
};
Range.prototype.setFontWeight = function () { return this; };
Range.prototype.setBackground = function () { return this; };

function workbook(cls, name, score) {
  var files = {
    'xl/workbook.xml': '<workbook xmlns:r="rel"><sheets><sheet name="학생명단" r:id="rId1"/><sheet name="기본정보" r:id="rId2"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="3"><c r="A3"><v>1</v></c><c r="B3" t="inlineStr"><is><t>' + name + '</t></is></c><c r="C3"><v>' + score + '</v></c></row></sheetData></worksheet>',
    'xl/worksheets/sheet2.xml': '<worksheet><sheetData><row r="8"><c r="J8"><v>' + cls + '</v></c></row></sheetData></worksheet>'
  };
  return Buffer.from(JSON.stringify(files), 'utf8').toString('base64');
}

function fixture() {
  var headers = Core.RB.HEADERS.slice();
  function rosterRow(cls, name) {
    var row = headers.map(function () { return ''; });
    row[headers.indexOf('현재반')] = cls;
    row[headers.indexOf('번호')] = 1;
    row[headers.indexOf('이름')] = name;
    return row;
  }
  var sheets = {
    '학생명단': new Sheet('학생명단', [headers, rosterRow(1, '첫학생'), rosterRow(2, '둘째학생')]),
    '설정': new Sheet('설정', [['설정', '값']])
  };
  var calls = { decoded: 0, blobs: 0, unzip: 0, locks: 0, releases: 0, backups: 0, refreshes: 0, flushes: 0 };
  var ss = {
    getSheetByName: function (name) { return sheets[name] || null; },
    insertSheet: function (name) { sheets[name] = new Sheet(name); return sheets[name]; },
    getSpreadsheetTimeZone: function () { return 'Asia/Seoul'; }
  };
  var sandbox = {
    RB: Core.RB,
    SpreadsheetApp: { getActive: function () { return ss; }, flush: function () { calls.flushes++; } },
    LockService: { getDocumentLock: function () { return {
      waitLock: function () { calls.locks++; },
      releaseLock: function () { calls.releases++; }
    }; } },
    Utilities: {
      base64Decode: function (text) { calls.decoded++; return Buffer.from(text, 'base64'); },
      newBlob: function (bytes, type, name) {
        calls.blobs++;
        return { bytes: bytes, type: type, name: name, setContentType: function (value) { this.type = value; return this; } };
      },
      unzip: function (blob) {
        calls.unzip++;
        assert.equal(blob.type, 'application/zip');
        var files = JSON.parse(blob.bytes.toString('utf8'));
        return Object.keys(files).map(function (name) { return {
          getName: function () { return name; },
          getDataAsString: function () { return files[name]; }
        }; });
      },
      formatDate: function () { return '2026-12-12 09:00'; }
    },
    rbReadSettings_: function () { return { topPct: 20, lowPct: 20 }; },
    rbEnsureSettingRows_: function () {},
    rbEnsureRosterHeaders_: function () {},
    rbApplyRosterValidation_: function () {},
    rbHeaderMap_: function (sheet) {
      var map = {};
      sheet.rows[0].forEach(function (name, i) { map[name] = i + 1; });
      return map;
    },
    rbBackupAssignments_: function () { calls.backups++; },
    rbEnsureSheet_: function (spreadsheet, name) { return spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name); },
    rbRefreshAll: function () { calls.refreshes++; }
  };
  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Import.js'), 'utf8'), sandbox, { filename: 'Import.js' });
  return { sandbox: sandbox, sheets: sheets, calls: calls };
}

test('uploaded reports skip duplicate classes, log failed files, and apply only the first class file', function () {
  var f = fixture();
  var parse = f.sandbox.rbParseUploadedReport;
  var first = parse('1반.xlsx', workbook(1, '첫학생', 91));
  var duplicate = parse('중복1반.xlsm', workbook(1, '첫학생', 12));
  var second = parse('2반.xlsx', workbook(2, '둘째학생', 84));
  var broken = parse('고장.xlsx', Buffer.from('invalid zip mock').toString('base64'));
  assert.equal(first.ok, true);
  assert.equal(duplicate.ok, true);
  assert.equal(second.ok, true);
  assert.equal(broken.ok, false);

  var result = f.sandbox.rbFinishUploadedReports([first, duplicate, broken, second]);
  assert.equal(result.ok, true);
  assert.match(result.msg, /읽은 반: 1, 2/);
  var scoreCol = Core.RB.HEADERS.indexOf('국어') + 1;
  assert.equal(f.sheets['학생명단'].cell(2, scoreCol), 91);
  assert.equal(f.sheets['학생명단'].cell(3, scoreCol), 84);
  var raw = f.sheets['통지표원자료'];
  assert.equal(raw.cell(4, 13), '1반.xlsx');
  assert.equal(raw.cell(5, 13), '2반.xlsx');
  var log = raw.rows.filter(function (row) { return row[0] === '중복 파일' || row[0] === '읽기 실패'; });
  assert.equal(log.length, 2);
  assert.equal(log[0][1], '중복1반.xlsm');
  assert.match(log[0][2], /1반\.xlsx/);
  assert.equal(log[1][1], '고장.xlsx');
  assert.match(log[1][2], /읽기 실패/);
  assert.equal(f.calls.decoded, 4);
  assert.equal(f.calls.blobs, 4);
  assert.equal(f.calls.unzip, 4);
  assert.equal(f.calls.locks, 1);
  assert.equal(f.calls.releases, 1);
  assert.equal(f.calls.backups, 1);
  assert.equal(f.calls.refreshes, 1);
  assert.equal(f.calls.flushes, 1);
});

test('all failed uploads return ok:false and preserve the failure details without applying reports', function () {
  var f = fixture();
  var first = f.sandbox.rbParseUploadedReport('손상.xlsx', Buffer.from('broken').toString('base64'));
  var second = f.sandbox.rbParseUploadedReport('없는반.xlsm', workbook(0, '학생', 80));
  assert.equal(first.ok, false);
  assert.equal(second.ok, false);
  var result = f.sandbox.rbFinishUploadedReports([first, second]);
  assert.equal(result.ok, false);
  assert.match(result.msg, /손상\.xlsx/);
  assert.match(result.msg, /없는반\.xlsm/);
  assert.match(result.msg, /읽기 실패/);
  assert.equal(f.sheets['통지표원자료'], undefined);
  assert.equal(f.calls.locks, 0);
  assert.equal(f.calls.backups, 0);
  assert.equal(f.calls.refreshes, 0);
});

test('rbParseUploadedReport rejects non-xlsx/xlsm extensions before decoding', function () {
  var f = fixture();
  ['학생.csv', '1반.xlsx.txt', '통지표', '1반.xls'].forEach(function (name) {
    var result = f.sandbox.rbParseUploadedReport(name, workbook(1, '첫학생', 91));
    assert.equal(result.ok, false, name);
    assert.equal(result.name, name);
    assert.match(result.msg, /xlsx\/\.xlsm/);
  });
  assert.equal(f.calls.decoded, 0);
  assert.equal(f.calls.blobs, 0);
  assert.equal(f.calls.unzip, 0);
});

test('uploading some classes first and the rest later merges both batches and re-ranks the whole grade', function () {
  var f = fixture();
  var levelCol = Core.RB.HEADERS.indexOf('학업성취') + 1;
  var scoreCol = Core.RB.HEADERS.indexOf('국어') + 1;
  var first = f.sandbox.rbFinishUploadedReports([f.sandbox.rbParseUploadedReport('1반.xlsx', workbook(1, '첫학생', 91))]);
  assert.equal(first.ok, true);
  assert.match(first.msg, /지금까지 가져온 반: 1 \(1명\)/);
  assert.equal(f.sheets['학생명단'].cell(2, levelCol), '하', '한 반뿐이면 그 반 안에서만 순위');

  var second = f.sandbox.rbFinishUploadedReports([f.sandbox.rbParseUploadedReport('2반.xlsx', workbook(2, '둘째학생', 84))]);
  assert.equal(second.ok, true);
  assert.match(second.msg, /이번에 읽은 반: 2 \(1명\)/);
  assert.match(second.msg, /지금까지 가져온 반: 1, 2 \(2명\)/);
  var raw = f.sheets['통지표원자료'];
  assert.equal(raw.cell(4, 1), 1);
  assert.equal(raw.cell(4, 13), '1반.xlsx', '앞서 올린 1반 원자료 유지');
  assert.equal(raw.cell(5, 1), 2);
  assert.equal(f.sheets['학생명단'].cell(2, scoreCol), 91);
  assert.equal(f.sheets['학생명단'].cell(2, levelCol), '중', '2반이 합쳐져 학년 전체 순위로 다시 계산');
  assert.equal(f.sheets['학생명단'].cell(3, levelCol), '하');
  assert.ok(raw.rows.some(function (row) { return row[0] === '이전 자료 포함' && row[1] === '1반'; }));

  // 같은 반을 다시 올리면 그 반만 새 자료로 바뀐다
  var again = f.sandbox.rbFinishUploadedReports([f.sandbox.rbParseUploadedReport('1반_수정.xlsx', workbook(1, '첫학생', 70))]);
  assert.equal(again.ok, true);
  assert.equal(f.sheets['통지표원자료'].cell(4, 13), '1반_수정.xlsx');
  assert.equal(f.sheets['통지표원자료'].cell(5, 13), '2반.xlsx');
  assert.equal(f.sheets['학생명단'].cell(2, scoreCol), 70);
});

test('a workbook without the [학생명단] sheet is rejected as not the 친절한 통지표 format', function () {
  var f = fixture();
  var files = JSON.parse(Buffer.from(workbook(1, '첫학생', 91), 'base64').toString('utf8'));
  files['xl/workbook.xml'] = files['xl/workbook.xml'].replace('name="학생명단"', 'name="성적"');
  var res = f.sandbox.rbParseUploadedReport('1반.xlsx', Buffer.from(JSON.stringify(files), 'utf8').toString('base64'));
  assert.equal(res.ok, false);
  assert.match(res.msg, /친절한 통지표/);
});

test('rbApplyReports_ auto-adjusts capacity, reports missing gender count, and logs students missing in reports', function () {
  var headers = Core.RB.HEADERS.slice();
  function rosterRow(cls, no, name, gender) {
    var row = headers.map(function () { return ''; });
    row[headers.indexOf('현재반')] = cls;
    row[headers.indexOf('번호')] = no;
    row[headers.indexOf('이름')] = name || '';
    row[headers.indexOf('성별')] = gender || '';
    return row;
  }
  var sheets = {
    '학생명단': new Sheet('학생명단', [
      headers,
      rosterRow(1, 1, '가상하나', '여'),
      rosterRow(1, 2, '가상전출', '남'),
      rosterRow(2, 1, '가상둘', '')
    ]),
    '설정': new Sheet('설정', [
      ['현재 학년 반 수', 2],
      ['새 학년 반 수', 2],
      ['명단 칸 수(반당)', 2]
    ])
  };
  var written = {};
  var expandedCalls = 0, validationCalls = 0;
  var cfg = { curK: 2, k: 2, rowsPerClass: 2, topPct: 30, lowPct: 30 };
  var ss = {
    getSheetByName: function (name) { return sheets[name] || null; },
    insertSheet: function (name) { sheets[name] = new Sheet(name); return sheets[name]; },
    getSpreadsheetTimeZone: function () { return 'Asia/Seoul'; }
  };
  var sandbox = {
    RB: Core.RB,
    SpreadsheetApp: { getActive: function () { return ss; }, flush: function () {} },
    Utilities: { formatDate: function () { return '2026-12-12 16:00'; } },
    rbReadSettings_: function () { return cfg; },
    rbWriteSetting_: function (spreadsheet, key, val) { written[key] = val; },
    rbEnsureRoster_: function (spreadsheet, nextCfg) {
      expandedCalls++;
      // 확장된 반·번호 줄 추가 시뮬레이션 (3반 1~3번)
      for (var n = 1; n <= nextCfg.rowsPerClass; n++) {
        sheets['학생명단'].rows.push(rosterRow(3, n, '', ''));
      }
    },
    rbApplyRosterValidation_: function () { validationCalls++; },
    rbHeaderMap_: function (sheet) {
      var map = {};
      sheet.rows[0].forEach(function (name, i) { map[name] = i + 1; });
      return map;
    },
    rbBackupAssignments_: function () {},
    rbEnsureSheet_: function (spreadsheet, name) { return spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name); },
    rbRefreshAll: function () {}
  };
  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Import.js'), 'utf8'), sandbox, { filename: 'Import.js' });

  var recs = [
    { cls: 1, no: 1, name: '가상하나', file: '1반.xlsx', scores: { '국어': 90, '수학': 80, '영어': 85 }, levels: { '국어': '상', '수학': '중', '영어': '상' }, avg: 85 },
    { cls: 3, no: 3, name: '가상셋', file: '3반.xlsx', scores: { '국어': 70, '수학': 75, '영어': 80 }, levels: { '국어': '중', '수학': '중', '영어': '중' }, avg: 75 }
  ];
  var msg = sandbox.rbApplyReports_(ss, recs, [['읽음', '1반.xlsx', '1반 1명'], ['읽음', '3반.xlsx', '3반 1명']], { 1: '1반.xlsx', 3: '3반.xlsx' });

  // 설정 자동 조정 확인 (새 학년 반 수는 건드리지 않음)
  assert.equal(written['현재 학년 반 수'], 3);
  assert.equal(written['명단 칸 수(반당)'], 3);
  assert.equal(written['새 학년 반 수'], undefined);
  assert.equal(expandedCalls, 1);
  assert.equal(validationCalls, 1);
  assert.match(msg, /설정 자동 조정: 현재 학년 반 수 2→3, 명단 칸 수 2→3/);

  // 성별 미입력 안내 (2반 가상둘 + 새로 채워진 3반 가상셋 = 2명)
  assert.match(msg, /성별 미입력 2명 → 학생명단에서 노란 칸을 채우세요/);

  // 통지표에 없는 학생 기록 (1반의 가상전출만 기록, 미포함 2반의 가상둘은 기록 안 됨)
  var raw = sheets['통지표원자료'];
  assert.ok(raw.rows.some(function (r) { return r[0] === '설정 자동 조정' && /현재 학년 반 수 2→3/.test(r[1]); }));
  var missingLogs = raw.rows.filter(function (r) { return r[0] === '통지표에 없음'; });
  assert.deepEqual(missingLogs, [['통지표에 없음', '1-02 가상전출', '전학 등 확인']]);
  // 명단의 가상전출은 건드리지 않음
  assert.equal(sheets['학생명단'].cell(3, headers.indexOf('이름') + 1), '가상전출');
  // 결과 안내문 요약 한 줄 확인
  assert.match(msg, /이름 새로 채움 1명, 기존 명단과 맞춤 1명\(번호 다름 0명\), 반영 못함 0명/);
});

test('rbApplyReports_ applies shifted-number match to existing roster row and reports summary counts', function () {
  var headers = Core.RB.HEADERS.slice();
  function rosterRow(cls, no, name, gender) {
    var row = headers.map(function () { return ''; });
    row[headers.indexOf('현재반')] = cls;
    row[headers.indexOf('번호')] = no;
    row[headers.indexOf('이름')] = name || '';
    row[headers.indexOf('성별')] = gender || '';
    return row;
  }
  var sheets = {
    '학생명단': new Sheet('학생명단', [
      headers,
      rosterRow(1, 1, '가상일번', '남'),
      rosterRow(1, 2, '가상이번', '여'),
      rosterRow(1, 3, '', ''),
      rosterRow(1, 4, '가상다름', '남')
    ]),
    '설정': new Sheet('설정', [
      ['현재 학년 반 수', 1],
      ['새 학년 반 수', 1],
      ['명단 칸 수(반당)', 4]
    ])
  };
  var cfg = { curK: 1, k: 1, rowsPerClass: 4, topPct: 30, lowPct: 30 };
  var ss = {
    getSheetByName: function (name) { return sheets[name] || null; },
    insertSheet: function (name) { sheets[name] = new Sheet(name); return sheets[name]; },
    getSpreadsheetTimeZone: function () { return 'Asia/Seoul'; }
  };
  var sandbox = {
    RB: Core.RB,
    SpreadsheetApp: { getActive: function () { return ss; }, flush: function () {} },
    Utilities: { formatDate: function () { return '2026-12-12 16:05'; } },
    rbReadSettings_: function () { return cfg; },
    rbApplyRosterValidation_: function () {},
    rbHeaderMap_: function (sheet) {
      var map = {};
      sheet.rows[0].forEach(function (name, i) { map[name] = i + 1; });
      return map;
    },
    rbBackupAssignments_: function () {},
    rbEnsureSheet_: function (spreadsheet, name) { return spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name); },
    rbRefreshAll: function () {}
  };
  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Import.js'), 'utf8'), sandbox, { filename: 'Import.js' });

  var recs = [
    { cls: 1, no: 1, name: '가상일번', file: '1반.xlsx', scores: { '국어': 95, '수학': 95, '영어': 95 }, levels: { '국어': '상', '수학': '상', '영어': '상' }, avg: 95 },
    { cls: 1, no: 5, name: '가상이번', file: '1반.xlsx', scores: { '국어': 80, '수학': 80, '영어': 80 }, levels: { '국어': '중', '수학': '중', '영어': '중' }, avg: 80 },
    { cls: 1, no: 3, name: '가상새로', file: '1반.xlsx', scores: { '국어': 70, '수학': 70, '영어': 70 }, levels: { '국어': '하', '수학': '하', '영어': '하' }, avg: 70 },
    { cls: 1, no: 4, name: '가상불일치', file: '1반.xlsx', scores: { '국어': 60, '수학': 60, '영어': 60 }, levels: { '국어': '하', '수학': '하', '영어': '하' }, avg: 60 }
  ];
  // 5번이 있으므로 자동 확장이 일어나지 않도록 rowsPerClass를 5로 둠
  cfg.rowsPerClass = 5;
  var msg = sandbox.rbApplyReports_(ss, recs, [['읽음', '1반.xlsx', '1반 4명']], { 1: '1반.xlsx' });

  // 번호 다름(1-05 가상이번 → 명단 2번 줄)이 기존 명단 줄에 점수 반영됨
  assert.equal(sheets['학생명단'].cell(3, headers.indexOf('국어') + 1), 80);
  // 빈 줄(3번)에 이름 새로 채움
  assert.equal(sheets['학생명단'].cell(4, headers.indexOf('이름') + 1), '가상새로');
  assert.match(msg, /이름 새로 채움 1명, 기존 명단과 맞춤 2명\(번호 다름 1명\), 반영 못함 1명/);

  var raw = sheets['통지표원자료'];
  assert.ok(raw.rows.some(function (r) { return r[0] === '번호 다름' && r[1] === '1-05 가상이번' && r[2] === '명단 2번 / 통지표 5번 → 명단 줄에 반영'; }));
  // 가상이번은 번호 다름으로 반영되었으므로 통지표에 없음에 나오지 않음
  assert.ok(!raw.rows.some(function (r) { return r[0] === '통지표에 없음' && /가상이번/.test(r[1]); }));
});

test('upload window flow: absent student lost in transport is not ranked, refresh is deferred then run separately', function () {
  var f = fixture();
  var parsed = f.sandbox.rbParseUploadedReport('1반.xlsx', workbook(1, '첫학생', 91));
  assert.equal(parsed.ok, true);
  // google.script.run을 거치면 null이 빠질 수 있다: 결시 학생을 undefined 값으로 흉내낸다
  var transported = JSON.parse(JSON.stringify(parsed));
  transported.recs.push({ cls: 1, no: 2, name: '결시학생', file: '1반.xlsx', scores: {}, levels: { '국어': '결시' } });
  var result = f.sandbox.rbFinishUploadedReports([transported], { deferRefresh: true });
  assert.equal(result.ok, true);
  assert.equal(result.refreshPending, true);
  assert.equal(f.calls.refreshes, 0, '반영 단계에서는 새로고침하지 않는다');
  // [통지표원자료]: 10 평균점수, 11 상위(%), 12 학업성취
  var rawRows = f.sheets['통지표원자료'].rows;
  var ranked = rawRows.filter(function (r) { return r[2] === '첫학생'; })[0];
  var absent = rawRows.filter(function (r) { return r[2] === '결시학생'; })[0];
  assert.equal(ranked[10], 100, '점수가 있는 학생만 순위에 들어간다(1명 중 1등)');
  assert.equal(absent[9], '');
  assert.equal(absent[10], '', '전 과목 결시 학생은 상위%가 없다');
  assert.equal(absent[11], '', '전 과목 결시 학생은 학업성취를 비운다');
  f.sandbox.rbRefreshAfterUpload();
  assert.equal(f.calls.refreshes, 1);
});
