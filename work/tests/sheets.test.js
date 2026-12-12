'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var fs = require('node:fs');
var vm = require('node:vm');
var path = require('node:path');
var Core = require('../Core.js');

function rangeBounds(args) {
  if (typeof args[0] === 'string') {
    var colOf = function (letters) {
      var col = 0;
      for (var i = 0; i < letters.length; i++) col = col * 26 + letters.charCodeAt(i) - 64;
      return col;
    };
    var match = args[0].match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
    if (!match) throw new Error('Unsupported A1 range: ' + args[0]);
    var r1 = Number(match[2]), c1 = colOf(match[1]);
    var r2 = match[4] ? Number(match[4]) : r1;
    var c2 = match[3] ? colOf(match[3]) : c1;
    return { row: r1, col: c1, rows: r2 - r1 + 1, cols: c2 - c1 + 1 };
  }
  return {
    row: args[0], col: args[1],
    rows: args.length > 2 ? args[2] : 1,
    cols: args.length > 3 ? args[3] : 1
  };
}

function MockRange(sheet, bounds) {
  this.sheet = sheet;
  this.bounds = bounds;
}

MockRange.prototype.getValues = function () {
  var out = [];
  for (var r = 0; r < this.bounds.rows; r++) {
    var row = [];
    for (var c = 0; c < this.bounds.cols; c++) row.push(this.sheet.cell(this.bounds.row + r, this.bounds.col + c));
    out.push(row);
  }
  return out;
};
MockRange.prototype.getDisplayValues = function () {
  return this.getValues().map(function (row) {
    return row.map(function (value) { return value === null || value === undefined ? '' : String(value); });
  });
};
MockRange.prototype.setValue = function (value) {
  this.sheet.setCell(this.bounds.row, this.bounds.col, value);
  return this;
};
MockRange.prototype.setValues = function (values) {
  for (var r = 0; r < values.length; r++) {
    for (var c = 0; c < values[r].length; c++) this.sheet.setCell(this.bounds.row + r, this.bounds.col + c, values[r][c]);
  }
  return this;
};
['setFontWeight', 'setFontSize', 'setBackground', 'setHorizontalAlignment', 'merge', 'breakApart', 'setBorder',
  'setNumberFormat', 'setWrap', 'setVerticalAlignment'].forEach(function (method) {
  MockRange.prototype[method] = function () { return this; };
});

function MockSheet(name, rows) {
  this.name = name;
  this.rows = rows || [];
  this.width = this.rows.reduce(function (max, row) { return Math.max(max, row.length); }, 0);
}
MockSheet.prototype.cell = function (row, col) {
  return this.rows[row - 1] && this.rows[row - 1][col - 1] !== undefined ? this.rows[row - 1][col - 1] : '';
};
MockSheet.prototype.setCell = function (row, col, value) {
  while (this.rows.length < row) this.rows.push([]);
  while (this.rows[row - 1].length < col) this.rows[row - 1].push('');
  this.rows[row - 1][col - 1] = value;
  this.width = Math.max(this.width, col);
};
MockSheet.prototype.getName = function () { return this.name; };
MockSheet.prototype.getLastRow = function () { return this.rows.length; };
MockSheet.prototype.getLastColumn = function () { return this.width; };
MockSheet.prototype.getRange = function () { return new MockRange(this, rangeBounds(arguments)); };
MockSheet.prototype.clear = function () { this.rows = []; this.width = 0; return this; };
MockSheet.prototype.setColumnWidth = function () { return this; };
MockSheet.prototype.setColumnWidths = function () { return this; };
MockSheet.prototype.getMaxRows = function () { return Math.max(this.rows.length, 1); };
MockSheet.prototype.getMaxColumns = function () { return Math.max(this.width, 1); };
MockSheet.prototype.insertColumnsAfter = function (after, n) { this.width = Math.max(this.width, after + n); return this; };
MockSheet.prototype.setFrozenRows = function () { return this; };

function makeContext() {
  var sandbox = {};
  Object.keys(Core).forEach(function (key) { sandbox[key] = Core[key]; });
  sandbox.module = undefined;
  sandbox.SpreadsheetApp = { BorderStyle: { SOLID: 'SOLID', SOLID_MEDIUM: 'SOLID_MEDIUM' } };
  vm.createContext(sandbox);
  var source = fs.readFileSync(path.join(__dirname, '..', 'Sheets.js'), 'utf8');
  vm.runInContext(source, sandbox, { filename: 'Sheets.js' });
  return sandbox;
}

function makeRoster() {
  var headers = [
    '배정반', '같은반희망(학생ID)', '같은반필수(학생ID)', '이름', '현재반', '성향', '분리배정(학생ID)',
    '학생ID', '번호', '성별', '학업성취', '강점', '지원필요점', '쌍둥이·형제(묶음)',
    '쌍둥이·형제 배치', '고정반', '메모', '새번호', '생활행동 지원필요', '개별화지도',
    '맞춤형학습지원', '특수교육대상', '다문화'
  ];
  var data = [
    2, '2-7, invalid', '1-4, bad-hard, #mandatory', '가나다', 1, '리더형, 예민·감성형', '2-7, broken, 3–4',
    '1-03', 3, '여', '상', '협동심, 책임감', '교우관계', 'G1', '같은 반',
    2, '메모', 8, true, false, true, false, false
  ];
  return new MockSheet('학생명단', [headers, data]);
}

function makeSpreadsheet(roster, output, check) {
  var sheets = { '학생명단': roster, '새반명단': output };
  if (check) sheets['배정점검'] = check;
  return {
    getSheetByName: function (name) { return sheets[name] || null; },
    insertSheet: function (name) { sheets[name] = new MockSheet(name, []); return sheets[name]; }
  };
}

// Model logical last-content column separately from the physical sheet width.
function HeaderMigrationSheet(rows, maxColumns) {
  MockSheet.call(this, '학생명단', rows.map(function (row) { return row.slice(); }));
  this.maxColumns = maxColumns;
  this.inserted = 0;
}
HeaderMigrationSheet.prototype = Object.create(MockSheet.prototype);
HeaderMigrationSheet.prototype.constructor = HeaderMigrationSheet;
HeaderMigrationSheet.prototype.getLastColumn = function () {
  var last = 0;
  this.rows.forEach(function (row) {
    row.forEach(function (value, index) {
      if (value !== '' && value !== null && value !== undefined) last = Math.max(last, index + 1);
    });
  });
  return last;
};
HeaderMigrationSheet.prototype.getMaxColumns = function () { return this.maxColumns; };
HeaderMigrationSheet.prototype.getRange = function () {
  var area = rangeBounds(arguments);
  if (area.col < 1 || area.col + area.cols - 1 > this.maxColumns) throw new RangeError('range exceeds sheet width');
  return new MockRange(this, area);
};
HeaderMigrationSheet.prototype.insertColumnsAfter = function (after, howMany) {
  if (after < 1 || after > this.maxColumns || howMany < 1) throw new RangeError('invalid insertion');
  var blanks = [];
  for (var i = 0; i < howMany; i++) blanks.push('');
  this.rows.forEach(function (row) {
    while (row.length < after) row.push('');
    Array.prototype.splice.apply(row, [after, 0].concat(blanks));
  });
  this.maxColumns += howMany;
  this.inserted += howMany;
  return this;
};
HeaderMigrationSheet.prototype.insertColumnAfter = function (after) {
  return this.insertColumnsAfter(after, 1);
};

test('rbEnsureRosterHeaders_ preserves old headers and values when inserting mandatory and score columns', function () {
  var context = makeContext();
  var added = ['같은반필수(학생ID)', '국어', '수학', '영어', '평균점수', '성적상위(%)'];
  var oldHeaders = Core.RB.HEADERS.filter(function (name) { return added.indexOf(name) < 0; });
  var first = oldHeaders.map(function (name, index) { return name === '새번호' ? 17 : '값' + index; });
  var second = oldHeaders.map(function (name, index) { return name === '새번호' ? 0 : (index % 2 ? false : '다른값' + index); });

  [0, 10].forEach(function (spareColumns) {
    var sheet = new HeaderMigrationSheet([oldHeaders, first, second], oldHeaders.length + spareColumns);
    context.rbEnsureRosterHeaders_(sheet);
    assert.equal(sheet.getLastColumn(), Core.RB.HEADERS.length);
    assert.deepEqual(sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0], Core.RB.HEADERS);

    [first, second].forEach(function (original, rowIndex) {
      var expected = Core.RB.HEADERS.map(function (name) {
        var oldIndex = oldHeaders.indexOf(name);
        return oldIndex < 0 ? '' : original[oldIndex];
      });
      assert.deepEqual(sheet.getRange(rowIndex + 2, 1, 1, sheet.getLastColumn()).getValues()[0], expected);
    });
    assert.equal(sheet.cell(1, Core.RB.HEADERS.indexOf('새번호') + 1), '새번호');
    assert.equal(sheet.cell(2, Core.RB.HEADERS.indexOf('새번호') + 1), 17);
    assert.equal(sheet.inserted, spareColumns ? 1 : added.length);

    var before = sheet.rows.map(function (row) { return row.slice(); });
    context.rbEnsureRosterHeaders_(sheet);
    assert.deepEqual(sheet.rows, before, 're-running header migration is idempotent');
  });
});

test('rbReadStudents_ maps reordered headers and preserves parsed/raw relationship fields', function () {
  var context = makeContext();
  var roster = makeRoster();
  var students = context.rbReadStudents_(makeSpreadsheet(roster, new MockSheet('새반명단', [])));
  assert.equal(students.length, 1);
  var s = students[0];
  assert.equal(s.row, 2);
  assert.equal(s.id, '1-03');
  assert.equal(s.cur, 1);
  assert.equal(s.no, 3);
  assert.equal(s.name, '가나다');
  assert.equal(s.gender, '여');
  assert.equal(s.level, '상');
  assert.deepEqual(Array.from(s.types), ['리더형', '예민·감성형']);
  assert.deepEqual(Array.from(s.strengths), ['협동심', '책임감']);
  assert.deepEqual(Array.from(s.needs), ['교우관계']);
  assert.equal(s.flags['생활행동 지원필요'], true);
  assert.equal(s.flags['맞춤형학습지원'], true);
  assert.equal(s.flags['특수교육대상'], false);
  // 기본 특성이 아닌 열(개별화지도)은 특성으로 읽지 않는다
  assert.equal(s.flags['개별화지도'], undefined);
  assert.equal(s.sepRaw, '2-7, broken, 3–4');
  assert.deepEqual(Array.from(s.sepIds), ['2-07', '3-04']);
  assert.deepEqual(Array.from(s.sepBad), ['broken']);
  assert.equal(s.togRaw, '2-7, invalid');
  assert.deepEqual(Array.from(s.togIds), ['2-07']);
  assert.deepEqual(Array.from(s.togBad), ['invalid']);
  assert.equal(s.togHardRaw, '1-4, bad-hard, #mandatory');
  assert.deepEqual(Array.from(s.togHardIds), ['1-04']);
  assert.deepEqual(Array.from(s.togHardBad), ['bad-hard']);
  assert.deepEqual(Array.from(s.togHardGroups), ['#mandatory']);
  assert.equal(s.twinGroup, 'G1');
  assert.equal(s.twinMode, '같은 반');
  assert.equal(s.fix, 2);
  assert.equal(s.assigned, 2);
  assert.equal(s.newNo, 8);
  assert.equal(s.memo, '메모');
});

test('rbParseIdRefs_ separates #group tokens from ID references and malformed tokens', function () {
  var context = makeContext();
  var parsed = context.rbParseIdRefs_('1-2, #친구, 2-3，#가족, #친구, bad, #묶음 이름');
  assert.deepEqual(Array.from(parsed.ids), ['1-02', '2-03']);
  assert.deepEqual(Array.from(parsed.groups), ['#친구', '#가족']);
  assert.deepEqual(Array.from(parsed.bad), ['bad', '#묶음 이름']);
});

test('rbBuildNewList_ blocks an unapproved hard violation and permits an approved draft', function () {
  var context = makeContext();
  var roster = makeRoster();
  var output = new MockSheet('새반명단', []);
  var ss = makeSpreadsheet(roster, output);
  var cfg = {
    k: 2,
    exceptionReason: '',
    numbering: '남녀 섞어 가나다순'
  };

  context.rbBuildNewList_(ss, cfg, { hardViolationCount: 1, incompleteCount: 0 });
  assert.match(output.cell(2, 1), /초안 — 분리·필수 같은 반·쌍둥이 같은 반·고정 위반 1건, 확정 불가/);
  assert.equal(output.cell(4, 1), '', 'unapproved hard violation must not create roster body');

  cfg.exceptionReason = '교장 승인 2026-12-11';
  context.rbBuildNewList_(ss, cfg, { hardViolationCount: 1, incompleteCount: 0 });
  assert.match(output.cell(2, 1), /예외 승인으로 명단 생성/);
  assert.equal(output.cell(4, 8), '번호', 'documented approval allows list generation');
  assert.equal(output.cell(5, 9), '가나다');
});

test('rbReadStudents_ reads required same-class references; togHard and twinTogether check violations are hard and block output', function () {
  var context = makeContext();
  var base = makeRoster();
  var headers = base.rows[0];
  function record(id, name, no, hardRefs) {
    var row = [];
    for (var i = 0; i < headers.length; i++) row.push('');
    row[headers.indexOf('배정반')] = 1;
    row[headers.indexOf('같은반필수(학생ID)')] = hardRefs || '';
    row[headers.indexOf('이름')] = name;
    row[headers.indexOf('현재반')] = 1;
    row[headers.indexOf('학생ID')] = id;
    row[headers.indexOf('번호')] = no;
    row[headers.indexOf('성별')] = '남';
    row[headers.indexOf('학업성취')] = '중';
    return row;
  }
  var roster = new MockSheet('학생명단', [
    headers,
    record('1-01', '가', 1, '1-02'),
    record('1-02', '나', 2, ''),
    record('1-03', '다', 3, '')
  ]);
  var output = new MockSheet('새반명단', []);
  var checkSheet = new MockSheet('배정점검', []);
  var ss = makeSpreadsheet(roster, output, checkSheet);
  var students = context.rbReadStudents_(ss);
  assert.deepEqual(Array.from(students[0].togHardIds), ['1-02']);

  var cfg = { k: 2, exceptionReason: '', numbering: '남녀 섞어 가나다순' };
  var check = context.rbBuildCheck_(ss, cfg, { errors: [], warnings: [] }, [
    { type: 'togHard', i: 0, j: 1 },
    { type: 'twinTogether', i: 1, j: 2 }
  ]);
  assert.equal(check.hardViolationCount, 2);
  assert.equal(checkSheet.cell(5, 1), '필수 같은 반 위반');
  assert.equal(checkSheet.cell(6, 1), '쌍둥이 같은 반 불일치');
  context.rbBuildNewList_(ss, cfg, check);
  assert.match(output.cell(2, 1), /초안 — 분리·필수 같은 반·쌍둥이 같은 반·고정 위반 2건, 확정 불가/);
  assert.equal(output.cell(4, 1), '');
});

test('rbBuildCheck_ treats togHard and twinTogether as hard and blocks the final list', function () {
  var context = makeContext();
  var base = makeRoster();
  var headers = base.rows[0];
  function record(id, name, no) {
    var row = [];
    for (var i = 0; i < headers.length; i++) row.push('');
    row[headers.indexOf('학생ID')] = id;
    row[headers.indexOf('현재반')] = 1;
    row[headers.indexOf('번호')] = no;
    row[headers.indexOf('이름')] = name;
    row[headers.indexOf('성별')] = '남';
    row[headers.indexOf('학업성취')] = '중';
    row[headers.indexOf('배정반')] = 1;
    row[headers.indexOf('새번호')] = no;
    return row;
  }
  var roster = new MockSheet('학생명단', [headers, record('1-01', '가', 1), record('1-02', '나', 2), record('1-03', '다', 3)]);
  var output = new MockSheet('새반명단', []);
  var checkSheet = new MockSheet('배정점검', []);
  var ss = makeSpreadsheet(roster, output, checkSheet);
  var cfg = { k: 2, exceptionReason: '', numbering: '남녀 섞어 가나다순' };
  var violations = [
    { type: 'togHard', i: 0, j: 1 },
    { type: 'twinTogether', i: 1, j: 2 }
  ];
  var check = context.rbBuildCheck_(ss, cfg, { errors: [], warnings: [] }, violations);
  assert.equal(check.hardViolationCount, 2);
  assert.equal(check.blockingCount, 2);
  assert.equal(checkSheet.cell(5, 1), '필수 같은 반 위반');
  assert.equal(checkSheet.cell(6, 1), '쌍둥이 같은 반 불일치');

  context.rbBuildNewList_(ss, cfg, check);
  assert.match(output.cell(2, 1), /초안 — 분리·필수 같은 반·쌍둥이 같은 반·고정 위반 2건, 확정 불가/);
  assert.equal(output.cell(4, 1), '', 'hard violation leaves roster body unconfirmed');
});

test('rbApplyRosterValidation_ sets dynamic gender highlight rule without duplicating on re-run', function () {
  var context = makeContext();
  var roster = makeRoster(); // reordered headers: 이름 at col 4 (D), 성별 at col 10 (J)
  var settingsRows = [];
  for (var i = 0; i < 10; i++) settingsRows.push(['', '', '', '', '', '', '']);
  settingsRows[9] = ['', '', '', '', '성향 목록', '강점 목록', '지원필요점 목록'];
  var settings = new MockSheet('설정', settingsRows);

  MockRange.prototype.setNumberFormat = function () { return this; };
  MockRange.prototype.setDataValidation = function () { return this; };
  MockRange.prototype.getDataValidation = function () { return null; };
  MockRange.prototype.insertCheckboxes = function () { return this; };
  var appliedRules = null;
  roster.setConditionalFormatRules = function (rules) { appliedRules = rules; };

  context.SpreadsheetApp = {
    CopyPasteType: { PASTE_DATA_VALIDATION: 'PASTE_DATA_VALIDATION' },
    newDataValidation: function () {
      var b = {
        requireValueInList: function () { return b; },
        requireValueInRange: function () { return b; },
        setAllowInvalid: function () { return b; },
        build: function () { return {}; }
      };
      return b;
    },
    newConditionalFormatRule: function () {
      var rule = { formula: null, notEmpty: false, bg: null, ranges: [] };
      var b = {
        whenFormulaSatisfied: function (f) { rule.formula = f; return b; },
        whenCellNotEmpty: function () { rule.notEmpty = true; return b; },
        setBackground: function (bg) { rule.bg = bg; return b; },
        setRanges: function (rs) { rule.ranges = rs; return b; },
        build: function () { return rule; }
      };
      return b;
    }
  };
  var ss = {
    getSheetByName: function (name) { return name === '학생명단' ? roster : name === '설정' ? settings : null; },
    getSpreadsheetTimeZone: function () { return 'Asia/Seoul'; }
  };

  context.rbApplyRosterValidation_(ss, { k: 3 });
  assert.equal(appliedRules.length, 3);
  var genderRule = appliedRules[2];
  assert.equal(genderRule.formula, '=AND(TRIM($D2)<>"",TRIM($J2)="")');
  assert.equal(genderRule.bg, Core.RB.FIX_COLOR);
  assert.equal(genderRule.ranges[0].bounds.col, 10);

  // 반복 실행해도 규칙이 누적되지 않는다
  context.rbApplyRosterValidation_(ss, { k: 3 });
  assert.equal(appliedRules.length, 3);
});

test('rbIsDemoRow_ and rbClearStudentRow_: demo rows by name prefix or memo, clearing keeps name/ID columns', function () {
  var context = makeContext();
  var map = { '이름': 1, '성별': 2, '생활행동 지원필요': 3, '메모': 4, '학생ID': 5, '국어': 6 };
  assert.equal(context.rbIsDemoRow_(['가상1-01', '', false, '', '1-01', ''], map), true);
  assert.equal(context.rbIsDemoRow_(['송연습', '여', false, '가상 자료', '1-01', ''], map), true);
  assert.equal(context.rbIsDemoRow_(['홍길동', '남', false, '메모', '1-02', ''], map), false);

  var row = ['송연습', '여', true, '가상 자료', '1-01', 88];
  assert.equal(context.rbClearStudentRow_(row, map), true);
  assert.deepEqual(row, ['송연습', '', false, '', '1-01', '']);
  assert.equal(context.rbClearStudentRow_(row, map), false, '이미 빈 줄은 바뀐 것이 없다');
});

test('rbClearRowsWithoutName_ clears other inputs only on rows whose name is now empty', function () {
  var context = makeContext();
  var sheet = new MockSheet('학생명단', [
    ['학생ID', '현재반', '번호', '이름', '성별', '학업성취', '생활행동 지원필요', '메모'],
    ['1-01', 1, 1, '', '여', '상', true, '메모1'],
    ['1-02', 1, 2, '남는학생', '남', '중', false, '메모2'],
    ['1-03', 1, 3, '', '', '', false, '']
  ]);
  var cleared = context.rbClearRowsWithoutName_(sheet, 2, 3);
  assert.equal(cleared, 1);
  assert.deepEqual(sheet.rows[1], ['1-01', 1, 1, '', '', '', false, '']);
  assert.deepEqual(sheet.rows[2], ['1-02', 1, 2, '남는학생', '남', '중', false, '메모2']);
});
