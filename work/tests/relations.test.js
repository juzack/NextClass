'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var fs = require('node:fs');
var vm = require('node:vm');
var path = require('node:path');
var Core = require('../Core.js');

function bounds(args) {
  if (typeof args[0] === 'string') throw new Error('Only numeric ranges are used in this mock.');
  return { row: args[0], col: args[1], rows: args[2] || 1, cols: args[3] || 1 };
}

function Range(sheet, area) {
  this.sheet = sheet;
  this.area = area;
}
Range.prototype.getValues = function () {
  var result = [];
  for (var r = 0; r < this.area.rows; r++) {
    var row = [];
    for (var c = 0; c < this.area.cols; c++) row.push(this.sheet.cell(this.area.row + r, this.area.col + c));
    result.push(row);
  }
  return result;
};
Range.prototype.getDisplayValues = function () {
  return this.getValues().map(function (row) {
    return row.map(function (value) { return value === null || value === undefined ? '' : String(value); });
  });
};
Range.prototype.setValues = function (values) {
  for (var r = 0; r < values.length; r++) {
    for (var c = 0; c < values[r].length; c++) this.sheet.setCell(this.area.row + r, this.area.col + c, values[r][c]);
  }
  return this;
};
Range.prototype.setValue = function (value) {
  this.sheet.setCell(this.area.row, this.area.col, value);
  return this;
};
Range.prototype.setNumberFormat = function () { return this; };

function Sheet(name, rows) {
  this.name = name;
  this.rows = rows;
  this.width = rows.reduce(function (max, row) { return Math.max(max, row.length); }, 0);
}
Sheet.prototype.getName = function () { return this.name; };
Sheet.prototype.getLastRow = function () { return this.rows.length; };
Sheet.prototype.getLastColumn = function () { return this.width; };
Sheet.prototype.getRange = function () { return new Range(this, bounds(arguments)); };
Sheet.prototype.cell = function (row, col) {
  return this.rows[row - 1] && this.rows[row - 1][col - 1] !== undefined ? this.rows[row - 1][col - 1] : '';
};
Sheet.prototype.setCell = function (row, col, value) {
  while (this.rows.length < row) this.rows.push([]);
  while (this.rows[row - 1].length < col) this.rows[row - 1].push('');
  this.rows[row - 1][col - 1] = value;
  this.width = Math.max(this.width, col);
};

function relationContext() {
  var headers = [
    '학생ID', '이름', '현재반', '번호', '성별', '분리배정(학생ID)',
    '같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)', '쌍둥이·형제 배치'
  ];
  var roster = new Sheet('학생명단', [
    headers,
    ['1-01', '기준', 1, 1, '남', '#보존, 1-03', '', '', '', ''],
    ['1-02', '상대A', 1, 2, '여', '1-01, 1-03', '', '', '', ''],
    ['1-03', '상대B', 1, 3, '남', '1-01, 1-02', '', '', '', '']
  ]);
  var settings = new Sheet('설정', [['상태', '최신']]);
  var spreadsheet = {
    getSheetByName: function (name) {
      if (name === '학생명단') return roster;
      if (name === '설정') return settings;
      return null;
    },
    getSpreadsheetTimeZone: function () { return 'Asia/Seoul'; }
  };
  var lockCalls = { waits: 0, releases: 0 };
  var sandbox = {};
  Object.keys(Core).forEach(function (key) { sandbox[key] = Core[key]; });
  sandbox.module = undefined;
  sandbox.SpreadsheetApp = { getActive: function () { return spreadsheet; } };
  sandbox.LockService = {
    getDocumentLock: function () {
      return {
        waitLock: function () { lockCalls.waits++; },
        releaseLock: function () { lockCalls.releases++; }
      };
    }
  };
  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Sheets.js'), 'utf8'), sandbox, { filename: 'Sheets.js' });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Relations.js'), 'utf8'), sandbox, { filename: 'Relations.js' });
  sandbox.rbRelGetData = function () { return { refreshed: true }; };
  return { sandbox: sandbox, roster: roster, settings: settings, lockCalls: lockCalls };
}

test('rbRelHubEdit adds 1:many links to the anchor while preserving existing and reverse-side values', function () {
  var ctx = relationContext();
  var result = ctx.sandbox.rbRelHubEdit('sep', '1-01', ['1-02', '1-03'], true);
  assert.equal(result.refreshed, true);
  assert.equal(ctx.roster.cell(2, 6), '#보존, 1-03, 1-02');
  assert.equal(ctx.roster.cell(3, 6), '1-01, 1-03');
  assert.equal(ctx.roster.cell(4, 6), '1-01, 1-02');
  assert.equal(ctx.settings.cell(1, 2), '새로고침 필요');
  assert.equal(ctx.lockCalls.waits, 1);
  assert.equal(ctx.lockCalls.releases, 1);
});

test('rbRelHubEdit removes selected 1:many links and their reverse-side tokens only', function () {
  var ctx = relationContext();
  ctx.sandbox.rbRelHubEdit('sep', '1-01', ['1-02', '1-03'], false);
  assert.equal(ctx.roster.cell(2, 6), '#보존');
  assert.equal(ctx.roster.cell(3, 6), '1-03');
  assert.equal(ctx.roster.cell(4, 6), '1-02');
  assert.equal(ctx.lockCalls.waits, 1);
  assert.equal(ctx.lockCalls.releases, 1);
});
