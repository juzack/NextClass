'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var fs = require('node:fs');
var vm = require('node:vm');
var path = require('node:path');
var Core = require('../Core.js');

function makeContext() {
  var sandbox = {};
  Object.keys(Core).forEach(function (key) { sandbox[key] = Core[key]; });
  sandbox.module = undefined;
  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Sheets.js'), 'utf8'), sandbox, { filename: 'Sheets.js' });
  return sandbox;
}

// rbReadSettings_와 같은 규칙: A열 항목 이름 → B열 값, 뒤에 나온 값이 이김
function readMap(rows) {
  var map = {};
  rows.forEach(function (r) { var k = String(r[0]).trim(); if (k) map[k] = r[1]; });
  return map;
}

// 예전 배치(A1 제목, 3~8행 기본, 10행 머리글, 11~22행 가중치, 24~25행 안내, 31행부터 추가 항목)
function oldLayout() {
  var rows = [];
  function put(r, a, b) { while (rows.length < r) rows.push(['', '']); rows[r - 1] = [a, b]; }
  put(1, '반편성 설정', '');
  put(3, '현재 학년 반 수', 7);
  put(4, '새 학년 반 수', 8);
  put(5, '반당 최대 인원(비우면 자동)', '');
  put(6, '명단 칸 수(반당)', 32);
  put(7, '자동배정 반복 횟수', 50000);
  put(8, '새번호 부여 방식', Core.RB.NUMBERING[2]);
  put(10, '균형 항목', '가중치(0~10, 클수록 중요)');
  Core.RB.DEFAULT_WEIGHTS.forEach(function (w, i) { put(11 + i, w[0], w[0] === '성별' ? 9 : w[1]); });
  put(24, '※ 목록(D~F열)은 11~30행에 자유롭게 추가·수정할 수 있습니다.', '');
  put(25, '※ 분리배정과 고정반은 가중치와 관계없이 최우선으로 지킵니다.', '');
  put(31, '쌍둥이·형제 기본 배치', '같은 반');
  put(32, '예외 승인 사유', '학부모 요청');
  put(33, '상태', '새로고침 필요');
  put(34, '점수 고르게', 2); // 가중치 줄에도 있음: 뒤의 값이 이김
  put(35, '학업 상 비율(%)', 25);
  put(36, '통지표 폴더 주소', 'https://drive.google.com/drive/folders/abc');
  put(37, '담당자 메모', '3월 2일 확정');
  return rows;
}

function oldLists() {
  var lists = [];
  for (var i = 0; i < 21; i++) lists.push(['', '', '']);
  lists[0] = ['성향 목록', '강점 목록', '지원필요점 목록'];
  lists[1] = ['활발', '운동', '교우관계'];
  lists[2] = ['차분', '', '출결'];
  return lists;
}

test('rbSettingsPlan_ keeps every old value under its label and keeps user lists', function () {
  var ctx = makeContext();
  var before = readMap(oldLayout());
  var plan = ctx.rbSettingsPlan_(oldLayout(), oldLists());
  var after = readMap(plan.rows);
  ['현재 학년 반 수', '새 학년 반 수', '명단 칸 수(반당)', '자동배정 반복 횟수', '새번호 부여 방식',
    '쌍둥이·형제 기본 배치', '예외 승인 사유', '상태', '점수 고르게', '학업 상 비율(%)', '통지표 폴더 주소', '성별', '담당자 메모']
    .forEach(function (k) { assert.equal(after[k], before[k], k); });
  assert.equal(after['점수 고르게'], 2);
  assert.equal(after['학업 하 비율(%)'], 30, '없던 항목은 기본값');
  assert.equal(plan.rows.filter(function (r) { return r[0] === '점수 고르게'; }).length, 1, '중복 항목은 한 줄로');
  assert.ok(!plan.rows.some(function (r) { return String(r[0]).charAt(0) === '※' && r[0] !== ctx.RB_SETTINGS_WEIGHT_NOTE; }), '예전 안내 문구는 버림');
  assert.deepEqual(JSON.parse(JSON.stringify(plan.lists)), oldLists());
});

test('rbSettingsPlan_ is stable when run on its own output', function () {
  var ctx = makeContext();
  var first = ctx.rbSettingsPlan_(oldLayout(), oldLists());
  var second = ctx.rbSettingsPlan_(first.rows.map(function (r) { return [r[0], r[1]]; }), first.lists);
  assert.deepEqual(second.rows, first.rows);
  assert.deepEqual(second.lists, first.lists);
});

test('rbSettingsPlan_ fills defaults for an empty sheet and the reader finds every required key', function () {
  var ctx = makeContext();
  var plan = ctx.rbSettingsPlan_([], []);
  var map = readMap(plan.rows);
  assert.equal(map['현재 학년 반 수'], 6);
  assert.equal(map['상태'], '최신');
  Core.RB.DEFAULT_WEIGHTS.forEach(function (w) { assert.equal(map[w[0]], w[1]); });
  assert.deepEqual(Array.from(plan.lists[0]), Object.keys(Core.RB.DEFAULT_LISTS));
  assert.equal(plan.lists[1][0], Core.RB.DEFAULT_LISTS['성향 목록'][0]);
  // 목록 범위(D10:F30)와 겹치는 행에 A~C열 병합 장식이 있어도 값은 A:B에만 있다
  plan.rows.forEach(function (r) { assert.equal(r.length, 3); });
});

test('rbSettingsPlan_ drops the old "반편성 설정" title instead of keeping it as a user item', function () {
  var ctx = makeContext();
  var plan = ctx.rbSettingsPlan_(oldLayout(), oldLists());
  var labels = plan.rows.map(function (r) { return r[0]; });
  assert.equal(labels.indexOf('반편성 설정'), -1);
  assert.equal(labels[0], 'NextClass 설정');
  var again = ctx.rbSettingsPlan_(plan.rows.map(function (r) { return [r[0], r[1]]; }), plan.lists);
  assert.deepEqual(JSON.parse(JSON.stringify(again.rows)), JSON.parse(JSON.stringify(plan.rows)));
});
