'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var Core = require('../Core.js');

function pad2(n) { return n < 10 ? '0' + n : String(n); }

function makeStudent(i, changes) {
  var cur = Math.floor(i / 30) + 1;
  var no = (i % 30) + 1;
  var s = {
    row: i + 2,
    id: cur + '-' + pad2(no),
    cur: cur,
    no: no,
    name: '학생' + i,
    gender: '남',
    level: '중',
    avg: null,
    types: [],
    strengths: [],
    needs: [],
    flags: {},
    sepRaw: '',
    sepIds: [],
    sepBad: [],
    sepGroups: [],
    togRaw: '',
    togIds: [],
    togBad: [],
    togGroups: [],
    togHardRaw: '',
    togHardIds: [],
    togHardBad: [],
    togHardGroups: [],
    twinGroup: '',
    twinMode: '',
    fix: 0,
    assigned: 0,
    newNo: 0,
    memo: ''
  };
  if (changes) Object.keys(changes).forEach(function (key) { s[key] = changes[key]; });
  return s;
}

function weightsZero() {
  var out = {};
  Core.RB.DEFAULT_WEIGHTS.forEach(function (pair) { out[pair[0]] = 0; });
  return out;
}

function options(k, maxSize, seed, iters, restarts) {
  var state = seed || 23;
  return {
    k: k,
    maxSize: maxSize || 0,
    iters: iters || 2000,
    restarts: restarts || 1,
    twinDefault: '분리',
    weights: weightsZero(),
    rng: function () {
      state = (state * 1664525 + 1013904223) >>> 0;
      return state / 4294967296;
    }
  };
}

function linkHard(a, b) {
  a.togHardIds.push(b.id);
}

function kinds(result) {
  return result.errors.map(function (error) { return error.kind; });
}

test('transitive required-together links A-B and B-C assign all three to one class', function () {
  var students = [];
  for (var i = 0; i < 12; i++) students.push(makeStudent(i));
  linkHard(students[0], students[1]);
  linkHard(students[1], students[2]);
  var cfg = { k: 4, maxSize: 3, twinDefault: '분리' };
  var validation = Core.rbValidate(students, cfg);
  assert.equal(validation.errors.length, 0);

  var result = Core.rbAssignCore(students, options(4, 3, 61, 4000, 2));
  assert.equal(result.cls[0], result.cls[1]);
  assert.equal(result.cls[1], result.cls[2]);
  assert.equal(result.violations.filter(function (v) { return v.type === 'togHard'; }).length, 0);
});

test('same-class twin group is a hard component and a split evaluation is a hard violation', function () {
  var students = [
    makeStudent(0, { twinGroup: 'T1', twinMode: '같은 반' }),
    makeStudent(1, { twinGroup: 'T1', twinMode: '같은 반' }),
    makeStudent(2), makeStudent(3), makeStudent(4), makeStudent(5)
  ];
  var assigned = Core.rbAssignCore(students, options(2, 3, 62, 2000, 2));
  assert.equal(assigned.cls[0], assigned.cls[1]);
  assert.equal(assigned.violations.filter(function (v) { return v.type === 'twinTogether'; }).length, 0);

  students[0].assigned = 1;
  students[1].assigned = 2;
  for (var i = 2; i < students.length; i++) students[i].assigned = i % 2 ? 1 : 2;
  var evaluated = Core.rbEvaluate(students, options(2, 3, 63, 100, 1));
  assert.equal(evaluated.violations.filter(function (v) { return v.type === 'twinTogether'; }).length, 1);
  assert.equal(evaluated.cost, Core.RB.SEP_PENALTY);
});

test('required-together connected components reject capacity, fixed-class and separation contradictions', function () {
  var students = [];
  for (var i = 0; i < 6; i++) students.push(makeStudent(i));
  linkHard(students[0], students[1]);
  linkHard(students[1], students[2]);
  linkHard(students[2], students[3]);
  var result = Core.rbValidate(students, { k: 2, maxSize: 3 });
  assert.ok(kinds(result).indexOf('필수 같은 반 정원 초과') >= 0);

  students = [makeStudent(0, { fix: 1 }), makeStudent(1, { fix: 2 }), makeStudent(2), makeStudent(3)];
  linkHard(students[0], students[1]);
  result = Core.rbValidate(students, { k: 2, maxSize: 2 });
  assert.ok(kinds(result).indexOf('필수 같은 반 고정반 모순') >= 0);

  students = [makeStudent(0), makeStudent(1), makeStudent(2), makeStudent(3)];
  linkHard(students[0], students[1]);
  students[1].togHardIds.push(students[2].id);
  students[0].sepIds.push(students[2].id);
  result = Core.rbValidate(students, { k: 2, maxSize: 2 });
  assert.ok(kinds(result).indexOf('필수 같은 반·분리 모순') >= 0);
});

test('240 students / 8 classes / 15 hard groups and 20 separations finish within 1s with zero violations', function (t) {
  var students = [];
  for (var i = 0; i < 240; i++) students.push(makeStudent(i));

  var cursor = 0;
  for (var g = 0; g < 15; g++) {
    var size = 2 + (g % 4);
    var members = [];
    for (var j = 0; j < size; j++) members.push(cursor++);
    for (j = 0; j < members.length - 1; j++) linkHard(students[members[j]], students[members[j + 1]]);
  }
  for (var p = 0; p < 20; p++) {
    var left = cursor + p * 2;
    var right = left + 1;
    students[left].sepIds.push(students[right].id);
  }

  var start = Date.now();
  var result = Core.rbAssignCore(students, options(8, 30, 24010, 40000, 3));
  var elapsed = Date.now() - start;
  t.diagnostic('Core.js 240 students / 8 classes / 15 hard groups / 20 separations: ' + elapsed + ' ms (Node)');
  assert.ok(elapsed < 1000, 'contract target is under 1 second; measured ' + elapsed + ' ms');
  assert.equal(result.cls.length, 240);
  assert.equal(result.violations.length, 0);
  for (g = 0; g < 15; g++) {
    var startAt = 0;
    for (var q = 0; q < g; q++) startAt += 2 + (q % 4);
    var groupSize = 2 + (g % 4);
    for (j = startAt + 1; j < startAt + groupSize; j++) assert.equal(result.cls[j], result.cls[startAt]);
  }
});
