'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var Core = require('../Core.js');

function pad2(n) { return n < 10 ? '0' + n : String(n); }

function makeStudent(i, overrides) {
  var s = {
    row: i + 2,
    id: '1-' + pad2(i + 1),
    cur: 1,
    no: i + 1,
    name: '학생' + i,
    gender: '',
    level: '',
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
    twinGroup: '',
    twinMode: '',
    fix: 0,
    assigned: 0,
    newNo: 0,
    memo: ''
  };
  if (overrides) Object.keys(overrides).forEach(function (key) { s[key] = overrides[key]; });
  return s;
}

function zeroWeights() {
  return {
    '성별': 0, '학업성취': 0, '요주의': 0, '개별화지도': 0,
    '맞춤형학습지원': 0, '특수교육대상': 0, '다문화': 0,
    '성향': 0, '강점': 0, '지원필요점': 0,
    '이전반 고르게': 0, '점수 고르게': 0
  };
}

function assignmentOptions(k, maxSize) {
  return {
    k: k,
    maxSize: maxSize || 0,
    iters: 4000,
    restarts: 2,
    twinDefault: '분리',
    weights: zeroWeights(),
    rng: (function () {
      var state = 12345;
      return function () {
        state = (state * 1103515245 + 12345) & 0x7fffffff;
        return state / 0x80000000;
      };
    }())
  };
}

test('relation groups expand all pairs, allow one student in multiple groups, and keep ID lists unique', function () {
  var students = [
    makeStudent(0, { sepGroups: ['#S1', '#S2'] }),
    makeStudent(1, { sepGroups: ['#S1'] }),
    makeStudent(2, { sepGroups: ['#S1', '#S2'], togGroups: ['#T'] }),
    makeStudent(3, { sepGroups: ['#S2'] }),
    makeStudent(4, { togGroups: ['#T'] }),
    makeStudent(5, { togGroups: ['#T'] })
  ];
  var result = Core.rbExpandRelationGroups(students, { k: 4, maxSize: 4 });
  assert.deepEqual(result.errors, []);
  assert.deepEqual(result.warnings, []);
  assert.deepEqual(students[0].sepIds, ['1-02', '1-03', '1-04']);
  assert.deepEqual(students[2].sepIds, ['1-01', '1-02', '1-04']);
  assert.deepEqual(students[2].togIds, ['1-05', '1-06']);
  assert.deepEqual(students[4].togIds, ['1-03', '1-06']);
});

test('relation group validation warns on singleton and errors when group constraints cannot fit', function () {
  var singleton = [makeStudent(0, { sepGroups: ['#typo'] })];
  var result = Core.rbExpandRelationGroups(singleton, { k: 2 });
  assert.equal(result.errors.length, 0);
  assert.equal(result.warnings.length, 1);
  assert.match(result.warnings[0].kind, /묶음 1명/);

  var separated = [
    makeStudent(0, { sepGroups: ['#S'] }),
    makeStudent(1, { sepGroups: ['#S'] }),
    makeStudent(2, { sepGroups: ['#S'] })
  ];
  result = Core.rbExpandRelationGroups(separated, { k: 2 });
  assert.equal(result.errors.length, 1);
  assert.match(result.errors[0].kind, /분리 묶음 불가/);

  var together = [];
  for (var i = 0; i < 5; i++) together.push(makeStudent(i, { togGroups: ['#T'] }));
  together.push(makeStudent(5));
  result = Core.rbExpandRelationGroups(together, { k: 2, maxSize: 3 });
  assert.equal(result.errors.length, 1);
  assert.match(result.errors[0].kind, /정원 초과/);
});

test('expanded separation and same-class groups produce zero assignment violations when feasible', function () {
  var students = [];
  for (var i = 0; i < 12; i++) students.push(makeStudent(i));
  students[0].sepGroups = ['#S'];
  students[1].sepGroups = ['#S'];
  students[2].sepGroups = ['#S'];
  students[3].togGroups = ['#T'];
  students[4].togGroups = ['#T'];
  students[5].togGroups = ['#T'];

  var groupResult = Core.rbExpandRelationGroups(students, { k: 4, maxSize: 3 });
  assert.deepEqual(groupResult.errors, []);
  var assignment = Core.rbAssignCore(students, assignmentOptions(4, 3));
  assert.equal(assignment.violations.length, 0);
});

test('one-to-many and many-to-one direct ID separation references are honored', function () {
  var students = [];
  for (var i = 0; i < 8; i++) students.push(makeStudent(i));
  students[0].sepIds = [students[1].id, students[2].id];
  students[3].sepIds = [students[0].id];
  students[4].sepIds = [students[0].id];
  Core.rbExpandRelationGroups(students, { k: 4 });
  var result = Core.rbAssignCore(students, assignmentOptions(4, 2));
  assert.equal(result.violations.filter(function (v) { return v.type === 'sep'; }).length, 0);
});

test('rbScoreBands_ assigns five bands and leaves students without averages in band zero', function () {
  var students = [
    makeStudent(0, { avg: 100 }),
    makeStudent(1, { avg: 90 }),
    makeStudent(2, { avg: 80 }),
    makeStudent(3, { avg: 70 }),
    makeStudent(4, { avg: 60 }),
    makeStudent(5, { avg: null }),
    makeStudent(6, { avg: '' })
  ];
  assert.deepEqual(Core.rbScoreBands_(students), [1, 2, 3, 4, 5, 0, 0]);
});
