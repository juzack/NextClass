'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var Core = require('../Core.js');

var TYPES = ['리더형', '예민·감성형', '차분함'];
var STRENGTHS = ['협동심', '책임감', '창의성'];
var NEEDS = ['교우관계', '주의 산만', '출결'];

function pad2(n) {
  return n < 10 ? '0' + n : String(n);
}

function student(i, changes) {
  var cur = Math.floor(i / 30) + 1;
  var no = (i % 30) + 1;
  var s = {
    row: i + 2,
    id: cur + '-' + pad2(no),
    cur: cur,
    no: no,
    name: '학생' + i,
    gender: i % 2 ? '남' : '여',
    level: ['상', '중', '하'][i % 3],
    types: [],
    strengths: [],
    needs: [],
    flags: {
      '요주의': false,
      '개별화지도': false,
      '맞춤형학습지원': false,
      '특수교육대상': false,
      '다문화': false
    },
    sepRaw: '',
    sepIds: [],
    sepBad: [],
    togRaw: '',
    togIds: [],
    togBad: [],
    twinGroup: '',
    twinMode: '',
    fix: 0,
    assigned: 0,
    newNo: 0,
    memo: ''
  };
  if (changes) {
    Object.keys(changes).forEach(function (key) {
      if (key === 'flags') {
        Object.keys(changes.flags).forEach(function (flag) { s.flags[flag] = changes.flags[flag]; });
      } else {
        s[key] = changes[key];
      }
    });
  }
  return s;
}

function config(k, maxSize) {
  return {
    k: k || 4,
    maxSize: maxSize || 0,
    twinDefault: '분리',
    lists: { types: TYPES, strengths: STRENGTHS, needs: NEEDS }
  };
}

function weights() {
  return {
    '성별': 0,
    '학업성취': 0,
    '요주의': 0,
    '개별화지도': 0,
    '맞춤형학습지원': 0,
    '특수교육대상': 0,
    '다문화': 0,
    '성향': 0,
    '강점': 0,
    '지원필요점': 0,
    '이전반 고르게': 0
  };
}

function options(k, rng, iters, restarts) {
  return {
    k: k,
    maxSize: 0,
    iters: iters || 1000,
    weights: weights(),
    restarts: restarts || 1,
    rng: rng || seeded(17),
    twinDefault: '분리'
  };
}

function seeded(seed) {
  var state = seed >>> 0;
  return function () {
    state = (state * 1664525 + 1013904223) >>> 0;
    return state / 4294967296;
  };
}

function assertValidationError(students, cfg, label) {
  var result = Core.rbValidate(students, cfg);
  assert.ok(result.errors.length > 0, label + ' should be a fatal validation error');
  assert.ok(Array.isArray(result.warnings));
  return result;
}

function violationTypes(result) {
  return result.violations.map(function (v) { return v.type; });
}

test('rbParseTags trims, splits both comma forms, removes blanks and deduplicates in order', function () {
  assert.deepEqual(
    Core.rbParseTags(' 리더형, 예민·감성형，리더형,,  ,차분함 '),
    ['리더형', '예민·감성형', '차분함']
  );
  assert.deepEqual(Core.rbParseTags(' , ， '), []);
  assert.deepEqual(Core.rbParseTags('협동심'), ['협동심']);
});

test('rbNormId_ normalizes accepted separators and rejects malformed IDs', function () {
  assert.equal(Core.rbNormId_('3-7'), '3-07');
  assert.equal(Core.rbNormId_(' 3 – 7 '), '3-07');
  assert.equal(Core.rbNormId_('3_12'), '3-12');
  assert.equal(Core.rbNormId_('3.2'), '3-02');
  assert.equal(Core.rbNormId_('학생-7'), null);
  assert.equal(Core.rbNormId_('3-'), null);
});

test('rbValidate catches duplicate IDs, missing IDs, malformed and unknown references, and self-reference', function () {
  var a = student(0);
  var b = student(1, { id: a.id });
  assertValidationError([a, b], config(2), 'duplicate ID');

  a = student(0, { id: '', cur: 0, no: 0 });
  assertValidationError([a, student(1)], config(2), 'missing ID');

  a = student(0, { sepBad: ['bad-id'] });
  assertValidationError([a, student(1)], config(2), 'malformed separation token');
  a = student(0, { togBad: ['bad-id'] });
  assertValidationError([a, student(1)], config(2), 'malformed together token');

  a = student(0, { sepIds: ['9-99'] });
  assertValidationError([a, student(1)], config(2), 'unknown referenced ID');
  a = student(0, { togIds: ['9-98'] });
  assertValidationError([a, student(1)], config(2), 'unknown together-reference ID');
  a = student(0);
  a.sepIds = [a.id];
  assertValidationError([a, student(1)], config(2), 'self-reference');
});

test('rbValidate catches contradictory relations, invalid fixed class and fixed capacity overflow', function () {
  var a = student(0);
  var b = student(1);
  a.sepIds = [b.id];
  b.togIds = [a.id];
  assertValidationError([a, b], config(2), 'separation/together contradiction');

  a = student(0, { fix: 3 });
  assertValidationError([a, student(1)], config(2), 'fixed class out of range');

  var over = [student(0, { fix: 1 }), student(1, { fix: 1 }), student(2, { fix: 1 }), student(3)];
  assertValidationError(over, config(2, 2), 'fixed class over capacity');
});

test('rbValidate checks all twin-group modes and contradictions', function () {
  var a = student(0, { twinGroup: 'T1', twinMode: '분리' });
  var b = student(1, { twinGroup: 'T1', twinMode: '같은 반' });
  assertValidationError([a, b], config(2), 'inconsistent modes in one group');

  a = student(0, { twinGroup: 'T1', twinMode: '분리' });
  b = student(1, { twinGroup: 'T1', twinMode: '분리' });
  var c = student(2, { twinGroup: 'T1', twinMode: '분리' });
  assertValidationError([a, b, c], config(2), 'separated group larger than class count');

  a = student(0, { twinGroup: 'T1', twinMode: '분리', fix: 1 });
  b = student(1, { twinGroup: 'T1', twinMode: '분리', fix: 1 });
  assertValidationError([a, b], config(2), 'separated twins fixed to same class');

  a = student(0, { twinGroup: 'T1', twinMode: '같은 반', fix: 1 });
  b = student(1, { twinGroup: 'T1', twinMode: '같은 반', fix: 2 });
  assertValidationError([a, b], config(2), 'together twins fixed to different classes');

  a = student(0, { twinGroup: 'T1', twinMode: '같은 반' });
  b = student(1, { twinGroup: 'T1', twinMode: '같은 반' });
  a.sepIds = [b.id];
  assertValidationError([a, b], config(2), 'twin together conflicts with direct separation');
});

test('rbValidate emits a non-fatal warning for each warning category', function () {
  var cases = [
    { label: 'missing gender', students: [student(0, { gender: '' })] },
    { label: 'missing level', students: [student(0, { level: '' })] },
    { label: 'unknown type tag', students: [student(0, { types: ['목록에 없음'] })] },
    { label: 'unknown strength tag', students: [student(0, { strengths: ['목록에 없음'] })] },
    { label: 'unknown need tag', students: [student(0, { needs: ['목록에 없음'] })] },
    { label: 'duplicate name', students: [student(0, { name: '동명이인' }), student(1, { name: '동명이인' })] },
    { label: 'singleton twin group', students: [student(0, { twinGroup: '오타 묶음', twinMode: '' })] }
  ];
  cases.forEach(function (item) {
    var result = Core.rbValidate(item.students, config(2));
    assert.equal(result.errors.length, 0, item.label + ' is a warning, not a fatal error');
    assert.ok(result.warnings.length > 0, item.label + ' should be reported');
    result.warnings.forEach(function (warning) {
      assert.ok(warning.kind);
      assert.ok(warning.who !== undefined);
      assert.ok(warning.msg);
    });
  });
});

test('RB constraint penalties match the contract', function () {
  assert.equal(Core.RB.SEP_PENALTY, 1000);
  assert.equal(Core.RB.TOGETHER_PENALTY, 300);
  assert.equal(Core.RB.DUPNAME_PENALTY, 30);
});

test('rbAssignCore separates feasible direct and default twin-separation pairs', function () {
  var students = [
    student(0), student(1), student(2), student(3),
    student(4, { twinGroup: 'T1', twinMode: '' }),
    student(5, { twinGroup: 'T1', twinMode: '' }),
    student(6), student(7)
  ];
  students[0].sepIds = [students[1].id];
  var opts = options(4, seeded(123), 3000, 2);
  var result = Core.rbAssignCore(students, opts);
  assert.equal(result.cls.length, students.length);
  assert.ok(result.cls.every(function (cls) { return cls >= 1 && cls <= 4; }));
  assert.equal(result.unknownSep.length, 0);
  assert.equal(result.violations.filter(function (v) {
    return v.type === 'sep' || v.type === 'twinSep';
  }).length, 0);
});

test('rbAssignCore preserves fixed class assignments', function () {
  var students = [student(0, { fix: 2 }), student(1), student(2), student(3)];
  var result = Core.rbAssignCore(students, options(2, seeded(27), 1000, 2));
  assert.equal(result.cls[0], 2);
});

test('rbAssignCore satisfies a feasible same-class wish and reports unavoidable duplicate-name violation', function () {
  var students = [
    student(0), student(1),
    student(2, { twinGroup: 'T2', twinMode: '같은 반' }),
    student(3, { twinGroup: 'T2', twinMode: '같은 반' })
  ];
  students.forEach(function (s) { s.gender = ''; s.level = ''; s.cur = 0; });
  students[0].togIds = [students[1].id];
  var result = Core.rbAssignCore(students, options(2, seeded(5), 1000, 1));
  assert.equal(result.violations.filter(function (v) { return v.type === 'together'; }).length, 0);
  assert.equal(result.violations.filter(function (v) { return v.type === 'twinTogether'; }).length, 0);

  var duplicates = [
    student(0, { name: '같은이름' }),
    student(1, { name: '같은이름' })
  ];
  duplicates.forEach(function (s) { s.gender = ''; s.level = ''; s.cur = 0; });
  result = Core.rbAssignCore(duplicates, options(1, seeded(9), 0, 1));
  assert.equal(result.violations.filter(function (v) { return v.type === 'dupName'; }).length, 1);
});

function featureValues(s, w) {
  var out = {};
  function add(key, weight, value) {
    if (weight && value) out[key] = { weight: weight, value: value };
  }
  if (s.gender) add('gender:' + s.gender, w['성별'], 1);
  if (s.level) add('level:' + s.level, w['학업성취'], 1);
  s.types.forEach(function (tag) { add('type:' + tag, w['성향'], 1 / s.types.length); });
  s.strengths.forEach(function (tag) { add('strength:' + tag, w['강점'], 1 / s.strengths.length); });
  s.needs.forEach(function (tag) { add('need:' + tag, w['지원필요점'], 1); });
  Object.keys(s.flags).forEach(function (flag) {
    if (s.flags[flag]) add('flag:' + flag, w[flag], 1);
  });
  if (s.cur) add('previous:' + s.cur, w['이전반 고르게'], 1);
  return out;
}

function oracleCost(students, assignment, k, w) {
  var feats = students.map(function (s) { return featureValues(s, w); });
  var totals = {};
  var counts = [];
  var c;
  for (c = 0; c < k; c++) counts.push({});
  feats.forEach(function (map, i) {
    Object.keys(map).forEach(function (key) {
      var item = map[key];
      totals[key] = (totals[key] || 0) + item.value;
      counts[assignment[i]][key] = (counts[assignment[i]][key] || 0) + item.value;
    });
  });
  var total = 0;
  Object.keys(totals).forEach(function (key) {
    var example;
    for (var i = 0; i < feats.length && !example; i++) example = feats[i][key];
    var cap = Math.floor(students.length / k);
    var rem = students.length % k;
    for (var cls = 0; cls < k; cls++) {
      var classCap = cap + (cls < rem ? 1 : 0);
      var target = totals[key] * classCap / students.length;
      var d = (counts[cls][key] || 0) - target;
      total += example.weight * d * d;
    }
  });
  return total;
}

function fullRecomputeAndDeltaTests(students, initial, k, w, rng) {
  var assignment = initial.slice();
  var moveCount = 100;
  for (var step = 0; step < moveCount; step++) {
    var fromIndex = Math.floor(rng() * students.length);
    var toClass = Math.floor(rng() * k);
    if (toClass === assignment[fromIndex]) toClass = (toClass + 1) % k;
    var before = oracleCost(students, assignment, k, w);
    var values = featureValues(students[fromIndex], w);
    var counts = [];
    for (var c = 0; c < k; c++) counts.push({});
    students.forEach(function (s, i) {
      var map = featureValues(s, w);
      Object.keys(map).forEach(function (key) {
        counts[assignment[i]][key] = (counts[assignment[i]][key] || 0) + map[key].value;
      });
    });
    var formulaDelta = 0;
    Object.keys(values).forEach(function (key) {
      var v = values[key].value;
      var weight = values[key].weight;
      var fromCap = Math.floor(students.length / k) + (assignment[fromIndex] < students.length % k ? 1 : 0);
      var toCap = Math.floor(students.length / k) + (toClass < students.length % k ? 1 : 0);
      var fromTarget = (students.reduce(function (sum, s) { return sum + (featureValues(s, w)[key] ? featureValues(s, w)[key].value : 0); }, 0) * fromCap) / students.length;
      var toTarget = (students.reduce(function (sum, s) { return sum + (featureValues(s, w)[key] ? featureValues(s, w)[key].value : 0); }, 0) * toCap) / students.length;
      var fromBefore = (counts[assignment[fromIndex]][key] || 0) - fromTarget;
      var toBefore = (counts[toClass][key] || 0) - toTarget;
      formulaDelta += weight * (
        (fromBefore - v) * (fromBefore - v) - fromBefore * fromBefore +
        (toBefore + v) * (toBefore + v) - toBefore * toBefore
      );
    });
    assignment[fromIndex] = toClass;
    var after = oracleCost(students, assignment, k, w);
    assert.ok(Math.abs((after - before) - formulaDelta) < 1e-7, 'incremental delta must match full recomputation at move ' + step);
  }
  return assignment;
}

test('1/m multi-tag incremental delta matches full recomputation for 100 moves; engine and evaluator costs agree', function () {
  var w = weights();
  w['성향'] = 6;
  w['강점'] = 4;
  w['지원필요점'] = 3;
  var students = [];
  for (var i = 0; i < 12; i++) {
    var s = student(i);
    s.gender = '';
    s.level = '';
    s.cur = 0;
    s.types = i % 2 ? ['리더형', '예민·감성형'] : ['차분함'];
    s.strengths = i % 3 ? ['협동심', '책임감'] : ['창의성'];
    s.needs = i % 2 ? ['교우관계', '출결'] : ['주의 산만'];
    students.push(s);
  }
  var finalAssignment = fullRecomputeAndDeltaTests(students, [0, 1, 0, 1, 0, 1, 0, 1, 0, 1, 0, 1], 2, w, seeded(45));
  var assignedStudents = students.map(function (s, index) {
    var copy = student(index, s);
    copy.assigned = finalAssignment[index] + 1;
    return copy;
  });
  var opts = options(2, seeded(33), 500, 1);
  opts.weights = w;
  var evaluated = Core.rbEvaluate(assignedStudents, opts);
  assert.ok(Math.abs(evaluated.cost - oracleCost(students, finalAssignment, 2, w)) < 1e-6);

  var result = Core.rbAssignCore(students, opts);
  var forEvaluation = students.map(function (s, index) {
    var copy = student(index, s);
    copy.assigned = result.cls[index];
    return copy;
  });
  var finalScore = Core.rbEvaluate(forEvaluation, opts);
  assert.ok(Math.abs(result.cost - finalScore.cost) < 1e-6);
});

test('240 students / 8 classes: records Core runtime and returns complete valid assignments', function (t) {
  var students = [];
  for (var i = 0; i < 240; i++) {
    var s = student(i);
    s.cur = Math.floor(i / 30) + 1;
    s.no = (i % 30) + 1;
    s.id = s.cur + '-' + pad2(s.no);
    s.types = i % 3 ? ['리더형', '차분함'] : ['예민·감성형'];
    s.strengths = i % 4 ? ['협동심'] : ['책임감', '창의성'];
    s.needs = i % 5 ? [] : ['교우관계', '출결'];
    students.push(s);
  }
  var opts = options(8, seeded(240), 40000, 3);
  opts.weights = weights();
  opts.weights['성별'] = 5;
  opts.weights['학업성취'] = 4;
  opts.weights['성향'] = 3;
  opts.weights['강점'] = 1;
  opts.weights['지원필요점'] = 3;
  var start = Date.now();
  var result = Core.rbAssignCore(students, opts);
  var elapsed = Date.now() - start;
  t.diagnostic('Core.js 240 students / 8 classes / 40000 iterations x 3 restarts: ' + elapsed + ' ms (Node)');
  assert.equal(result.cls.length, 240);
  assert.ok(result.cls.every(function (cls) { return cls >= 1 && cls <= 8; }));
});

test('지원필요점이 서로 다른 학생도 "지원 학생 수"로 반마다 고르게 나뉜다', function () {
  for (var seed = 1; seed <= 6; seed++) {
    var students = [
      student(0, { needs: ['갈등 상황 중재'] }), student(1, { needs: ['활동 전환 안내'] }),
      student(2), student(3)
    ];
    var w = weights(); w['지원필요점'] = 3;
    var opts = options(2, seeded(seed), 800, 1); opts.weights = w;
    var res = Core.rbAssignCore(students, opts);
    assert.notEqual(res.cls[0], res.cls[1], 'seed ' + seed);
  }
});
