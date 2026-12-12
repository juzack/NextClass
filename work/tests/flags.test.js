'use strict';

var test = require('node:test');
var assert = require('node:assert/strict');
var fs = require('node:fs');
var vm = require('node:vm');
var path = require('node:path');
var Core = require('../Core.js');

function makeContext(files) {
  var sandbox = {};
  Object.keys(Core).forEach(function (key) { sandbox[key] = Core[key]; });
  sandbox.module = undefined;
  vm.createContext(sandbox);
  (files || ['Sheets.js']).forEach(function (f) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, '..', f), 'utf8'), sandbox, { filename: f });
  });
  return sandbox;
}

function seeded(seed) {
  return function () { seed = (seed * 1103515245 + 12345) % 2147483648; return seed / 2147483648; };
}

function students(n, special) {
  var out = [];
  for (var i = 0; i < n; i++) {
    var cur = Math.floor(i / 25) + 1;
    out.push({
      row: i + 2, id: cur + '-' + (i % 25 + 1), cur: cur, no: i % 25 + 1, name: '학생' + i,
      // 남학생이 많게 치우친 학년: 성별을 맞추려고 특수교육대상을 몰아넣을 유인이 생긴다
      gender: i % 5 < 3 ? '남' : '여', level: ['상', '중', '하'][i % 3],
      types: [], strengths: [], needs: [],
      flags: { '특수교육대상': special.indexOf(i) >= 0 },
      sepIds: [], togIds: [], togHardIds: [], twinGroup: '', twinMode: '', fix: 0, assigned: 0
    });
  }
  return out;
}

test('반마다 꼭 고루: 특수교육대상이 한 반에 2명 이상 몰리지 않는다(여러 시드)', function () {
  Core.rbSetFlags_(['특수교육대상']);
  var w = Core.rbDefaultWeightsMap_();
  assert.equal(w['특수교육대상'], Core.RB.STRICT_WEIGHT, '기본값에서 특수교육대상은 꼭 고루');
  for (var seed = 1; seed <= 8; seed++) {
    var st = students(150, [3, 4, 5, 40, 41]); // 5명, 6개 반 → 반당 최대 1명
    var res = Core.rbAssignCore(st, { k: 6, weights: w, iters: 20000, restarts: 1, rng: seeded(seed), flags: ['특수교육대상'] });
    var cnt = [0, 0, 0, 0, 0, 0];
    st.forEach(function (s, i) { if (s.flags['특수교육대상']) cnt[res.cls[i] - 1]++; });
    assert.ok(Math.max.apply(null, cnt) <= 1, 'seed ' + seed + ': ' + cnt.join(','));
  }
  Core.rbSetFlags_(Core.RB.DEFAULT_FLAGS.map(function (f) { return f[0]; }));
});

test('rbFlagColumnPlan_: 예전 이름·같은 자리 이름 바꾸기, 삭제, 추가', function () {
  var plan = Core.rbFlagColumnPlan_(['요주의', '개별화지도', '맞춤형학습지원', '특수교육대상', '다문화'],
    ['생활행동 지원필요', '개별화지도', '맞춤형학습지원', '특수교육대상', '다문화']);
  assert.deepEqual(plan, { renames: [['요주의', '생활행동 지원필요']], removes: [], adds: [] });

  plan = Core.rbFlagColumnPlan_(['A', 'B', 'C'], ['A', 'B2', 'C']);
  assert.deepEqual(plan, { renames: [['B', 'B2']], removes: [], adds: [] });

  plan = Core.rbFlagColumnPlan_(['A', 'B', 'C'], ['A', 'C', 'D', 'E']);
  assert.deepEqual(plan, { renames: [], removes: ['B'], adds: ['D', 'E'] });

  plan = Core.rbFlagColumnPlan_(['A', 'B'], ['A', 'B']);
  assert.deepEqual(plan, { renames: [], removes: [], adds: [] });
});

test('rbRosterHeaders_: 특성 자리를 설정 목록으로 바꾼다', function () {
  var h = Core.rbRosterHeaders_(['건강', '다문화']);
  var at = h.indexOf('지원필요점');
  assert.deepEqual(h.slice(at + 1, at + 4), ['건강', '다문화', '분리배정(학생ID)']);
  assert.equal(h.indexOf('생활행동 지원필요'), -1);
  assert.equal(Core.rbRosterHeaders_([]).indexOf('특수교육대상'), -1);
});

test('rbSettingsPlan_: 예전 시트의 요주의 가중치를 ②-1 표의 생활행동 지원필요로 옮기고 기타로 남기지 않는다', function () {
  var ctx = makeContext();
  var rows = [['반편성 설정', ''], ['현재 학년 반 수', 5], ['요주의', 9], ['특수교육대상', 4], ['다문화', 2], ['성별', 10]];
  var plan = ctx.rbSettingsPlan_(rows, [], []);
  var labels = plan.rows.map(function (r) { return r[0]; });
  assert.equal(labels.indexOf('요주의'), -1);
  assert.equal(labels.indexOf('기타 (직접 추가한 항목)'), -1);
  var t = JSON.parse(JSON.stringify(plan.flags));
  assert.deepEqual(t[0], ['특성 이름', '가중치 (0~10)', '반마다 꼭 고루']);
  assert.deepEqual(t[1], ['생활행동 지원필요', 9, false]);
  assert.deepEqual(t[2], ['맞춤형학습지원', 6, false]);
  assert.deepEqual(t[3], ['특수교육대상', 4, true]);
  assert.deepEqual(t[4], ['다문화', 2, false]);
  assert.equal(t.length, 21);
  // 사용자 표가 있으면 그대로(추가 항목 포함)
  var user = [['특성 이름', '가중치', '꼭'], ['다문화', 3, false], ['건강·안전', '', true]];
  var again = JSON.parse(JSON.stringify(ctx.rbSettingsPlan_(rows, [], user).flags));
  assert.deepEqual(again[1], ['다문화', 3, false]);
  assert.deepEqual(again[2], ['건강·안전', '', true]);
  var flags = JSON.parse(JSON.stringify(ctx.rbFlagsFromTable_(again)));
  assert.deepEqual(flags, [{ name: '다문화', weight: 3, strict: false }, { name: '건강·안전', weight: 5, strict: true }]);
});

test('rbAdjustPayload_ / rbAdjustCheck_: 조정 창 자료와 저장 전 검사', function () {
  var ctx = makeContext(['Sheets.js', 'Adjust.js']);
  var st = [
    { row: 2, id: '1-01', name: '가', gender: '남', level: '상', cur: 1, assigned: 2, fix: 0, flags: { '특수교육대상': true, '다문화': false }, types: [], strengths: [], needs: [], memo: '' },
    { row: 3, id: '1-02', name: '나', gender: '여', level: '', cur: 1, assigned: 0, fix: 9, flags: {}, types: ['리더형'], strengths: [], needs: [], memo: 'm' }
  ];
  var cfg = { k: 3, flags: [{ name: '특수교육대상', strict: true }, { name: '다문화', strict: false }] };
  var d = JSON.parse(JSON.stringify(ctx.rbAdjustPayload_(st, cfg, [{ i: 0, j: 1, type: 'sep', wantSame: false }, { i: 0, j: 1, type: 'dupName' }])));
  assert.equal(d.students[0].cls, 2);
  assert.equal(d.students[1].cls, 0);
  assert.equal(d.students[1].fix, 0, '범위를 벗어난 고정반은 0');
  assert.deepEqual(d.students[0].flags, ['특수교육대상']);
  assert.deepEqual(d.pairs, [{ a: 0, b: 1, type: 'sep', same: false }]);

  var roster = { '1-01': { row: 2, assigned: 2 }, '1-02': { row: 3, assigned: 1 } };
  assert.deepEqual(Array.from(ctx.rbAdjustCheck_([{ id: '1-01', from: 2, to: 3 }], roster, 3)), []);
  var bad = ctx.rbAdjustCheck_([{ id: '1-02', from: 0, to: 2 }, { id: '9-99', from: 1, to: 2 }, { id: '1-01', from: 2, to: 4 }], roster, 3);
  assert.equal(bad.length, 3);
});

test('rbHeaderRepairPlan_: A1이 "배"로 바뀌어 끝에 빈 학생ID 열이 생긴 경우를 되돌린다', function () {
  var ctx = makeContext();
  var heads = ['배', '현재반', '번호', '이름', '성별', '배정반', '학생ID'];
  var sample = [['1-01', '1', '1', '권0원', '남', '3', ''], ['1-02', '1', '2', '', '', '', ''], ['', '', '', '', '', '', '']];
  var plan = JSON.parse(JSON.stringify(ctx.rbHeaderRepairPlan_(heads, sample)));
  assert.deepEqual(plan, { rename: [{ col: 1, from: '배', to: '학생ID' }], remove: [7] });
  // 정상 제목이면 아무것도 하지 않는다
  var ok = JSON.parse(JSON.stringify(ctx.rbHeaderRepairPlan_(['학생ID', '현재반', '메모'], [['1-01', '1', '2-03']])));
  assert.deepEqual(ok, { rename: [], remove: [] });
});

test('지도필요점 → 지원필요점: 설정 목록 머리글·가중치와 학생명단 열 이름을 옮긴다', function () {
  var ctx = makeContext();
  var lists = [['성향 목록', '강점 목록', '지도필요점 목록'], ['활발', '운동', '교우관계']];
  while (lists.length < 21) lists.push(['', '', '']);
  var plan = ctx.rbSettingsPlan_([['지도필요점', 5], ['성별', 10]], lists, []);
  assert.equal(plan.lists[0][2], '지원필요점 목록');
  assert.equal(plan.lists[1][2], '교우관계', '항목은 자동으로 바꾸지 않는다');
  var row = plan.rows.filter(function (r) { return r[0] === '지원필요점'; })[0];
  assert.equal(row[1], 5);
  assert.equal(plan.rows.filter(function (r) { return r[0] === '지도필요점'; }).length, 0);

  var rp = JSON.parse(JSON.stringify(ctx.rbHeaderRepairPlan_(['학생ID', '지도필요점', '메모'], [['1-01', '', '']])));
  assert.deepEqual(rp.rename, [{ col: 2, from: '지도필요점', to: '지원필요점' }]);
});

test('rbExtraTags_: 설정 목록에 없는 태그를 처음 나온 순서로', function () {
  var ctx = makeContext();
  var st = [{ needs: ['교우관계', '과제 시작 안내'] }, { needs: ['출결', '교우관계'] }, {}];
  assert.deepEqual(Array.from(ctx.rbExtraTags_(st, 'needs', ['과제 시작 안내'])), ['교우관계', '출결']);
});

test('새 기본 목록: 열당 20개 이하, 중복 없음, 출결·건강 등 민감 항목 없음', function () {
  Object.keys(Core.RB.DEFAULT_LISTS).forEach(function (k) {
    var l = Core.RB.DEFAULT_LISTS[k];
    assert.ok(l.length <= 20, k);
    assert.equal(new Set(l).size, l.length, k);
  });
  var all = [].concat.apply([], Object.keys(Core.RB.DEFAULT_LISTS).map(function (k) { return Core.RB.DEFAULT_LISTS[k]; }));
  ['출결', '건강', '공격적 언행', '학습 부진', '정서 불안'].forEach(function (bad) {
    assert.ok(!all.some(function (t) { return t.indexOf(bad) >= 0; }), bad);
  });
});

test('rbScoresPresent_: 성적 열에 값이 하나라도 있어야 true', function () {
  var ctx = makeContext();
  var map = { '이름': 1, '국어': 2, '수학': 3, '영어': 4, '평균점수': 5, '성적상위(%)': 6 };
  assert.equal(ctx.rbScoresPresent_([['가', '', '', '', '', ''], ['나', '', '', '', '', '']], map), false);
  assert.equal(ctx.rbScoresPresent_([['가', '', '', '', '', ''], ['나', '', 85, '', '', '']], map), true);
  assert.equal(ctx.rbScoresPresent_([['가', '결시', '', '', '', '']], map), true);
});

test('학업성취 가중치 0이면 학업성취 미입력 경고를 내지 않는다', function () {
  function st(i, level) {
    return { row: i + 2, id: '1-0' + (i + 1), cur: 1, no: i + 1, name: '학생' + i, gender: '남', level: level,
      types: [], strengths: [], needs: [], flags: {}, sepIds: [], sepBad: [], togIds: [], togBad: [], fix: 0 };
  }
  var list = [st(0, ''), st(1, '')];
  var on = Core.rbValidate(list, { k: 2, weights: { '학업성취': 6 } });
  var off = Core.rbValidate(list, { k: 2, weights: { '학업성취': 0 } });
  assert.equal(on.warnings.filter(function (w) { return w.kind === '학업성취 미입력'; }).length, 2);
  assert.equal(off.warnings.filter(function (w) { return w.kind === '학업성취 미입력'; }).length, 0);
});

test('rbLevelByCurrentClass_: 학년 비율에서 15%p 이상 벗어난 반을 표시', function () {
  var students = [];
  function add(cur, level, n) { for (var i = 0; i < n; i++) students.push({ cur: cur, level: level }); }
  add(1, '상', 3); add(1, '중', 4); add(1, '하', 3);   // 30/40/30
  add(2, '상', 8); add(2, '중', 2); add(2, '하', 0);   // 상이 많은 반
  add(3, '상', 0); add(3, '중', 2); add(3, '하', 8); add(3, '', 2);   // 하가 많은 반
  var r = Core.rbLevelByCurrentClass_(students, 3);
  assert.equal(r.rows[0].flags.length, 0);
  assert.ok(r.rows[1].flags.length > 0);
  assert.equal(r.rows[2].blank, 2);
  assert.equal(r.totalN, 30);
});

test('설정: 예전 구역 제목 "④ 성적 가져오기"는 기타 항목으로 남기지 않는다', function () {
  var ctx = makeContext();
  var plan = ctx.rbSettingsPlan_([['④ 성적 가져오기', ''], ['학업수준', 5], ['학업 상 비율(%)', 25]], [], []);
  var keys = plan.rows.map(function (r) { return r[0]; });
  assert.equal(keys.indexOf('④ 성적 가져오기'), -1);
  assert.equal(plan.rows.filter(function (r) { return r[0] === '학업성취'; })[0][1], 5);
  assert.equal(plan.rows.filter(function (r) { return r[0] === '친절한 통지표 사용'; })[0][1], '사용 안 함');
});

test('설정 편집 분류: 구조 설정만 초기 설정 필요, 통지표 사용은 즉시 반영', function () {
  var ctx = makeContext();
  assert.equal(ctx.rbSettingsEditKind_('새 학년 반 수', 6, 2), 'struct');
  assert.equal(ctx.rbSettingsEditKind_('명단 칸 수(반당)', 8, 2), 'struct');
  assert.equal(ctx.rbSettingsEditKind_('', 12, 9), 'struct');          // 체크박스 특성 이름
  assert.equal(ctx.rbSettingsEditKind_('', 12, 10), '');               // 특성 가중치: 바로 반영
  assert.equal(ctx.rbSettingsEditKind_('성별', 14, 2), '');             // 균형 가중치: 바로 반영
  assert.equal(ctx.rbSettingsEditKind_('친절한 통지표 사용', 24, 2), 'report');
  var a = ctx.rbStructSig_({ curK: 6, k: 7, rowsPerClass: 25, flags: [{ name: '다문화' }] });
  var b = ctx.rbStructSig_({ curK: 6, k: 6, rowsPerClass: 25, flags: [{ name: '다문화' }] });
  assert.notEqual(a, b);
});

test('설정 상태 칸 색과 확인 대용 ui', function () {
  var ctx = makeContext();
  assert.equal(ctx.rbStatusColor_('초기 설정 필요'), '#f6b26b');
  assert.equal(ctx.rbStatusColor_('최신'), '#b6d7a8');
  assert.equal(ctx.rbStatusColor_('입력 오류 — 배정 중단'), '#f4cccc');
  assert.equal(ctx.rbStatusColor_('확인 필요'), '#fff2cc');
  assert.equal(ctx.rbStatusColor_(''), null);
  var box = {};
  var ui = ctx.rbConfirmUi_(false, box);
  assert.notEqual(ui.alert('제목', '지울까요?', ui.ButtonSet.YES_NO), ui.Button.YES);
  assert.equal(box.msg, '지울까요?');
  assert.equal(ctx.rbConfirmUi_(true, {}).alert('t', 'm'), 'YES');
  assert.equal(ctx.RB_SETUP_STEPS.length, 6);
});
