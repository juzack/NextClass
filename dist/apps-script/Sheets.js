/* =========================== 메뉴 =========================== */

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('반편성')
    .addItem('⚙ ① 초기 설정 (처음 / 설정 바꾼 뒤)', 'rbSetupDialog')
    .addSeparator()
    .addItem('▶ ② 자동 반 배정 실행', 'rbAssignDialog')
    .addItem('✋ ③ 배정 조정 창 (협의하며 옮기기·맞바꾸기)', 'rbOpenAdjustDialog')
    .addItem('↻ ④ 현황·새반명단·점검 새로고침', 'rbRefreshAll')
    .addSeparator()
    .addSubMenu(rbUseReport_(SpreadsheetApp.getActive()) ? ui.createMenu('📥 통지표로 학업성취 채우기')
      .addItem('드라이브 폴더에서 가져오기', 'rbImportReports')
      .addItem('파일 올려서 가져오기', 'rbOpenReportUpload')
      .addItem('이름 불일치 줄을 통지표 이름으로 바꾸기', 'rbReplaceMismatchedNames')
      : ui.createMenu('📥 통지표 (꺼져 있음)')
      .addItem('친절한 통지표를 쓰는 학교: [설정] ④에서 "사용"으로 바꾼 뒤 ① 초기 설정', 'rbExplainReportOff'))
    .addSubMenu(ui.createMenu('🔗 관계 묶음 편집')
      .addItem('넓은 창 (권장)', 'rbOpenRelationDialog')
      .addItem('사이드바', 'rbOpenRelationSidebar'))
    .addItem('📊 현재 배정 점수 보기', 'rbEvaluateCurrent')
    .addSeparator()
    .addSubMenu(ui.createMenu('↩ 되돌리기·지우기')
      .addItem('이전 배정 복원', 'rbRestoreLastBackup')
      .addItem('배정 결과(배정반·새번호) 지우기 (주의)', 'rbClearAssignment')
      .addItem('통지표 자료 지우기 (점수·원자료, 처음 상태로)', 'rbClearReportData'))
    .addSubMenu(ui.createMenu('🧪 연습')
      .addItem('가상 데이터로 시험해 보기', 'rbFillDemo')
      .addItem('가상 데이터 지우기', 'rbClearDemo'))
    .addToUi();
}

function onEdit(e) {
  if (e && e.range && e.range.getSheet().getName() === RB.SHEET.SETTINGS) { rbOnSettingsEdit_(e); return; }
  if (!e || !e.range || e.range.getSheet().getName() !== RB.SHEET.ROSTER) return;
  var sh = e.range.getSheet();
  var ss = e.source || SpreadsheetApp.getActive();
  // 이름 열만 지운 경우: 그 줄의 성별·학업성취·특성 등 다른 입력도 비운다(다른 열과 함께 붙여넣은 편집은 건드리지 않음)
  var nameCol = rbHeaderMap_(sh)['이름'];
  if (nameCol && e.range.getColumn() === nameCol && e.range.getLastColumn() === nameCol && e.range.getRow() >= 2) {
    rbLoadFlagNames_(ss);
    var cleared = rbClearRowsWithoutName_(sh, e.range.getRow(), e.range.getNumRows());
    if (cleared) {
      rbWriteSetting_(ss, '상태', '새로고침 필요');
      ss.toast('이름을 지운 ' + cleared + '줄의 성별·학업성취·특성 등 다른 입력도 비웠습니다. 되돌리려면 Ctrl+Z.', '반편성', 6);
      return;
    }
  }
  var assignedCol = rbCol_('배정반', sh);
  if (e.range.getColumn() <= assignedCol && e.range.getLastColumn() >= assignedCol) {
    rbWriteSetting_(ss, '상태', '새로고침 필요');
  }
}

/* =========================== 초기 설정 =========================== */

/*
 * ① 초기 설정은 6단계로 나뉜다. 메뉴는 진행 창(rbSetupDialog)을 열고, 창이 rbSetupStep(1..6)을 차례로 부른다.
 * 단계가 나뉘어 있어 진행 막대가 실제 단계와 맞고, 한 번의 실행 시간 제한에도 덜 걸린다.
 * rbSetup()은 창 없이 같은 단계를 이어서 실행한다(자동 배정·가상 데이터에서 사용).
 */
var RB_SETUP_STEPS = ['사용안내·설정 탭 정리', '학생명단 열 점검 (체크박스 특성·제목 줄)', '학생명단 줄 수·열 맞추기',
  '드롭다운·체크박스·강조 서식 적용', '반별현황 만들기', '탭 색·순서 정리'];

/** 확인 창 대신 메시지를 받아 두는 ui. confirmed면 [예]로 답한다. */
function rbConfirmUi_(confirmed, box) {
  return {
    ButtonSet: { YES_NO: 'YES_NO', OK: 'OK' }, Button: { YES: 'YES', NO: 'NO' },
    alert: function (title, msg) { box.msg = msg === undefined ? title : msg; return confirmed ? 'YES' : 'NO'; }
  };
}

/** 한 단계 실행. {ok, notes} / {ok:false, confirm} (예·아니요가 필요) / {ok:false, msg} (멈춤) */
function rbSetupStep_(n, confirmed) {
  var ss = SpreadsheetApp.getActive();
  var notes = [];
  var cfg;
  if (n === 1) {
    var hadReportKey = rbSettingKeyExists_(ss, RB_REPORT_KEY);
    rbEnsureGuide_(ss);
    var settingsSheet = rbEnsureSettings_(ss);
    rbEnsureSettingRows_(settingsSheet);
    // 이 설정이 생기기 전에 통지표를 이미 가져온 시트는 "사용"으로 이어 간다
    if (!hadReportKey && rbHasScores_(ss)) rbWriteSetting_(ss, RB_REPORT_KEY, '사용');
  } else if (n === 2) {
    cfg = rbReadSettings_(ss);
    var roster = ss.getSheetByName(RB.SHEET.ROSTER);
    var repaired = roster ? rbRepairRosterHeaders_(roster) : [];
    if (repaired.length) notes.push('학생명단 제목 고침: ' + repaired.join(', '));
    var box = {};
    var sync = rbSyncFlagColumns_(ss, cfg.flags, rbConfirmUi_(!!confirmed, box));
    if (!sync.ok) return box.msg && !confirmed ? { ok: false, confirm: box.msg } : { ok: false, msg: sync.msg };
    if (sync.msg) notes.push(sync.msg);
  } else if (n === 3) {
    cfg = rbReadSettings_(ss);
    rbEnsureRoster_(ss, cfg);
    if (!rbApplyScoreVisibility_(ss)) notes.push('통지표 기능 꺼짐: 성적 열·관련 설정을 숨겼습니다. 학업성취는 담임이 직접 판단해 입력합니다.');
  } else if (n === 4) {
    rbApplyRosterValidation_(ss, rbReadSettings_(ss));
  } else if (n === 5) {
    rbBuildDashboard_(ss, rbReadSettings_(ss));
    rbEnsureSheet_(ss, RB.SHEET.NEWLIST);
    rbEnsureSheet_(ss, RB.SHEET.CHECK);
  } else if (n === 6) {
    rbStyleTabs_(ss);
    // 기본 'Sheet1'/'시트1' 이 비어 있으면 정리
    ['Sheet1', '시트1'].forEach(function (name) {
      var s = ss.getSheetByName(name);
      if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
    });
    ss.setActiveSheet(ss.getSheetByName(RB.SHEET.ROSTER));
    try { onOpen(); } catch (e) {} // 통지표 사용 여부에 맞춰 메뉴 다시 그림
    cfg = rbReadSettings_(ss);
    rbSaveStructSig_(cfg);
    rbMarkSetupNeeded_(ss, false);
    if (Number((cfg.weights || {})['학업성취']) === 0) notes.push('학업성취 가중치 0: 학업성취를 고려하지 않습니다.');
  }
  return { ok: true, notes: notes };
}

/** 진행 창에서 부르는 단계 실행 (google.script.run은 _로 끝나는 함수를 부를 수 없다) */
function rbSetupStep(n, confirmed) { return rbSetupStep_(Number(n), !!confirmed); }

function rbProgressDialog_(mode, title, height) {
  var t = HtmlService.createTemplateFromFile('ProgressDialog');
  t.mode = mode;
  t.setupSteps = JSON.stringify(RB_SETUP_STEPS);
  SpreadsheetApp.getUi().showModalDialog(t.evaluate().setWidth(460).setHeight(height), title);
}

function rbSetupDialog() { rbProgressDialog_('setup', '⚙ ① 초기 설정', 400); }

/** 창 없이 ① 초기 설정 (토스트로 진행 표시). 멈추면 false. */
function rbSetup() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var notes = [];
  for (var n = 1; n <= RB_SETUP_STEPS.length; n++) {
    ss.toast(RB_SETUP_STEPS[n - 1] + '…  (' + n + '/' + RB_SETUP_STEPS.length + ' 단계, 끝나면 완료 알림이 뜹니다)', '⚙ 초기 설정 진행 중', -1);
    var r = rbSetupStep_(n, false);
    if (!r.ok && r.confirm) {
      if (ui.alert('체크박스 열 지우기', r.confirm, ui.ButtonSet.YES_NO) === ui.Button.YES) r = rbSetupStep_(n, true);
      else r = { ok: false, msg: '체크박스 열을 지우지 않고 초기 설정을 멈췄습니다.' };
    }
    if (!r.ok) { ss.toast('초기 설정을 멈췄습니다.', '반편성', 5); ui.alert(r.msg); return false; }
    notes = notes.concat(r.notes || []);
  }
  ss.toast(['학생명단에 이름과 특성을 입력하세요.'].concat(notes).join('\n'), '✅ 초기 설정 완료', 10);
  return true;
}

/* ── 설정 상태 표시: 상태 칸 색 + [설정] 맨 위 안내 줄 + 설정 탭 색 ── */
var RB_SETTINGS_BANNER = '⚠ 초기 설정 필요 — 반 수·명단 칸 수·체크박스 특성이 바뀌었습니다. [반편성] → ① 초기 설정을 누르세요. (잊어도 ② 자동 배정 때 먼저 적용합니다)';

/** 상태 값에 맞는 칸 색. 순수 함수. */
function rbStatusColor_(value) {
  var v = String(value || '');
  if (v === '초기 설정 필요') return '#f6b26b';
  if (v === '최신') return '#b6d7a8';
  if (v.indexOf('오류') >= 0) return '#f4cccc';
  if (v) return '#fff2cc';
  return null;
}

function rbMarkSetupNeeded_(ss, on) {
  var sh = ss.getSheetByName(RB.SHEET.SETTINGS);
  if (!sh) return;
  if (on) rbWriteSetting_(ss, '상태', '초기 설정 필요');
  else if (rbReadSettings_(ss).status === '초기 설정 필요') rbWriteSetting_(ss, '상태', '새로고침 필요');
  var top = sh.getRange(1, 1, 3, 1).getValues();
  for (var r = 0; r < top.length; r++) {
    var v = String(top[r][0] || '');
    if (v !== RB_SETTINGS_SUB && v !== RB_SETTINGS_BANNER) continue;
    var cell = sh.getRange(r + 1, 1);
    if (on) cell.setValue(RB_SETTINGS_BANNER).setBackground('#f6b26b').setFontColor('#7f2704').setFontWeight('bold');
    else cell.setValue(RB_SETTINGS_SUB).setBackground('#deeaf6').setFontColor('#1f4e79').setFontWeight('normal');
    break;
  }
  if (on) sh.setTabColor('#e69138'); else rbStyleTab_(sh);
}

/*
 * 통지표 성적은 가져왔을 때만 보인다. 학생명단 성적 열(국어~성적상위%)에 값이 하나라도 있으면 표시,
 * 없으면 학생명단 성적 열과 [설정]의 성적 관련 줄(점수 고르게·성적 가져오기)을 숨긴다.
 * ① 초기 설정과 ④ 새로고침(통지표 가져오기 뒤에도 불림) 때 다시 맞춘다.
 */
var RB_SCORE_COLS = RB.SCORE_SUBJECTS.concat(['평균점수', '성적상위(%)']);
var RB_SCORE_SETTING_KEYS = ['점수 고르게', '학업 상 비율(%)', '학업 하 비율(%)', '통지표 폴더 주소'];
var RB_REPORT_KEY = '친절한 통지표 사용';

/** [설정] '친절한 통지표 사용'이 "사용"인지. 메뉴(onOpen)에서도 부르므로 가볍게 읽는다. */
function rbUseReport_(ss) {
  try {
    var set = ss.getSheetByName(RB.SHEET.SETTINGS);
    if (!set || set.getLastRow() < 1) return false;
    var vals = set.getRange(1, 1, set.getLastRow(), 2).getDisplayValues();
    for (var i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === RB_REPORT_KEY) return String(vals[i][1]).trim() === '사용';
  } catch (e) {}
  return false;
}

function rbSettingKeyExists_(ss, key) {
  var set = ss.getSheetByName(RB.SHEET.SETTINGS);
  if (!set || set.getLastRow() < 1) return false;
  return set.getRange(1, 1, set.getLastRow(), 1).getDisplayValues().some(function (r) { return String(r[0]).trim() === key; });
}

function rbExplainReportOff() {
  SpreadsheetApp.getUi().alert('통지표 기능이 꺼져 있습니다',
    '「친절한 통지표」를 쓰는 학교만 켜는 기능입니다.\n[설정] ④ 친절한 통지표 → "사용"으로 바꾸고 ① 초기 설정을 누르면, 통지표 점수로 학업성취를 미리 채우는 메뉴와 성적 열이 나타납니다.\n\n쓰지 않는 학교는 담임이 학업성취(상·중·하)를 직접 판단해 입력하면 됩니다. 입력한 인원 그대로 반마다 고르게 나눕니다.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * 메뉴: 통지표 자료 지우기 — 학생명단 점수 열, [통지표원자료], 통지표 폴더 주소를 지우고 '사용 안 함'으로 되돌린다.
 * 통지표로 채운 학업성취는 물어본 뒤 지운다(담임이 고친 값은 남김). 이름은 그대로 둔다.
 */
function rbClearReportData() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  if (!sh) return;
  var ans = ui.alert('통지표 자료 지우기',
    '학생명단의 국어·수학·영어·평균점수·성적상위(%)와 [통지표원자료] 탭, 통지표 폴더 주소를 지우고 통지표 기능을 끕니다. 이름·성별·특성·관계·배정은 그대로입니다.\n\n통지표로 채운 학업성취(상·중·하)도 지울까요?\n예: 지움 (담임이 고친 값은 남김)\n아니요: 학업성취는 그대로 둠',
    ui.ButtonSet.YES_NO_CANCEL);
  if (ans === ui.Button.CANCEL || ans === ui.Button.CLOSE) return;
  var map = rbHeaderMap_(sh), last = sh.getLastRow();
  var n = Math.max(last - 1, 1);
  var clearedLevels = 0;
  var raw = ss.getSheetByName('통지표원자료');
  if (ans === ui.Button.YES && raw && raw.getLastRow() >= 4 && map['학업성취']) {
    var rawVals = raw.getRange(4, 1, raw.getLastRow() - 3, 12).getValues();
    var auto = {};
    for (var i = 0; i < rawVals.length; i++) {
      var c = parseInt(rawVals[i][0], 10), no = parseInt(rawVals[i][1], 10);
      if (!c || !no) break;
      auto[c + '-' + no] = String(rawVals[i][11] || '').trim();
    }
    var vals = sh.getRange(2, 1, n, sh.getLastColumn()).getValues();
    var lv = vals.map(function (r) {
      var key = parseInt(r[map['현재반'] - 1], 10) + '-' + parseInt(r[map['번호'] - 1], 10);
      var cur = String(r[map['학업성취'] - 1] || '').trim();
      if (cur && auto[key] === cur) { clearedLevels++; return ['']; }
      return [r[map['학업성취'] - 1]];
    });
    sh.getRange(2, map['학업성취'], n, 1).setValues(lv);
  }
  RB_SCORE_COLS.forEach(function (h) { if (map[h]) sh.getRange(2, map[h], n, 1).clearContent(); });
  if (raw) ss.deleteSheet(raw);
  try { rbWriteSetting_(ss, '통지표 폴더 주소', ''); } catch (e) {}
  try { rbWriteSetting_(ss, RB_REPORT_KEY, '사용 안 함'); } catch (e) {}
  rbRefreshAll();
  onOpen();
  ui.alert('통지표 자료를 지웠습니다' + (clearedLevels ? ' (통지표로 채운 학업성취 ' + clearedLevels + '명도 비움)' : '') +
    '.\n성적 열과 통지표 메뉴는 숨겨졌습니다. 학업성취는 담임이 직접 판단해 입력하세요.');
}

/** 명단 값(2행부터)에 성적이 하나라도 있는지. 순수 함수. */
function rbScoresPresent_(values, map) {
  var cols = RB_SCORE_COLS.map(function (h) { return map[h]; }).filter(function (c) { return c; });
  return (values || []).some(function (r) {
    return cols.some(function (c) { var v = r[c - 1]; return v !== '' && v !== null && v !== undefined; });
  });
}

function rbHasScores_(ss) {
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  if (!sh || sh.getLastRow() < 2) return false;
  return rbScoresPresent_(sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues(), rbHeaderMap_(sh));
}

function rbApplyScoreVisibility_(ss) {
  var has = rbUseReport_(ss);
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  if (sh) {
    var map = rbHeaderMap_(sh);
    RB_SCORE_COLS.forEach(function (h) {
      if (!map[h]) return;
      if (has) sh.showColumns(map[h]); else sh.hideColumns(map[h]);
    });
  }
  var set = ss.getSheetByName(RB.SHEET.SETTINGS);
  if (set && set.getLastRow() > 0) {
    var keys = set.getRange(1, 1, set.getLastRow(), 1).getDisplayValues();
    keys.forEach(function (r, i) {
      var key = String(r[0] || '').trim();
      if (RB_SCORE_SETTING_KEYS.indexOf(key) < 0) return;
      if (has) set.showRows(i + 1); else set.hideRows(i + 1);
    });
  }
  return has;
}

/*
 * 설정 변경 반영:
 *  - 가중치·반복 횟수·번호 방식·목록 항목 등은 실행 때 읽거나 드롭다운이 설정 칸을 참조하므로 원래 바로 반영된다.
 *  - '친절한 통지표 사용'은 고치는 즉시 성적 열 표시와 메뉴를 바꾼다(가벼움).
 *  - 구조 설정(반 수·명단 칸 수·체크박스 특성 이름)은 상태를 '초기 설정 필요'로 표시하고 알린다.
 *    ② 자동 배정은 마지막 ① 초기 설정 때의 구조(rbStructSig_)와 다르면 ①을 먼저 실행한다.
 */
var RB_STRUCT_KEYS = ['현재 학년 반 수', '새 학년 반 수', '명단 칸 수(반당)'];
var RB_SIG_PROP = 'rbSetupStructSig';

/** 구조 설정 서명. 순수 함수. */
function rbStructSig_(cfg) {
  return JSON.stringify([cfg.curK, cfg.k, cfg.rowsPerClass, (cfg.flags || []).map(function (f) { return f.name; })]);
}

function rbSaveStructSig_(cfg) {
  try { PropertiesService.getDocumentProperties().setProperty(RB_SIG_PROP, rbStructSig_(cfg)); } catch (e) {}
}

/** 설정 편집이 구조를 바꾸는지: 'struct' / 'report' / ''. 순수 함수(키 이름·열·행으로 판단). */
function rbSettingsEditKind_(key, row, col) {
  if (col === 2 && RB_STRUCT_KEYS.indexOf(key) >= 0) return 'struct';
  if (col === 2 && key === RB_REPORT_KEY) return 'report';
  if (col === 9 && row >= 11 && row <= 30) return 'struct'; // ②-1 체크박스 특성 이름
  return '';
}

function rbOnSettingsEdit_(e) {
  var ss = e.source || SpreadsheetApp.getActive();
  var sh = e.range.getSheet();
  var row = e.range.getRow(), col = e.range.getColumn();
  var key = String(sh.getRange(row, 1).getDisplayValue() || '').trim();
  var kind = rbSettingsEditKind_(key, row, col);
  if (e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) {
    if (col <= 9 && e.range.getLastColumn() >= 9 && e.range.getLastRow() >= 11 && row <= 30) kind = 'struct';
  }
  if (kind === 'report') {
    try {
      var has = rbApplyScoreVisibility_(ss);
      try { onOpen(); } catch (err) {}
      ss.toast(has ? '통지표 기능을 켰습니다. 메뉴 [📥 통지표로 학업성취 채우기]로 가져오세요. (메뉴가 안 바뀌었으면 새로고침 F5)'
                   : '통지표 기능을 껐습니다. 성적 열과 관련 설정을 숨겼습니다.', '반편성', 8);
    } catch (err) {}
  } else if (kind === 'struct') {
    try { rbMarkSetupNeeded_(ss, true); } catch (err) {}
    ss.toast('반 수·명단 칸 수·체크박스 특성이 바뀌었습니다. [반편성] → ① 초기 설정을 누르면 학생명단에 적용됩니다. (잊어도 ② 자동 배정 때 먼저 적용합니다)', '⚙ 초기 설정 필요', 10);
  }
}

function rbEnsureSheet_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); rbStyleTab_(sh); }
  return sh;
}

/*
 * 탭 색: 작업 참여 강도별
 *  초록 = 담임 모두 직접 입력 / 주황 = 담당자 설정 / 파랑 = 보고 협의(자동 생성) /
 *  보라 = 결과물(인계·확정) / 회색 = 기록·원자료 / 남색 = 안내
 * warn: 자동으로 다시 만들어지는 탭 → 직접 고치려 하면 경고(막지는 않음)
 */
var RB_TABS = [
  { name: '사용안내', color: '#1f4e79', role: '안내' },
  { name: '설정', color: '#f9ab00', role: '담당자 설정' },
  { name: '학생명단', color: '#34a853', role: '담임 입력' },
  { name: '반별현황', color: '#4285f4', role: '보고 협의', warn: true },
  { name: '배정점검', color: '#4285f4', role: '보고 협의', warn: true },
  { name: '새반명단', color: '#8e24aa', role: '결과물', warn: true },
  { name: '조정기록', color: '#9aa0a6', role: '기록' },
  { name: '통지표원자료', color: '#9aa0a6', role: '원자료', warn: true }
];
var RB_PROTECT_DESC = 'NextClass 자동 생성';

function rbTabInfo_(name) {
  for (var i = 0; i < RB_TABS.length; i++) if (RB_TABS[i].name === name) return RB_TABS[i];
  return null;
}

/** 탭 한 개에 색과(자동 생성 탭이면) 수정 경고를 건다. 여러 번 실행해도 경고가 쌓이지 않는다. */
function rbStyleTab_(sh) {
  var info = rbTabInfo_(sh.getName());
  if (!info || !sh.setTabColor) return;
  sh.setTabColor(info.color);
  if (info.warn && sh.protect) {
    var has = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET)
      .some(function (p) { return p.getDescription() === RB_PROTECT_DESC; });
    if (!has) sh.protect().setDescription(RB_PROTECT_DESC).setWarningOnly(true);
  }
}

/** 모든 반편성 탭에 색·경고를 적용하고 작업 순서대로 정렬한다(배정백업은 숨김 그대로). */
function rbStyleTabs_(ss) {
  var pos = 1;
  RB_TABS.forEach(function (info) {
    var sh = ss.getSheetByName(info.name);
    if (!sh) return;
    rbStyleTab_(sh);
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(pos++);
  });
  var roster = ss.getSheetByName(RB.SHEET.ROSTER);
  if (roster) {
    var has = roster.getProtections(SpreadsheetApp.ProtectionType.RANGE)
      .some(function (p) { return p.getDescription() === RB_PROTECT_DESC + ' 제목 줄'; });
    if (!has) roster.getRange('1:1').protect().setDescription(RB_PROTECT_DESC + ' 제목 줄').setWarningOnly(true);
  }
}

/**
 * 학생명단 제목 줄 손상 복구: 학생ID 제목이 지워지거나 바뀐 경우(예: A1이 '배') 학생ID 열을 찾아 제목을 되돌리고,
 * 그 때문에 오른쪽 끝에 새로 생긴 빈 기본 열(같은 제목이 앞에 이미 있는 빈 열)을 지운다. 반환: 고친 내용 목록
 */
function rbRepairRosterHeaders_(sh) {
  var fixed = [];
  var last = sh.getLastRow(), width = sh.getLastColumn();
  if (last < 1 || width < 1) return fixed;
  var heads = sh.getRange(1, 1, 1, width).getDisplayValues()[0].map(function (v) { return String(v || '').trim(); });
  var plan = rbHeaderRepairPlan_(heads, last > 1 ? sh.getRange(2, 1, Math.min(last - 1, 60), width).getDisplayValues() : []);
  plan.rename.forEach(function (r) { sh.getRange(1, r.col).setValue(r.to); fixed.push(r.from + '→' + r.to); });
  plan.remove.sort(function (a, b) { return b - a; }).forEach(function (col) {
    if (last > 1 && sh.getRange(2, col, last - 1, 1).getValues().some(function (r) { return r[0] !== '' && r[0] !== null; })) return;
    sh.deleteColumn(col);
    fixed.push(rbLetter_(col) + '열 빈 중복 열 삭제');
  });
  return fixed;
}

/** 제목 복구 계획(순수 함수). heads: 1행 제목, sample: 2행부터 몇 줄의 표시값 */
function rbHeaderRepairPlan_(heads, sample) {
  var known = {};
  RB.HEADERS.concat(RB.FLAGS, Object.keys(RB.LEGACY_HEADERS)).forEach(function (h) { known[h] = true; });
  var rename = [], remove = [];
  var idAt = heads.indexOf('학생ID');
  var rows = (sample || []).filter(function (r) { return r.some(function (v) { return String(v || '').trim() !== ''; }); });
  function looksLikeIds(col) {
    var vals = rows.map(function (r) { return String(r[col] || '').trim(); }).filter(function (v) { return v; });
    return vals.length > 0 && vals.every(function (v) { return /^\d+-\d{2}$/.test(v); });
  }
  // 학생ID 열 찾기: 알려지지 않은 제목이면서 값이 모두 '1-01' 꼴인 열(보통 A열)
  var candidate = -1;
  for (var c = 0; c < heads.length; c++) {
    if (known[heads[c]]) continue;
    if (looksLikeIds(c)) { candidate = c; break; }
  }
  Object.keys(RB.LEGACY_HEADERS).forEach(function (old) {
    var at = heads.indexOf(old);
    if (at >= 0 && heads.indexOf(RB.LEGACY_HEADERS[old]) < 0) rename.push({ col: at + 1, from: old, to: RB.LEGACY_HEADERS[old] });
  });
  if (candidate >= 0 && (idAt < 0 || !looksLikeIds(idAt))) {
    rename.push({ col: candidate + 1, from: heads[candidate] || '(빈 제목)', to: '학생ID' });
    if (idAt >= 0) remove.push(idAt + 1);
  }
  return { rename: rename, remove: remove };
}

function rbEnsureGuide_(ss) {
  var sh = ss.getSheetByName(RB.SHEET.GUIDE);
  if (!sh) sh = ss.insertSheet(RB.SHEET.GUIDE, 0);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear();
  sh.setConditionalFormatRules([]);

  var W = 4;
  var C = {
    navy: '#1f4e79', navyText: '#ffffff', sky: '#deeaf6', head: '#d9e2f3', zebra: '#f7f9fc',
    tip: '#e8f4ea', tipText: '#1e5631', warn: '#fdecea', warnText: '#8a1c12', note: '#fff8e1', line: '#c9d3e3'
  };
  var rows = [];
  var fmt = []; // {r, type, extra}
  function add(cells, type, extra) {
    var r = [];
    for (var i = 0; i < W; i++) r.push(cells[i] === undefined ? '' : cells[i]);
    rows.push(r);
    fmt.push({ r: rows.length, type: type, extra: extra || {} });
  }

  add(['NextClass 진급 반편성 도우미 사용 안내'], 'banner');
  add(['상단 메뉴 [반편성]에서 모든 기능을 실행합니다. 메뉴가 보이지 않으면 시트를 새로고침(F5)하세요.'], 'sub');
  add([], 'gap');
  add(['탭 색 안내'], 'section');
  add(['색', '탭', '누가 · 무엇을', ''], 'head');
  var tabLegend = [
    ['초록', '학생명단', '담임 모두 — 자기 반 학생 정보를 직접 입력하는 탭'],
    ['주황', '설정', '반편성 담당자 — 반 수·가중치·목록·체크박스 특성 설정'],
    ['파랑', '반별현황 · 배정점검', '학년 전체 — 보고 협의하는 탭 (새로고침 때 다시 만들어져 고치면 경고)'],
    ['보라', '새반명단', '결과물 — 새 담임 인계용 명단 (새로고침 때 다시 만들어짐)'],
    ['회색', '조정기록 · 통지표원자료', '기록 — 필요할 때만 확인'],
    ['', '학생명단 제목 색', '회색: 자동(학생ID·반·번호) / 노랑: 담임 입력 / 분홍: 관계 조건 / 연보라: 통지표 성적 / 초록: 배정 결과']
  ];
  var legStart = rows.length + 1;
  tabLegend.forEach(function (t) { add([t[0], t[1], t[2], ''], 'legend', { color: t[0] }); });
  var legEnd = rows.length;
  add([], 'gap');

  add(['빠른 시작  (처음 쓰는 경우)'], 'section');
  add(['① 초기 설정  ▶  연습 > 가상 데이터로 시험해 보기  ▶  ② 자동 반 배정 실행  ▶  ③ 배정 조정 창에서 확인·조정  ▶  연습 > 가상 데이터 지우기'], 'tip');
  add([], 'gap');

  add(['[반편성] 메뉴 설명'], 'section');
  add(['구분', '메뉴', '하는 일', '언제 쓰나요'], 'head');
  var menu = [
    ['기본', '① 초기 설정', '설정·학생명단·현황 탭을 만들고 빠진 열, 드롭다운, 체크박스를 갖춥니다. 이미 입력한 내용은 지우지 않습니다.', '처음 한 번, 설정(반 수·목록·명단 칸 수)을 바꾼 뒤'],
    ['기본', '② 자동 반 배정 실행', '입력을 검사하고, 문제가 없으면 이전 배정을 백업한 뒤 배정반·새번호를 만듭니다. 현황·새반명단·배정점검도 새로 만듭니다.', '학생 정보와 관계 입력을 마친 뒤'],
    ['기본', '③ 배정 조정 창', '반별로 학생 카드를 보여 주는 창입니다. 학생을 다른 반으로 끌어 놓으면 옮기고, 다른 반 학생 위에 놓으면 맞바꿉니다(클릭 두 번으로도 가능). 반별 구성과 위반이 바로 보이고, 저장하면 배정반을 바꾸고 [조정기록]에 남깁니다.', '자동 배정 뒤 학년 협의로 결과를 고칠 때'],
    ['기본', '④ 현황·새반명단·점검 새로고침', '학생명단의 [배정반] 기준으로 새번호·반별현황·새반명단·배정점검을 다시 만듭니다.', '배정반을 직접 고친 뒤 (상태: 새로고침 필요)'],
    ['기본', '현재 배정 점수 보기', '지금 배정의 균형 점수와 위반 건수를 보여 줍니다. 점수가 낮을수록 고릅니다.', '직접 고친 배정을 자동 배정과 비교할 때'],
    ['연습', '연습 > 가상 데이터로 시험해 보기', '이름이 "가상"으로 시작하는 연습용 학생을 채웁니다. 실제 이름이 있으면 실행하지 않습니다.', '사용법을 처음 익힐 때'],
    ['연습', '연습 > 가상 데이터 지우기', '이름이 "가상"으로 시작하거나 메모가 "가상 자료"인 줄을 비웁니다. (학생명단에서 이름 칸을 지우면 그 줄의 다른 입력도 함께 비워집니다)', '연습을 마친 뒤'],
    ['되돌리기', '되돌리기·지우기 > 배정 결과 지우기', '백업한 뒤 배정반·새번호만 지웁니다. 이름·특성은 그대로입니다.', '처음부터 다시 배정할 때'],
    ['되돌리기', '되돌리기·지우기 > 통지표 자료 지우기', '학생명단 점수 열·[통지표원자료]·폴더 주소를 지우고 통지표 기능을 끕니다. 통지표로 채운 학업성취도 지울지 묻습니다(담임이 고친 값은 남김).', '통지표를 쓰지 않기로 했을 때, 처음 상태로'],
    ['되돌리기', '되돌리기·지우기 > 이전 배정 복원', '가장 최근 백업(배정 직전 상태)으로 배정반·새번호를 되돌립니다.', '배정을 잘못 덮어썼을 때'],
    ['통지표', '통지표로 학업성취 채우기 > 드라이브 폴더에서', '「친절한 통지표」를 쓰는 학교만([설정] ④ 사용). 폴더의 통지표 엑셀을 읽어 빈 이름과 국어·수학·영어 점수, 평균, 학업성취(상·중·하) 제안을 채웁니다. 담임이 고친 학업성취는 다시 가져와도 유지됩니다.', '통지표를 한 폴더에 모아 둔 경우'],
    ['통지표', '통지표로 학업성취 채우기 > 파일 올려서', '통지표 파일 여러 개를 한꺼번에 골라 바로 읽습니다(드라이브 저장 안 함). 일부 반만 먼저 올려도 합쳐 계산합니다.', '한 사람이 파일을 모두 갖고 있는 경우'],
    ['통지표', '통지표로 학업성취 채우기 > 이름 불일치 줄 바꾸기', '가져오기 기록에 "이름 불일치"로 남은 줄(연습용 이름 등)을 통지표 이름으로 바꾸고, 그 줄의 다른 입력을 비운 뒤 성적을 다시 넣습니다. 바꾸기 전에 목록을 보여 주고 확인합니다.', '명단에 다른 이름이 남아 통지표가 반영되지 않았을 때'],
    ['관계', '관계 묶음 편집 > 넓은 창 / 사이드바', '학생을 클릭해 분리·같은 반(가능하면/필수)·쌍둥이 관계를 만들고, 고치고, 지웁니다. 시트 칸에 자동 입력됩니다.', '관계를 클릭으로 입력할 때 (넓은 창 권장)']
  ];
  var menuStart = rows.length + 1;
  menu.forEach(function (m) { add(m, 'menu', { cat: m[0] }); });
  var menuEnd = rows.length;
  add([], 'gap');

  add(['작업 순서'], 'section');
  add(['단계', '할 일', '자세히', ''], 'head');
  var steps = [
    ['1', '설정', '[설정]에서 반 수, 반당 최대 인원, 균형 가중치, 성향·강점·지원필요점 목록을 확인합니다. 가중치·목록 항목·번호 방식·통지표 사용은 고치는 즉시 반영됩니다. 반 수·명단 칸 수·체크박스 특성 이름을 바꾸면 ① 초기 설정을 누르세요(잊어도 ② 자동 배정 때 먼저 적용됩니다).'],
    ['2', '명단 만들기', '반별 명단을 복사해 [학생명단] 자기 반 구역의 이름 칸에 값만 붙여넣기(Ctrl+Shift+V) 합니다. 그냥 붙여넣으면 드롭다운·체크박스가 지워질 수 있습니다.\n■ 「친절한 통지표」를 쓰는 학교: [설정] ④를 "사용"으로 바꾸고 ① 초기 설정 → 📥 통지표로 학업성취 채우기를 하면 이름·점수·학업성취 제안이 한 번에 채워집니다.'],
    ['3', '학생 입력', '담임은 [학생명단]의 자기 반 구역에 이름·성별·학업성취·특성을 입력합니다. 성향·강점·지원필요점은 보통 1~3개(빈칸도 괜찮음, 쉼표 또는 다중 선택 드롭다운), 생활행동 지원필요·특수교육대상 등은 체크박스입니다(같은 학생에게 여러 칸 체크 가능).\n다중 선택 드롭다운: 성향 열 2행 칸 우클릭 > 데이터 확인 > 고급 옵션 > [여러 항목 선택 허용] 켜기 > ① 초기 설정 (강점·지원필요점도 같게)'],
    ['3-1', '학업성취 (담임 판단)', '교과 학습 전반의 성취와 수업 참여를 종합해 상·중·하로 정합니다(저학년은 읽기·쓰기·셈하기 예시). 정해진 비율에 맞출 필요는 없습니다. 담임이 판단한 인원 그대로 새 반마다 고르게 나눕니다. [배정점검] 아래 "현재 반별 학업성취 분포"는 협의 때 참고하는 표입니다.\n학업성취를 아예 고려하지 않으려면 [설정] ③ 균형 가중치의 학업성취를 0으로 두세요(미입력 경고도 사라짐).'],
    ['4', '관계', '분리배정 / 같은반희망(가능하면) / 같은반필수 칸에 상대 학생ID(예: 3-07)를 쉼표로 적거나 #A 같은 묶음 이름으로 묶습니다. 한쪽에만 적어도 양쪽에 적용됩니다.\n쌍둥이·형제: [쌍둥이·형제(묶음)]에 같은 이름, [쌍둥이·형제 배치]에서 분리/같은 반/상관없음. 꼭 보낼 반은 [고정반].'],
    ['5', '배정', '② 자동 반 배정 실행. 입력 오류가 있으면 배정하지 않고 [배정점검]에 이유를 보여 줍니다.'],
    ['6', '협의·수정', '[③ 배정 조정 창]에서 학생을 끌어 다른 반으로 옮기거나 두 학생을 맞바꿉니다. 반별 인원·성별·학업성취·체크박스 특성이 바로 다시 계산되고, 분리·필수 같은 반·고정반 위반이 표시됩니다. 협의 내용을 적고 저장하면 [조정기록]에 남고 결과 탭이 새로 만들어집니다.\n(학생명단 [배정반] 칸을 직접 고친 뒤 ④ 새로고침해도 됩니다.)'],
    ['7', '확정', '분리·필수 같은 반·쌍둥이·고정반 위반이 있으면 [새반명단]이 "초안"으로 남습니다. 불가피한 예외는 [설정]의 예외 승인 사유에 근거를 적습니다.']
  ];
  var stepStart = rows.length + 1;
  steps.forEach(function (st) { add([st[0], st[1], st[2], ''], 'step'); });
  var stepEnd = rows.length;
  add([], 'gap');

  add(['성향 · 강점 · 지원필요점 — 무엇을 고르나요'], 'section');
  add(['열', '', '고르는 기준', ''], 'head');
  var traitDefs = [
    ['성향', '수업에서 주로 관찰된 참여·작업 방식 (성격 유형이 아님). 예: 말로 생각 나누기, 생각 정리 후 참여, 의견 조율, 차근차근 확인'],
    ['강점', '학교 활동에서 실제로 확인된 기여·표현. 예: 읽고 내용 나누기, 수·규칙 탐색, 경청·배려, 어려워도 다시 시도'],
    ['지원필요점', '새 담임이 해 보면 도움이 된 구체적 지원 (문제 꼬리표가 아님). 예: 과제 단계 나누기, 갈등 상황 중재, 활동 전환 안내, 집중 환경 조정'],
    ['공통', '반복해서 관찰된 것만 보통 1~3개. 빈칸은 "특성 없음·지원 불필요"가 아닙니다. 진단명·가정 사정·출결·건강 사유는 적지 않습니다(필요하면 학교 인계 절차로).']
  ];
  var traitStart = rows.length + 1;
  traitDefs.forEach(function (d) { add([d[0], '', d[1], ''], 'def'); });
  var traitEnd = rows.length;
  add([], 'gap');

  add(['기본 목록 항목 자세히 — 이런 모습이 반복되면 고르세요'], 'section');
  var helpRanges = [];
  [['성향 목록', '성향'], ['강점 목록', '강점'], ['지원필요점 목록', '지원필요점']].forEach(function (pair) {
    add([pair[1] + ' 항목', '', '이런 모습이 반복되면  →  새 담임이 활용할 점', ''], 'head');
    var hs = rows.length;
    (RB.LIST_HELP[pair[0]] || []).forEach(function (h) { add([h[0], '', h[1] + '\n→ ' + h[2], ''], 'def'); });
    helpRanges.push([hs, rows.length]);
  });
  add(['※ [설정]에서 항목을 바꾸거나 추가하면 이 표는 바뀌지 않습니다(기본 목록 설명). 학교에서 만든 항목은 이 표처럼 "관찰된 모습 + 도움이 된 지원"으로 정의해 두면 담임 간 기준이 맞춰집니다.'], 'note');
  add([], 'gap');

  add(['체크박스 특성 (기본 항목)'], 'section');
  add(['항목', '', '뜻 (체크 기준)', ''], 'head');
  var flagDefs = [
    ['생활행동 지원필요', '생활·교우관계·안전 등에서 새 담임이 알고 지속적으로 지원해야 할 학생 (예전 이름: 요주의)'],
    ['개별화지도', '수업·과제·생활지도를 학생에 맞게 따로 조정해 주어야 하는 학생'],
    ['맞춤형학습지원', '기초학력 진단 등으로 학습지원대상학생으로 선정되어 보충·보정 지원을 받는 학생'],
    ['특수교육대상', '특수교육대상자로 선정된 학생. 기본으로 [반마다 꼭 고루]가 켜져 있어 한 반에 몰리지 않습니다 (특정 반이 필요하면 [고정반])'],
    ['다문화', '다문화가정 학생 (한국어·학교 적응에 도움이 된 지원은 지원필요점의 의사표현 지원·읽기·이해 지원 등으로 함께 남기세요)']
  ];
  var defStart = rows.length + 1;
  flagDefs.forEach(function (d) { add([d[0], '', d[1], ''], 'def'); });
  var defEnd = rows.length;
  add(['※ 같은 학생에게 여러 칸을 체크해도 됩니다. 항목은 [설정] ②-1 표에서 추가·삭제·이름 변경하고 ① 초기 설정을 누르면 학생명단 열이 맞춰집니다. 체크 칸은 새 담임 인계용 내부 자료이니 공유 범위에 주의하세요.'], 'note');
  add([], 'gap');

  add(['조건의 강도'], 'section');
  add(['반드시 지킴 (어기면 새반명단 확정 불가)', '', '분리배정, 같은반필수, 쌍둥이 분리/같은 반, 고정반', ''], 'strong');
  add(['가능하면 맞춤 (균형을 위해 어긋날 수 있음)', '', '같은반희망, 동명이인 분리, 성별·학업성취·특성·이전 반·점수대 균형', ''], 'soft');
  add([], 'gap');

  add(['※ [반별현황]·[새반명단]·[배정점검]은 새로고침 때 다시 만들어집니다. 메모는 다른 탭에 적으세요.'], 'note');
  add(['※ 학생 개인정보와 성적이 담겨 있습니다. 시트와 통지표 폴더는 학년 담임에게만 공유하고, "링크가 있는 모든 사용자" 공유는 쓰지 마세요.'], 'warn');

  // 값 쓰기
  var all = sh.getRange(1, 1, rows.length, W);
  all.setValues(rows);
  all.setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle').setWrap(true).setFontColor('#202124');

  var catColor = { '기본': '#dbe8fb', '연습': '#e6f4ea', '되돌리기': '#fef3e0', '성적': '#f3e8fd', '관계': '#fce8f3' };
  fmt.forEach(function (f) {
    var row = sh.getRange(f.r, 1, 1, W);
    switch (f.type) {
      case 'banner':
        row.merge().setBackground(C.navy).setFontColor(C.navyText).setFontSize(18).setFontWeight('bold')
          .setHorizontalAlignment('left');
        sh.setRowHeight(f.r, 46);
        break;
      case 'sub':
        row.merge().setBackground(C.sky).setFontColor('#1f4e79');
        sh.setRowHeight(f.r, 28);
        break;
      case 'gap':
        sh.setRowHeight(f.r, 10);
        break;
      case 'section':
        row.merge().setFontSize(13).setFontWeight('bold').setFontColor(C.navy)
          .setBorder(null, null, true, null, null, null, C.navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
        sh.setRowHeight(f.r, 30);
        break;
      case 'tip':
        row.merge().setBackground(C.tip).setFontColor(C.tipText).setFontWeight('bold');
        sh.setRowHeight(f.r, 30);
        break;
      case 'head':
        row.setBackground(C.head).setFontWeight('bold').setHorizontalAlignment('center');
        if (!rows[f.r - 1][3]) sh.getRange(f.r, 3, 1, 2).merge();
        sh.setRowHeight(f.r, 26);
        break;
      case 'menu':
        sh.getRange(f.r, 1).setBackground(catColor[f.extra.cat] || '#ffffff').setHorizontalAlignment('center').setFontWeight('bold');
        sh.getRange(f.r, 2).setFontWeight('bold').setFontColor(C.navy);
        if ((f.r - menuStart) % 2 === 1) sh.getRange(f.r, 2, 1, W - 1).setBackground(C.zebra);
        break;
      case 'step':
        sh.getRange(f.r, 1).setHorizontalAlignment('center').setFontWeight('bold').setFontSize(12)
          .setBackground(C.navy).setFontColor(C.navyText);
        sh.getRange(f.r, 2).setFontWeight('bold').setFontColor(C.navy);
        sh.getRange(f.r, 3, 1, 2).merge();
        if ((f.r - stepStart) % 2 === 1) sh.getRange(f.r, 2, 1, W - 1).setBackground(C.zebra);
        break;
      case 'legend':
        var legendColor = { '초록': '#34a853', '주황': '#f9ab00', '파랑': '#4285f4', '보라': '#8e24aa', '회색': '#9aa0a6' }[f.extra.color];
        if (legendColor) sh.getRange(f.r, 1).setBackground(legendColor).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
        sh.getRange(f.r, 2).setFontWeight('bold').setFontColor(C.navy);
        sh.getRange(f.r, 3, 1, 2).merge();
        break;
      case 'def':
        sh.getRange(f.r, 1, 1, 2).merge().setFontWeight('bold').setFontColor(C.navy).setBackground(C.zebra);
        sh.getRange(f.r, 3, 1, 2).merge();
        break;
      case 'strong':
        sh.getRange(f.r, 1, 1, 2).merge().setBackground(C.warn).setFontColor(C.warnText).setFontWeight('bold');
        sh.getRange(f.r, 3, 1, 2).merge();
        sh.setRowHeight(f.r, 28);
        break;
      case 'soft':
        sh.getRange(f.r, 1, 1, 2).merge().setBackground(C.tip).setFontColor(C.tipText).setFontWeight('bold');
        sh.getRange(f.r, 3, 1, 2).merge();
        sh.setRowHeight(f.r, 28);
        break;
      case 'note':
        row.merge().setBackground(C.note);
        sh.setRowHeight(f.r, 26);
        break;
      case 'warn':
        row.merge().setBackground(C.warn).setFontColor(C.warnText).setFontWeight('bold');
        sh.setRowHeight(f.r, 30);
        break;
    }
  });
  // 표 테두리
  [[legStart - 1, legEnd], [menuStart - 1, menuEnd], [stepStart - 1, stepEnd], [traitStart - 1, traitEnd], [defStart - 1, defEnd]].concat(helpRanges).forEach(function (b) {
    sh.getRange(b[0], 1, b[1] - b[0] + 1, W)
      .setBorder(true, true, true, true, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  });

  sh.setColumnWidth(1, 90);
  sh.setColumnWidth(2, 250);
  sh.setColumnWidth(3, 470);
  sh.setColumnWidth(4, 290);
  sh.setHiddenGridlines(true);
  sh.setFrozenRows(1);
  if (sh.getMaxColumns() > W) sh.hideColumns(W + 1, sh.getMaxColumns() - W);
  return sh;
}

function rbEnsureSettings_(ss) {
  var sh = ss.getSheetByName(RB.SHEET.SETTINGS);
  if (!sh) sh = ss.insertSheet(RB.SHEET.SETTINGS);
  rbLayoutSettings_(sh);
  return sh;
}

/*
 * [설정] 시트 배치. 값은 A열 항목 이름으로 읽으므로(rbReadSettings_) 위치를 바꿔도 된다.
 * 목록은 E10:G30(D열은 여백). 예전 시트는 목록이 D10:F30이라 D열 앞에 열을 끼워 옮긴다:
 * 열 삽입이어야 학생명단 드롭다운(사용자가 켠 다중 선택 포함)의 참조 범위가 시트에서 함께 따라간다.
 * 읽을 때는 10행 머리글 이름으로 목록 열을 찾으므로(rbSettingsListCols_) 두 배치 모두 읽힌다.
 * kind: int(정수 범위) / pct / weight / list / text / auto(프로그램이 기록)
 */
var RB_SETTINGS_TITLE = 'NextClass 설정';
var RB_SETTINGS_OLD_TITLES = ['반편성 설정', '④ 성적 가져오기', '④ 친절한 통지표 (쓰는 학교만)',
  '노란 칸만 고치세요. 반 수·명단 칸 수·목록을 바꾼 뒤에는 [반편성] → ① 초기 설정을 다시 누르세요.']; // 예전 제목: 새 배치로 옮길 때 설정 항목으로 착각하지 않도록
var RB_SETTINGS_SUB = '노란 칸만 고치세요. 대부분 바로 반영됩니다. 반 수·명단 칸 수·체크박스 특성 이름만 ① 초기 설정이 필요합니다(잊어도 ② 자동 배정 때 먼저 적용).';
var RB_SETTINGS_HELP = '노란 칸: 직접 입력\n회색 칸: 프로그램이 기록 (고치지 마세요)\n항목 이름 칸에 마우스를 올리면 설명이 보입니다.\n목록은 11~30행에 자유롭게 추가·수정합니다.';
var RB_SETTINGS_LIST_TITLE = '② 특성 목록 (학생명단 드롭다운)';
var RB_SETTINGS_LIST_HELP = '학생명단 성향·강점·지원필요점 칸의 드롭다운 항목입니다. 11~30행에 자유롭게 추가·수정·삭제하면 바로 드롭다운에 반영됩니다(① 초기 설정 필요 없음).\n항목별 자세한 설명은 [사용안내] 탭 \'기본 목록 항목 자세히\'에 있습니다.';
var RB_SETTINGS_WEIGHT_HEAD = ['균형 항목', '가중치 (0~10)', '중요도'];
var RB_SETTINGS_WEIGHT_NOTE = '※ 가중치 0은 고려하지 않음. 분리배정·같은반필수·쌍둥이·고정반은 가중치와 관계없이 반드시 지킵니다.';
var RB_SETTINGS_FLAG_TITLE = '②-1 체크박스 특성 (학생명단 열)';
var RB_SETTINGS_FLAG_HEAD = ['특성 이름', '가중치 (0~10)', '반마다 꼭 고루'];
var RB_SETTINGS_FLAG_HELP = '줄을 추가·삭제하면 ① 초기 설정 때 학생명단 체크박스 열이 그만큼 생기거나 없어집니다(최대 20개).\n'
  + '이름만 고치면 열 이름이 바뀌고 체크는 유지됩니다. 같은 학생에게 여러 칸 체크해도 됩니다.\n'
  + '[반마다 꼭 고루]를 켜면 가중치와 관계없이 한 반에 몰리지 않게 최우선으로 나눕니다.';

function rbSettingsGroups_() {
  var weightHelp = {
    '성별': '반마다 남녀 수를 고르게 맞춥니다.',
    '학업성취': '반마다 상·중·하 학생 수를 고르게 맞춥니다. 0이면 학업성취를 고려하지 않고 미입력 경고도 띄우지 않습니다(저학년 등).',
    '이전반 고르게': '같은 반 출신이 한 반에 몰리지 않게 합니다.',
    '점수 고르게': '통지표 평균점수 5구간을 반마다 고르게 섞습니다. [설정] ④ 친절한 통지표가 "사용"일 때만 적용되고, 아니면 이 줄은 숨겨집니다.'
  };
  return [
    { title: '① 학급 구성', help: '반 수와 학생명단 크기를 정합니다. 반 수·명단 칸 수를 바꾸면 ① 초기 설정이 필요합니다(잊어도 ② 자동 배정 때 먼저 적용). 새번호 방식·쌍둥이 기본 배치는 바로 반영됩니다.', items: [
      { key: '현재 학년 반 수', def: 6, kind: 'int', min: 1, max: 30, help: '지금 학년의 반 수입니다. 학생명단에 반마다 입력 구역이 생깁니다.' },
      { key: '새 학년 반 수', def: 6, kind: 'int', min: 1, max: 30, help: '새로 편성할 반 수입니다.' },
      { key: '반당 최대 인원(비우면 자동)', def: '', kind: 'int', min: 1, max: 60, help: '비워 두면 전체 학생 수를 새 학년 반 수로 나눠 정합니다.' },
      { key: '명단 칸 수(반당)', def: 30, kind: 'int', min: 1, max: 60, help: '학생명단에 반마다 만들 줄 수입니다. 가장 많은 반의 학생 수보다 커야 합니다.' },
      { key: '새번호 부여 방식', def: RB.NUMBERING[0], kind: 'list', values: RB.NUMBERING, help: '새반명단의 번호를 매기는 순서입니다.' },
      { key: '쌍둥이·형제 기본 배치', def: RB.TWIN_MODES[0], kind: 'list', values: RB.TWIN_MODES, help: '[쌍둥이·형제 배치] 칸을 비워 둔 묶음에 쓰는 기본값입니다.' }
    ] },
    { title: '③ 균형 가중치', help: '새 반마다 무엇을 얼마나 고르게 맞출지 정합니다. 0~10, 클수록 중요하고 0이면 고려하지 않습니다. 고치면 다음 자동 배정부터 바로 반영됩니다.\n분리배정·같은반필수·쌍둥이·고정반은 가중치와 관계없이 반드시 지킵니다.', weights: true, items: RB.DEFAULT_WEIGHTS.map(function (w) {
      return { key: w[0], def: w[1], kind: 'weight', help: weightHelp[w[0]] || ('[' + w[0] + '] 학생을 반마다 고르게 나눕니다.') + ' 0~10, 클수록 중요합니다.' };
    }) },
    { title: '④ 친절한 통지표 (전북특별자치도교육청)', help: '「친절한 통지표」를 쓰는 학교만 해당합니다. "사용"으로 바꾸면 곧바로 성적 열과 [📥 통지표] 메뉴가 나타나고, 통지표 점수로 학업성취를 미리 채울 수 있습니다. 쓰지 않으면 담임이 학업성취를 직접 판단해 입력합니다.', items: [
      { key: '친절한 통지표 사용', def: '사용 안 함', kind: 'list', values: ['사용 안 함', '사용'], help: '「친절한 통지표」 엑셀로 학업성취(상·중·하)를 미리 채우려면 "사용". 바꾼 뒤 ① 초기 설정을 누르면 성적 열·메뉴가 나타납니다. 쓰지 않으면 담임이 학업성취를 직접 판단해 입력합니다.' },
      { key: '학업 상 비율(%)', def: 30, kind: 'pct', help: '통지표 점수로 학업성취를 채울 때만 쓰는 기준: 학년 평균점수 상위 몇 %를 "상"으로. 담임이 고친 값은 그대로 둡니다.' },
      { key: '학업 하 비율(%)', def: 30, kind: 'pct', help: '통지표 점수로 채울 때 하위 몇 %를 "하"로. 나머지는 "중"입니다.' },
      { key: '통지표 폴더 주소', def: '', kind: 'text', help: '통지표로 명단·성적 가져오기(드라이브 폴더)를 처음 실행할 때 저장됩니다. 다른 폴더를 쓰려면 주소를 바꾸거나 지우세요.' }
    ] },
    { title: '⑤ 실행·확정 기록', help: '자동 배정 반복 횟수와 예외 승인 사유만 입력합니다. 회색 칸은 프로그램이 기록하니 고치지 마세요. 상태 칸 색: 주황=초기 설정 필요, 연노랑=확인·새로고침 필요, 초록=최신.', items: [
      { key: '자동배정 반복 횟수', def: 40000, kind: 'int', min: 1000, max: 1000000, help: '클수록 더 고른 결과를 찾지만 오래 걸립니다. 보통 40000이면 충분합니다.' },
      { key: '예외 승인 사유', def: '', kind: 'text', help: '반드시 지킬 조건을 어쩔 수 없이 어긴 경우 근거를 적으면 새반명단을 확정할 수 있습니다.' },
      { key: '예외 승인 일시', def: '', kind: 'auto', help: '예외 승인 사유로 확정한 시각을 프로그램이 기록합니다.' },
      { key: '마지막 실행 시간(초)', def: '', kind: 'auto', help: '마지막 자동 배정에 걸린 시간입니다.' },
      { key: '상태', def: '최신', kind: 'auto', help: '최신: 결과 탭이 학생명단과 일치. 새로고침 필요: 배정반을 고친 뒤 ④ 새로고침을 누르세요.' }
    ] }
  ];
}

/**
 * 기존 [설정] 값(A:B)과 목록(E10:G30)을 읽어 새 배치를 계산한다(시트 접근 없음, Node 테스트 대상).
 * 반환: rows(A~C열 값), cells(행별 종류), lists(E10:G30 21x3)
 */
function rbSettingsPlan_(abVals, listVals, flagVals) {
  var groups = rbSettingsGroups_();
  var known = {}, decor = {};
  groups.forEach(function (g) { decor[g.title] = true; g.items.forEach(function (it) { known[it.key] = true; }); });
  RB_SETTINGS_OLD_TITLES.concat([RB_SETTINGS_TITLE, RB_SETTINGS_SUB, RB_SETTINGS_BANNER, RB_SETTINGS_WEIGHT_HEAD[0], RB_SETTINGS_WEIGHT_NOTE, '기타 (직접 추가한 항목)']).forEach(function (t) { decor[t] = true; });
  // 예전 배치에서 가중치 줄에 있던 체크박스 특성 → ②-1 표로 옮기므로 '기타'로 남기지 않는다
  var legacyFlagKeys = {};
  RB.DEFAULT_FLAGS.forEach(function (f) { legacyFlagKeys[f[0]] = true; });
  Object.keys(RB.LEGACY_FLAG_NAMES).forEach(function (k) { legacyFlagKeys[k] = true; });
  Object.keys(RB.LEGACY_HEADERS).forEach(function (k) { legacyFlagKeys[k] = true; });
  var map = {}, extras = [];
  function has(k) { return Object.prototype.hasOwnProperty.call(map, k); }
  (abVals || []).forEach(function (r) {
    var key = String(r[0] === undefined || r[0] === null ? '' : r[0]).trim();
    if (!key || decor[key] || key.charAt(0) === '※') return;
    if (!known[key] && !has(key) && !legacyFlagKeys[key]) extras.push(key);
    map[key] = r[1]; // 같은 항목이 두 번 있으면 rbReadSettings_처럼 뒤의 값
  });

  var rows = [], cells = [];
  function add(a, b, c, type, item) { rows.push([a, b === undefined ? '' : b, c === undefined ? '' : c]); cells.push({ type: type, item: item || null }); }
  add(RB_SETTINGS_TITLE, '', '', 'banner');
  add(RB_SETTINGS_SUB, '', '', 'sub');
  add('', '', '', 'gap');
  groups.forEach(function (g) {
    add(g.title, '', '', 'section', g.help ? { key: g.title, help: g.help } : null);
    if (g.weights) add(RB_SETTINGS_WEIGHT_HEAD[0], RB_SETTINGS_WEIGHT_HEAD[1], RB_SETTINGS_WEIGHT_HEAD[2], 'head');
    g.items.forEach(function (it) {
      var legacyKey = Object.keys(RB.LEGACY_HEADERS).filter(function (o) { return RB.LEGACY_HEADERS[o] === it.key; })[0];
      var v = has(it.key) ? map[it.key] : (legacyKey && has(legacyKey) ? map[legacyKey] : it.def);
      add(it.key, v === null || v === undefined ? '' : v, '', it.kind === 'weight' ? 'weight' : 'item', it);
    });
    if (g.weights) add(RB_SETTINGS_WEIGHT_NOTE, '', '', 'note');
    add('', '', '', 'gap');
  });
  if (extras.length) {
    add('기타 (직접 추가한 항목)', '', '', 'section');
    extras.forEach(function (k) { add(k, map[k], '', 'item', { key: k, kind: 'text', help: '' }); });
  }

  var names = Object.keys(RB.DEFAULT_LISTS);
  var lists = [];
  for (var r = 0; r < 21; r++) lists.push(['', '', '']);
  for (var c = 0; c < 3; c++) {
    var head = listVals && listVals[0] ? String(listVals[0][c] === undefined ? '' : listVals[0][c]).trim() : '';
    if (head) {
      for (var i = 0; i < 21; i++) lists[i][c] = listVals[i] && listVals[i][c] !== undefined && listVals[i][c] !== null ? listVals[i][c] : '';
      if (RB.LEGACY_LIST_NAMES[head]) lists[0][c] = RB.LEGACY_LIST_NAMES[head]; // 목록 머리글 이름만 바꾸고 항목은 그대로
    } else {
      lists[0][c] = names[c];
      RB.DEFAULT_LISTS[names[c]].forEach(function (v, j) { if (j < 20) lists[j + 1][c] = v; });
    }
  }
  return { rows: rows, cells: cells, lists: lists, flags: rbFlagTablePlan_(flagVals, map) };
}

/**
 * ②-1 체크박스 특성 표(I10:K30, 21x3). 머리글이 있으면 사용자 표를 그대로 두고(이름 정리),
 * 없으면(예전 시트·새 시트) 기본 특성으로 만들되 예전 가중치 줄(요주의 8 등)의 값을 옮긴다.
 */
function rbFlagTablePlan_(flagVals, abMap) {
  abMap = abMap || {};
  var out = [RB_SETTINGS_FLAG_HEAD.slice()];
  var head = flagVals && flagVals[0] ? String(flagVals[0][0] === undefined || flagVals[0][0] === null ? '' : flagVals[0][0]).trim() : '';
  if (head) {
    for (var i = 1; i < 21; i++) {
      var r = flagVals[i] || [];
      var name = String(r[0] === undefined || r[0] === null ? '' : r[0]).trim();
      out.push(name ? [name, r[1] === undefined || r[1] === null ? '' : r[1], r[2] === true || String(r[2]).toUpperCase() === 'TRUE']
        : ['', '', false]);
    }
    return out;
  }
  var legacyOf = {};
  Object.keys(RB.LEGACY_FLAG_NAMES).forEach(function (k) { legacyOf[RB.LEGACY_FLAG_NAMES[k]] = k; });
  function has(k) { return Object.prototype.hasOwnProperty.call(abMap, k) && abMap[k] !== '' && abMap[k] !== null && !isNaN(Number(abMap[k])); }
  RB.DEFAULT_FLAGS.forEach(function (f) {
    var w = has(f[0]) ? Number(abMap[f[0]]) : (legacyOf[f[0]] && has(legacyOf[f[0]]) ? Number(abMap[legacyOf[f[0]]]) : f[1]);
    out.push([f[0], w, f[2]]);
  });
  while (out.length < 21) out.push(['', '', false]);
  return out;
}

/** ②-1 표 값(21x3)에서 특성 목록: [{name, weight, strict}] (빈 줄·중복 이름은 건너뜀) */
function rbFlagsFromTable_(table) {
  var out = [], seen = {};
  for (var i = 1; i < (table || []).length; i++) {
    var r = table[i] || [];
    var name = String(r[0] === undefined || r[0] === null ? '' : r[0]).trim();
    if (!name || seen[name]) continue;
    seen[name] = true;
    var w = Number(r[1]);
    out.push({ name: name, weight: (r[1] === '' || r[1] === null || r[1] === undefined || isNaN(w)) ? 5 : w,
      strict: r[2] === true || String(r[2]).toUpperCase() === 'TRUE' });
  }
  return out;
}

function rbLayoutSettings_(sh) {
  // 예전 배치(목록이 D열부터)면 D열 앞에 빈 열을 끼워 목록을 E:G로 옮긴다
  if (String(sh.getRange(10, 4).getValue() || '').trim() !== '') sh.insertColumnBefore(4);
  var last = Math.max(sh.getLastRow(), 30);
  var plan = rbSettingsPlan_(sh.getRange(1, 1, last, 2).getValues(), sh.getRange('E10:G30').getValues(),
    sh.getRange('I10:K30').getValues());
  var n = Math.max(last, plan.rows.length);
  var C = {
    navy: '#1f4e79', sky: '#deeaf6', head: RB.HEAD_COLOR, label: '#f8f9fa', input: '#fff8d6', inputLine: '#e8cf6a',
    auto: '#eef1f5', autoText: '#5f6368', line: '#d5dbe5', note: '#fff8e1'
  };
  var DV = SpreadsheetApp.newDataValidation;

  // 지우기: A~D열 전체, E~G열은 1~30행(목록은 아래에서 다시 씀). H열 이후는 건드리지 않는다.
  sh.getRange(1, 1, n, 7).breakApart();
  sh.getRange(1, 1, n, 4).clear().clearDataValidations().clearNote();
  sh.getRange(1, 5, 30, 3).clear().clearDataValidations().clearNote();
  sh.getRange(9, 9, 22, 3).breakApart();
  sh.getRange(9, 9, 22, 3).clear().clearDataValidations().clearNote();
  sh.setConditionalFormatRules([]);

  // 값
  sh.getRange(1, 1, plan.rows.length, 3).setValues(plan.rows);
  sh.getRange(10, 5, 21, 3).setValues(plan.lists);
  sh.getRange(10, 9, 21, 3).setValues(plan.flags);
  sh.getRange(1, 1, n, 7).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle').setFontColor('#202124');

  var rules = [];
  plan.cells.forEach(function (cell, i) {
    var r = i + 1, it = cell.item;
    var a = sh.getRange(r, 1), b = sh.getRange(r, 2), ab = sh.getRange(r, 1, 1, 2);
    switch (cell.type) {
      case 'banner':
        sh.getRange(r, 1, 1, 7).merge().setBackground(C.navy).setFontColor('#ffffff').setFontSize(18).setFontWeight('bold');
        sh.setRowHeight(r, 44);
        break;
      case 'sub':
        sh.getRange(r, 1, 1, 7).merge().setBackground(C.sky).setFontColor(C.navy);
        sh.setRowHeight(r, 28);
        break;
      case 'gap':
        if (r < 9 || r > 30) sh.setRowHeight(r, 12); // 10~30행은 목록 칸이라 높이를 줄이지 않는다
        break;
      case 'section':
        if (it && it.help) a.setNote(it.help);
        sh.getRange(r, 1, 1, 3).merge().setFontSize(12).setFontWeight('bold').setFontColor(C.navy)
          .setBorder(null, null, true, null, null, null, C.navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
        sh.setRowHeight(r, 28);
        break;
      case 'head':
        sh.getRange(r, 1, 1, 3).setBackground(C.head).setFontWeight('bold').setHorizontalAlignment('center');
        break;
      case 'note':
        sh.getRange(r, 1, 1, 3).merge().setBackground(C.note).setWrap(true).setFontSize(9);
        sh.setRowHeight(r, 34);
        break;
      case 'weight':
      case 'item':
        a.setBackground(C.label).setFontWeight('bold');
        if (it.help) a.setNote(it.help);
        if (it.kind === 'auto') {
          b.setBackground(C.auto).setFontColor(C.autoText).setFontStyle('italic').setHorizontalAlignment('center');
        } else {
          b.setBackground(C.input).setFontWeight('bold')
            .setHorizontalAlignment(it.kind === 'text' ? 'left' : 'center');
        }
        if (it.kind === 'int') b.setDataValidation(DV().requireNumberBetween(it.min, it.max).setAllowInvalid(false)
          .setHelpText(it.min + '~' + it.max + ' 사이의 숫자').build());
        if (it.kind === 'pct') b.setDataValidation(DV().requireNumberBetween(0, 100).setAllowInvalid(false).setHelpText('0~100').build());
        if (it.kind === 'weight') {
          b.setDataValidation(DV().requireNumberBetween(0, 10).setAllowInvalid(false).setHelpText('0~10, 클수록 중요').build());
          sh.getRange(r, 3).setFormula('=IF(ISNUMBER(B' + r + '),SPARKLINE(B' + r + ',{"charttype","bar";"max",10;"color1","#4a86e8"}),"")');
        }
        if (it.kind === 'list') b.setDataValidation(DV().requireValueInList(it.values, true).build());
        if (it.kind === 'text') b.setWrap(true);
        if (it.key === '상태') {
          rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('최신')
            .setBackground('#e6f4ea').setFontColor('#1e5631').setRanges([b]).build());
          rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextContains('오류')
            .setBackground('#fdecea').setFontColor('#8a1c12').setRanges([b]).build());
          rules.push(SpreadsheetApp.newConditionalFormatRule().whenCellNotEmpty()
            .setBackground('#fef3e0').setFontColor('#7a4b00').setRanges([b]).build());
        }
        ab.setBorder(true, true, true, true, true, null, C.line, SpreadsheetApp.BorderStyle.SOLID);
        sh.setRowHeight(r, 24);
        break;
    }
  });
  sh.setConditionalFormatRules(rules);

  // 도움말 상자(E4:G7)와 목록(E9:G30). D열은 비워 두는 여백
  sh.getRange('E4:G7').merge().setValue(RB_SETTINGS_HELP).setBackground('#e8f4ea').setFontColor('#1e5631')
    .setWrap(true).setVerticalAlignment('top')
    .setBorder(true, true, true, true, null, null, '#b7dcc0', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('E9:G9').merge().setValue(RB_SETTINGS_LIST_TITLE).setFontSize(12).setFontWeight('bold').setFontColor(C.navy)
    .setBorder(null, null, true, null, null, null, C.navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sh.getRange('E9').setNote(RB_SETTINGS_LIST_HELP);
  sh.getRange('E10:G10').setBackground(C.head).setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange('E10').setNote('성향: 수업에서 주로 관찰된 참여·작업 방식(성격 유형이 아님). 반복해서 관찰된 것만 보통 1~3개. 반마다 여러 성향이 섞이도록 나눕니다.');
  sh.getRange('F10').setNote('강점: 학교 활동에서 실제로 확인된 기여·표현. 보통 1~3개. 반마다 다양한 강점이 고루 있도록 나눕니다.');
  sh.getRange('G10').setNote('지원필요점: 새 담임이 해 보면 도움이 된 구체적 지원(문제 꼬리표가 아님). 보통 1~3개. 지원이 필요한 학생 수와 항목이 한 반에 몰리지 않게 나눕니다.');
  sh.getRange('E11:G30').setBackground(C.input)
    .setBorder(true, true, true, true, true, true, C.inputLine, SpreadsheetApp.BorderStyle.SOLID);

  // ②-1 체크박스 특성 표(I9:K30)
  sh.getRange('I9:K9').merge().setValue(RB_SETTINGS_FLAG_TITLE).setFontSize(12).setFontWeight('bold').setFontColor(C.navy)
    .setBorder(null, null, true, null, null, null, C.navy, SpreadsheetApp.BorderStyle.SOLID_MEDIUM)
    .setNote(RB_SETTINGS_FLAG_HELP);
  sh.getRange('I10:K10').setBackground(C.head).setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);
  sh.getRange('I10').setNote(RB_SETTINGS_FLAG_HELP);
  sh.getRange('I11:K30').setBackground(C.input)
    .setBorder(true, true, true, true, true, true, C.inputLine, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange('J11:K30').setHorizontalAlignment('center');
  sh.getRange('J11:J30').setDataValidation(DV().requireNumberBetween(0, 10).setAllowInvalid(false).setHelpText('0~10, 클수록 중요').build());
  sh.getRange('K11:K30').insertCheckboxes();
  sh.getRange('K11:K30').setValues(plan.flags.slice(1).map(function (r) { return [r[2] === true]; }));
  sh.getRange(9, 9, 22, 3).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');

  sh.setColumnWidth(1, 230);
  sh.setColumnWidth(2, 200);
  sh.setColumnWidth(3, 110);
  sh.setColumnWidth(4, 28);
  sh.setColumnWidths(5, 3, 160);
  sh.setColumnWidth(8, 28);
  sh.setColumnWidth(9, 170);
  sh.setColumnWidths(10, 2, 100);
  sh.setHiddenGridlines(true);
  sh.setFrozenRows(2);
  return sh;
}

function rbEnsureSettingRows_(sh) {
  var required = [
    ['쌍둥이·형제 기본 배치', '분리'],
    ['예외 승인 사유', ''],
    ['예외 승인 일시', ''],
    ['마지막 실행 시간(초)', ''],
    ['상태', '최신'],
    ['점수 고르게', 4],
    ['학업 상 비율(%)', 30],
    ['학업 하 비율(%)', 30],
    ['통지표 폴더 주소', '']
  ];
  var last = Math.max(sh.getLastRow(), 30);
  var vals = sh.getRange(1, 1, last, 2).getValues();
  var existing = {};
  vals.forEach(function (r) {
    var key = String(r[0] || '').trim();
    if (key) existing[key] = true;
  });
  var row = Math.max(last + 1, 27);
  required.forEach(function (entry) {
    if (existing[entry[0]]) return;
    sh.getRange(row, 1, 1, 2).setValues([entry]);
    existing[entry[0]] = true;
    row++;
  });
  var map = {};
  sh.getRange(1, 1, sh.getLastRow(), 2).getValues().forEach(function (r, i) {
    map[String(r[0] || '').trim()] = i + 1;
  });
  var twinRow = map['쌍둥이·형제 기본 배치'];
  sh.getRange(twinRow, 2).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['분리', '같은 반', '상관없음'], true).build()
  );
}

function rbReadSettings_(ss) {
  var sh = ss.getSheetByName(RB.SHEET.SETTINGS);
  rbEnsureSettingRows_(sh);
  var vals = sh.getRange(1, 1, Math.max(sh.getLastRow(), 30), 2).getValues();
  var map = {};
  vals.forEach(function (r) { if (String(r[0]).trim() !== '') map[String(r[0]).trim()] = r[1]; });
  var weights = {};
  RB.DEFAULT_WEIGHTS.forEach(function (w) {
    var v = map[w[0]];
    Object.keys(RB.LEGACY_HEADERS).forEach(function (old) {
      if ((v === '' || v === undefined) && RB.LEGACY_HEADERS[old] === w[0]) v = map[old];
    });
    weights[w[0]] = (v === '' || v === undefined || isNaN(Number(v))) ? w[1] : Number(v);
  });
  var flags = rbReadFlags_(ss, map);
  flags.forEach(function (f) { weights[f.name] = rbFlagWeight_(f.weight, f.strict); });
  // 통지표를 쓰지 않으면 점수 구간 균형은 적용하지 않는다(남아 있는 옛 점수도 무시)
  if (String(map[RB_REPORT_KEY] || '').trim() !== '사용') weights['점수 고르게'] = 0;
  var lists = {};
  var listVals = sh.getRange('D10:G30').getValues(); // 예전 배치(D:F)와 새 배치(E:G) 모두 읽힘
  for (var c = 0; c < 4; c++) {
    var name = String(listVals[0][c]).trim();
    if (!name) continue;
    var items = [];
    for (var r = 1; r < listVals.length; r++) {
      var v = String(listVals[r][c]).trim();
      if (v) items.push(v);
    }
    lists[RB.LEGACY_LIST_NAMES[name] || name] = items;
  }
  var cfg = {
    curK: Math.max(1, parseInt(map['현재 학년 반 수'], 10) || 6),
    k: Math.max(1, parseInt(map['새 학년 반 수'], 10) || 6),
    maxSize: parseInt(map['반당 최대 인원(비우면 자동)'], 10) || 0,
    rowsPerClass: Math.max(1, parseInt(map['명단 칸 수(반당)'], 10) || 30),
    iters: Math.max(1000, parseInt(map['자동배정 반복 횟수'], 10) || 40000),
    numbering: String(map['새번호 부여 방식'] || RB.NUMBERING[0]),
    twinDefault: String(map['쌍둥이·형제 기본 배치'] || '분리'),
    exceptionReason: String(map['예외 승인 사유'] || '').trim(),
    exceptionApprovalTime: map['예외 승인 일시'] || '',
    lastRunSeconds: map['마지막 실행 시간(초)'],
    topPct: rbNum_(map['학업 상 비율(%)'], 30),
    lowPct: rbNum_(map['학업 하 비율(%)'], 30),
    reportFolder: String(map['통지표 폴더 주소'] || '').trim(),
    useReport: String(map[RB_REPORT_KEY] || '').trim() === '사용',
    status: String(map['상태'] || '').trim(),
    weights: weights,
    flags: flags,
    types: lists['성향 목록'] || [],
    strengths: lists['강점 목록'] || [],
    needs: lists['지원필요점 목록'] || [],
    lists: {
      types: lists['성향 목록'] || [],
      strengths: lists['강점 목록'] || [],
      needs: lists['지원필요점 목록'] || []
    }
  };
  return cfg;
}

/**
 * 체크박스 특성 목록을 읽고 이번 실행의 RB.FLAGS로 정한다.
 * [설정] ②-1 표가 아직 없으면(① 초기 설정 전의 예전 시트) 학생명단에 있는 체크박스 열을 그대로 쓴다.
 */
function rbReadFlags_(ss, abMap) {
  var settings = ss.getSheetByName(RB.SHEET.SETTINGS);
  var table = settings ? settings.getRange('I10:K30').getValues() : null;
  var flags;
  if (table && String(table[0][0] || '').trim()) {
    flags = rbFlagsFromTable_(table);
  } else {
    var roster = ss.getSheetByName(RB.SHEET.ROSTER);
    var zone = roster ? rbFlagZone_(roster).map(function (z) { return z.name; }) : [];
    var plan = rbFlagsFromTable_(rbFlagTablePlan_(null, abMap || {}));
    if (!zone.length) {
      flags = plan;
    } else {
      var legacyOf = {};
      Object.keys(RB.LEGACY_FLAG_NAMES).forEach(function (k) { legacyOf[RB.LEGACY_FLAG_NAMES[k]] = k; });
      flags = zone.map(function (name) {
        var hit = plan.filter(function (f) { return f.name === name || legacyOf[f.name] === name; })[0];
        return { name: name, weight: hit ? hit.weight : 5, strict: hit ? hit.strict : false };
      });
    }
  }
  rbSetFlags_(flags.map(function (f) { return f.name; }));
  return flags;
}

/** onEdit처럼 설정 전체를 읽지 않는 곳에서 체크박스 특성 이름만 맞춘다. */
function rbLoadFlagNames_(ss) {
  try { rbReadFlags_(ss, {}); } catch (e) { /* 기본값 유지 */ }
  return RB.FLAGS;
}

/** 학생명단의 체크박스 특성 열: 지원필요점 바로 다음부터, 다른 기본 열이 나오기 전까지. [{name, col}] */
function rbFlagZone_(sh) {
  var width = Math.max(sh.getLastColumn(), 1);
  var heads = sh.getRange(1, 1, 1, width).getDisplayValues()[0].map(function (v) { return String(v || '').trim(); });
  var at = heads.indexOf('지원필요점');
  if (at < 0) at = heads.indexOf('지도필요점'); // 예전 이름
  if (at < 0) return [];
  var defaults = RB.DEFAULT_FLAGS.map(function (f) { return f[0]; });
  var fixed = RB.HEADERS.filter(function (h) { return defaults.indexOf(h) < 0; });
  var out = [];
  for (var c = at + 1; c < heads.length; c++) {
    if (!heads[c] || fixed.indexOf(heads[c]) >= 0) break;
    out.push({ name: heads[c], col: c + 1 });
  }
  return out;
}

/**
 * ① 초기 설정에서 학생명단 체크박스 열을 [설정] ②-1 표에 맞춘다(이름 바꾸기·삭제·추가).
 * 체크된 학생이 있는 열을 지울 때는 확인을 받는다. 반환: {ok, msg}
 */
function rbSyncFlagColumns_(ss, flags, ui) {
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  var names = flags.map(function (f) { return f.name; });
  var fixed = RB.HEADERS.filter(function (h) { return RB.DEFAULT_FLAGS.map(function (f) { return f[0]; }).indexOf(h) < 0; });
  var clash = names.filter(function (n) { return fixed.indexOf(n) >= 0 || /[,，]/.test(n); });
  if (clash.length) return { ok: false, msg: '[설정] ②-1 체크박스 특성 이름으로 쓸 수 없습니다: ' + clash.join(', ') + '\n(학생명단의 다른 열 이름과 같거나 쉼표가 들어 있음)' };
  if (names.length > RB.MAX_FLAGS) return { ok: false, msg: '체크박스 특성은 최대 ' + RB.MAX_FLAGS + '개까지입니다.' };
  if (!sh || sh.getLastRow() < 1) return { ok: true, msg: '' };
  var zone = rbFlagZone_(sh);
  var plan = rbFlagColumnPlan_(zone.map(function (z) { return z.name; }), names);
  if (!plan.renames.length && !plan.removes.length && !plan.adds.length) return { ok: true, msg: '' };
  var colOf = {};
  zone.forEach(function (z) { colOf[z.name] = z.col; });
  var last = sh.getLastRow();
  var checked = {};
  plan.removes.forEach(function (name) {
    checked[name] = last > 1 ? sh.getRange(2, colOf[name], last - 1, 1).getValues()
      .filter(function (r) { return r[0] === true || String(r[0]).toUpperCase() === 'TRUE'; }).length : 0;
  });
  var lost = plan.removes.filter(function (n) { return checked[n] > 0; });
  if (lost.length && ui) {
    var msg = '[설정] ②-1 표에서 빠진 체크박스 열을 학생명단에서 지웁니다.\n\n'
      + lost.map(function (n) { return '· ' + n + ': 체크된 학생 ' + checked[n] + '명 (기록이 지워짐)'; }).join('\n')
      + '\n\n계속할까요? (이름만 바꾸려면 [아니요]를 누르고 표에서 같은 줄의 이름만 고치세요)';
    if (ui.alert('체크박스 열 지우기', msg, ui.ButtonSet.YES_NO) !== ui.Button.YES) {
      return { ok: false, msg: '체크박스 열을 지우지 않고 초기 설정을 멈췄습니다.' };
    }
  }
  plan.renames.forEach(function (pair) { sh.getRange(1, colOf[pair[0]]).setValue(pair[1]); });
  plan.removes.map(function (n) { return colOf[n]; }).sort(function (a, b) { return b - a; })
    .forEach(function (col) { sh.deleteColumn(col); });
  rbInsertFlagColumns_(sh, plan.adds);
  var parts = [];
  if (plan.renames.length) parts.push('이름 바꿈: ' + plan.renames.map(function (p) { return p[0] + '→' + p[1]; }).join(', '));
  if (plan.removes.length) parts.push('지움: ' + plan.removes.join(', '));
  if (plan.adds.length) parts.push('추가: ' + plan.adds.join(', '));
  return { ok: true, msg: '체크박스 열 ' + parts.join(' / ') };
}

/** 체크박스 특성 열을 특성 구역 끝(없으면 지원필요점 다음)에 끼워 넣는다. */
function rbInsertFlagColumns_(sh, names) {
  names.forEach(function (name) {
    var zone = rbFlagZone_(sh);
    var after = zone.length ? zone[zone.length - 1].col : rbHeaderMap_(sh)['지원필요점'];
    if (!after) return;
    sh.insertColumnAfter(after);
    sh.getRange(1, after + 1).setValue(name).setFontWeight('bold').setBackground(RB.HEAD_COLOR);
  });
}

function rbEnsureRoster_(ss, cfg) {
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  if (!sh) sh = ss.insertSheet(RB.SHEET.ROSTER);
  if (!sh.getLastRow()) {
    var heads = rbRosterHeaders_(RB.FLAGS);
    sh.getRange(1, 1, 1, heads.length).setValues([heads])
      .setFontWeight('bold').setBackground(RB.HEAD_COLOR)
      .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center');
  }
  rbEnsureRosterHeaders_(sh);
  rbResizeRoster_(sh, cfg);
  var header = rbHeaderMap_(sh);
  rbStyleRosterHeader_(sh, header);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(4);
  sh.setRowHeight(1, 40);
  rbRosterHeaders_(RB.FLAGS).forEach(function (name, i) {
    var widths = { '학생ID': 65, '이름': 80, '성향': 200, '강점': 200, '지원필요점': 200, '메모': 160 };
    sh.setColumnWidth(header[name], widths[name] || 70);
  });
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).setVerticalAlignment('middle');
    rbClearInheritedHeadColor_(sh);
    sh.getRange(2, header['학생ID'], sh.getLastRow() - 1, 1).setBackground('#f3f3f3');
    sh.getRange(2, header['배정반'], sh.getLastRow() - 1, 1).setBackground('#e2f0d9');
    sh.getRange(2, header['새번호'], sh.getLastRow() - 1, 1).setBackground('#e2f0d9');
  }
  return sh;
}

/** 예전 시트: 명단 줄이 제목 줄의 파란 배경(RB.HEAD_COLOR)을 물려받은 칸만 배경을 지운다(사용자가 칠한 다른 색은 둔다). */
function rbClearInheritedHeadColor_(sh) {
  var last = sh.getLastRow(), width = sh.getLastColumn();
  if (last < 2 || !width) return 0;
  var rng = sh.getRange(2, 1, last - 1, width);
  var bgs = rng.getBackgrounds(), head = String(RB.HEAD_COLOR).toLowerCase(), n = 0;
  var out = bgs.map(function (row) {
    return row.map(function (c) {
      if (String(c).toLowerCase() === head) { n++; return null; }
      return c === '#ffffff' ? null : c;
    });
  });
  if (n) rng.setBackgrounds(out);
  return n;
}

/* 학생명단 제목 줄 색: 누가 채우는 열인지 */
var RB_HEADER_GROUPS = [
  { color: '#d9d9d9', names: ['학생ID', '현재반', '번호'] },                       // 자동(손대지 않음)
  { color: '#ffe599', names: ['이름', '성별', '학업성취', '성향', '강점', '지원필요점', '메모'], flags: true }, // 담임 입력
  { color: '#ead1dc', names: ['분리배정(학생ID)', '같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)', '쌍둥이·형제 배치', '고정반'] }, // 관계 조건
  { color: '#d9d2e9', names: ['국어', '수학', '영어', '평균점수', '성적상위(%)'] },   // 통지표 자동
  { color: '#b6d7a8', names: ['배정반', '새번호'] }                                 // 배정 결과
];

function rbStyleRosterHeader_(sh, map) {
  map = map || rbHeaderMap_(sh);
  RB_HEADER_GROUPS.forEach(function (g) {
    g.names.concat(g.flags ? RB.FLAGS : []).forEach(function (name) {
      if (map[name]) sh.getRange(1, map[name]).setBackground(g.color).setFontWeight('bold');
    });
  });
}

function rbHeaderMap_(sh) {
  var width = Math.max(sh.getLastColumn(), 1);
  var values = sh.getRange(1, 1, 1, width).getDisplayValues()[0];
  var map = {};
  values.forEach(function (value, i) {
    var name = String(value || '').trim();
    if (name && map[name] === undefined) map[name] = i + 1;
  });
  // 예전 열 이름(지도필요점 등)도 새 이름으로 찾는다(① 초기 설정 전의 예전 시트)
  Object.keys(RB.LEGACY_HEADERS).forEach(function (old) {
    var now = RB.LEGACY_HEADERS[old];
    if (map[now] === undefined && map[old] !== undefined) map[now] = map[old];
  });
  return map;
}

function rbEnsureRosterHeaders_(sh) {
  rbRepairRosterHeaders_(sh); // 학생ID 제목이 지워진 경우 먼저 되돌린다(빈 학생ID 열을 끝에 새로 만들지 않도록)
  var map = rbHeaderMap_(sh);
  if (!map['분리배정(학생ID)']) {
    var last = Math.max(sh.getLastColumn(), 1);
    sh.getRange(1, last + 1).setValue('분리배정(학생ID)');
    map = rbHeaderMap_(sh);
  }
  var anchor = map['분리배정(학생ID)'];
  ['같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)', '쌍둥이·형제 배치'].forEach(function (name) {
    map = rbHeaderMap_(sh);
    if (map[name]) {
      anchor = map[name];
      return;
    }
    sh.insertColumnAfter(anchor);
    anchor++;
    sh.getRange(1, anchor).setValue(name).setFontWeight('bold').setBackground(RB.HEAD_COLOR);
  });
  map = rbHeaderMap_(sh);
  // 체크박스 특성 열은 특성 구역에 끼워 넣는다(지우기·이름 바꾸기는 ① 초기 설정의 rbSyncFlagColumns_)
  rbInsertFlagColumns_(sh, RB.FLAGS.filter(function (name) { return !map[name]; }));
  map = rbHeaderMap_(sh);
  rbRosterHeaders_([]).forEach(function (name) {
    if (map[name]) return;
    // 마지막 제목 열 바로 다음 칸에 새 제목을 쓴다(빈 열을 끼워 넣은 뒤 getLastColumn을 쓰면 기존 제목을 덮어씀).
    var col = sh.getLastColumn() + 1;
    if (col > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
    sh.getRange(1, col).setValue(name).setFontWeight('bold').setBackground(RB.HEAD_COLOR);
    map = rbHeaderMap_(sh);
  });
}

/** 학생 한 명의 입력 칸(이름·학생ID·현재반·번호 제외). 이름을 지우거나 다른 학생으로 바꿀 때 함께 비운다. */
function rbStudentFields_() {
  return ['성별', '학업성취', '성향', '강점', '지원필요점'].concat(RB.FLAGS,
    ['분리배정(학생ID)', '같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)', '쌍둥이·형제 배치',
     '고정반', '메모', '배정반', '새번호'],
    RB.SCORE_SUBJECTS, ['평균점수', '성적상위(%)']);
}

/** 명단 한 줄(배열)에서 이름 외 학생 입력을 비운다(체크박스는 false). 비운 칸이 있으면 true. 순수 함수. */
function rbClearStudentRow_(row, map) {
  var changed = false;
  rbStudentFields_().forEach(function (name) {
    var c = map[name];
    if (!c) return;
    var v = row[c - 1];
    if (v !== '' && v !== null && v !== undefined && v !== false) changed = true;
    row[c - 1] = RB.FLAGS.indexOf(name) >= 0 ? false : '';
  });
  return changed;
}

/**
 * 이름 열만 고친 편집에서 이름이 빈 줄의 다른 입력을 비운다(onEdit에서 호출).
 * 반환: 비운 줄 수
 */
function rbClearRowsWithoutName_(sh, startRow, numRows) {
  var map = rbHeaderMap_(sh);
  if (!map['이름'] || startRow < 2) return 0;
  var vals = sh.getRange(startRow, 1, numRows, sh.getLastColumn()).getValues();
  var cleared = 0;
  vals.forEach(function (row) {
    if (String(row[map['이름'] - 1] === null || row[map['이름'] - 1] === undefined ? '' : row[map['이름'] - 1]).trim() !== '') return;
    if (rbClearStudentRow_(row, map)) cleared++;
  });
  if (!cleared) return 0;
  rbStudentFields_().forEach(function (name) {
    var c = map[name];
    if (!c) return;
    sh.getRange(startRow, c, numRows, 1).setValues(vals.map(function (r) { return [r[c - 1]]; }));
  });
  return cleared;
}

function rbRosterRowHasData_(row, map) {
  var excluded = { '학생ID': true, '현재반': true, '번호': true };
  for (var name in map) {
    if (excluded[name]) continue;
    var value = row[map[name] - 1];
    if (value !== '' && value !== null && value !== false) return true;
  }
  return false;
}

function rbResizeRoster_(sh, cfg) {
  var map = rbHeaderMap_(sh);
  var last = sh.getLastRow();
  if (last < 2) last = 1;
  var rows = last > 1 ? sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues() : [];
  var removeRows = [];
  rows.forEach(function (row, i) {
    var cur = parseInt(row[map['현재반'] - 1], 10) || 0;
    var no = parseInt(row[map['번호'] - 1], 10) || 0;
    if ((cur > cfg.curK || (cur > 0 && no > cfg.rowsPerClass))) {
      if (rbRosterRowHasData_(row, map)) {
        throw new Error('학생명단을 줄일 수 없습니다. ' + cur + '반 ' + no + '번 이후에 입력 또는 배정 데이터가 있습니다.');
      }
      removeRows.push(i + 2);
    }
  });
  removeRows.sort(function (a, b) { return b - a; }).forEach(function (row) { sh.deleteRow(row); });

  for (var c = 1; c <= cfg.curK; c++) {
    map = rbHeaderMap_(sh);
    last = sh.getLastRow();
    rows = last > 1 ? sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues() : [];
    var maxNo = 0, afterRow = 1;
    rows.forEach(function (row, i) {
      if ((parseInt(row[map['현재반'] - 1], 10) || 0) === c) {
        maxNo = Math.max(maxNo, parseInt(row[map['번호'] - 1], 10) || 0);
        afterRow = i + 2;
      }
    });
    var add = cfg.rowsPerClass - maxNo;
    if (add <= 0) continue;
    if (afterRow === 1 && last > 1) afterRow = last;
    sh.insertRowsAfter(afterRow, add);
    // 새 줄은 위 줄(빈 명단이면 제목 줄) 배경을 물려받으므로 지운다. 학생ID·배정반 색은 rbEnsureRoster_가 다시 칠함
    sh.getRange(afterRow + 1, 1, add, sh.getMaxColumns()).setBackground(null);
    var start = afterRow + 1, values = [], formulas = [];
    for (var n = maxNo + 1; n <= cfg.rowsPerClass; n++) {
      values.push([c, n]);
      var rowNumber = start + values.length - 1;
      var curCol = rbLetter_(map['현재반']), numCol = rbLetter_(map['번호']);
      formulas.push(['=IF(OR(' + curCol + rowNumber + '="",'
        + numCol + rowNumber + '=""),"",'
        + curCol + rowNumber + '&"-"&TEXT(' + numCol + rowNumber + ',"00"))']);
    }
    sh.getRange(start, map['현재반'], values.length, 1).setValues(values.map(function (row) { return [row[0]]; }));
    sh.getRange(start, map['번호'], values.length, 1).setValues(values.map(function (row) { return [row[1]]; }));
    sh.getRange(start, map['학생ID'], formulas.length, 1).setFormulas(formulas);
  }
}

function rbCol_(name, sh) {
  var map = rbHeaderMap_(sh || SpreadsheetApp.getActive().getSheetByName(RB.SHEET.ROSTER));
  if (!map[name]) throw new Error('학생명단 헤더를 찾을 수 없습니다: ' + name);
  return map[name];
}

/** 시트가 '2-03' 같은 학생ID를 날짜로 바꿔 저장한 경우 '2-03'으로 되돌린다. */
function rbIdCellText_(v, tz) {
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v.getTime())) {
    var md = (typeof Utilities !== 'undefined')
      ? Utilities.formatDate(v, tz || 'Asia/Seoul', 'M-dd')
      : (v.getMonth() + 1) + '-' + ('0' + v.getDate()).slice(-2);
    return md;
  }
  return String(v);
}

/** 학생ID를 적는 열을 일반 텍스트로 고정하고, 이미 날짜로 바뀐 값을 복구한다. */
function rbFixIdTextColumns_(ss, sh, n) {
  var tz = ss.getSpreadsheetTimeZone();
  ['분리배정(학생ID)', '같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)'].forEach(function (h) {
    var range = sh.getRange(2, rbCol_(h, sh), n, 1);
    var vals = range.getValues();
    var changed = false;
    var fixed = vals.map(function (r) {
      var t = rbIdCellText_(r[0], tz);
      if (t !== r[0]) changed = true;
      return [t];
    });
    range.setNumberFormat('@');
    if (changed) range.setValues(fixed);
  });
}

function rbApplyRosterValidation_(ss, cfg) {
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  var n = Math.max(sh.getLastRow() - 1, 1);
  var DV = SpreadsheetApp.newDataValidation;
  var settings = ss.getSheetByName(RB.SHEET.SETTINGS);
  rbFixIdTextColumns_(ss, sh, n);
  sh.getRange(2, rbCol_('성별', sh), n, 1).setDataValidation(DV().requireValueInList(RB.GENDERS, true).build());
  sh.getRange(2, rbCol_('학업성취', sh), n, 1).setDataValidation(DV().requireValueInList(RB.LEVELS, true).build());
  // 성향·강점·지원필요점: '여러 항목 선택 허용'은 스크립트로 켤 수 없어 사용자가 한 번 켜야 한다.
  // 이미 규칙이 있으면(사용자가 다중 선택을 켠 경우 포함) 덮어쓰지 않고 2행 규칙을 전체 행에 복사한다.
  var listCols = rbSettingsListCols_(settings);
  [['성향', '성향 목록'], ['강점', '강점 목록'], ['지원필요점', '지원필요점 목록']].forEach(function (pair) {
    var lc = rbLetter_(listCols[pair[1]]);
    pair = [pair[0], lc + '11:' + lc + '30'];
    var col = rbCol_(pair[0], sh);
    var range = sh.getRange(2, col, n, 1);
    var head = sh.getRange(2, col);
    if (head.getDataValidation()) {
      head.copyTo(range, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
    } else {
      range.setDataValidation(DV().requireValueInRange(settings.getRange(pair[1]), true).setAllowInvalid(true).build());
    }
  });
  sh.getRange(2, rbCol_('쌍둥이·형제 배치', sh), n, 1)
    .setDataValidation(DV().requireValueInList(['분리', '같은 반', '상관없음'], true).build());
  var classList = [];
  for (var c = 1; c <= cfg.k; c++) classList.push(String(c));
  sh.getRange(2, rbCol_('고정반', sh), n, 1).setDataValidation(DV().requireValueInList(classList, true).build());
  sh.getRange(2, rbCol_('배정반', sh), n, 1).setDataValidation(DV().requireValueInList(classList, true).build());
  // 체크박스: 기존 값(TRUE/FALSE/빈칸)을 유지하며 적용
  RB.FLAGS.forEach(function (flag) {
    var flagRange = sh.getRange(2, rbCol_(flag, sh), n, 1);
    var flagVals = flagRange.getValues().map(function (r) {
      return [r[0] === true || String(r[0]).toUpperCase() === 'TRUE'];
    });
    flagRange.insertCheckboxes();
    flagRange.setValues(flagVals);
  });
  // 조건부 서식: 요주의 등 체크된 학생 줄의 이름 강조, 고정반 강조, 이름 있고 성별 빈 칸 강조
  var nameCol = rbCol_('이름', sh);
  var genderCol = rbCol_('성별', sh);
  var nameRange = sh.getRange(2, nameCol, n, 1);
  var genderRange = sh.getRange(2, genderCol, n, 1);
  var rules = [];
  var nameLetter = rbLetter_(nameCol), genderLetter = rbLetter_(genderCol);
  // 체크박스 특성이 하나라도 체크된 학생의 이름을 연하게 강조(어느 특성인지는 체크 칸에서 확인)
  if (RB.FLAGS.length) {
    var anyFlag = RB.FLAGS.map(function (f) { return '$' + rbLetter_(rbCol_(f, sh)) + '2=TRUE'; }).join(',');
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=OR(' + anyFlag + ')').setBackground('#fce5cd').setRanges([nameRange]).build());
  }
  var fixRange = sh.getRange(2, rbCol_('고정반', sh), n, 1);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenCellNotEmpty().setBackground(RB.FIX_COLOR).setRanges([fixRange]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(TRIM($' + nameLetter + '2)<>"",TRIM($' + genderLetter + '2)="")')
    .setBackground(RB.FIX_COLOR).setRanges([genderRange]).build());
  sh.setConditionalFormatRules(rules);
}

/** [설정] 10행 머리글에서 목록 이름별 열 번호(없으면 새 배치 E·F·G) */
function rbSettingsListCols_(settings) {
  var names = Object.keys(RB.DEFAULT_LISTS), out = {};
  var head = settings.getRange(10, 4, 1, 4).getValues()[0];
  names.forEach(function (name, i) {
    var heads = head.map(function (v) { return String(v || '').trim(); });
    var at = heads.indexOf(name);
    Object.keys(RB.LEGACY_LIST_NAMES).forEach(function (old) {
      if (at < 0 && RB.LEGACY_LIST_NAMES[old] === name) at = heads.indexOf(old);
    });
    out[name] = at >= 0 ? 4 + at : 5 + i;
  });
  return out;
}

function rbLetter_(col) {
  var s = '';
  while (col > 0) { var m = (col - 1) % 26; s = String.fromCharCode(65 + m) + s; col = (col - m - 1) / 26; }
  return s;
}


function rbReadStudents_(ss) {
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var idx = rbHeaderMap_(sh);
  var vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  var required = ['학생ID', '현재반', '번호', '이름', '성별', '학업성취', '성향', '강점', '지원필요점',
    '분리배정(학생ID)', '같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)', '쌍둥이·형제 배치',
    '고정반', '메모', '배정반', '새번호'].concat(RB.FLAGS);
  required.forEach(function (name) {
    if (!idx[name]) {
      throw new Error('학생명단 헤더를 찾을 수 없습니다: ' + name
        + (RB.FLAGS.indexOf(name) >= 0 ? ' — [설정] ②-1 체크박스 특성을 바꾼 뒤에는 [반편성 > ① 초기 설정]을 실행하세요.' : ''));
    }
  });
  var tz = ss.getSpreadsheetTimeZone ? ss.getSpreadsheetTimeZone() : 'Asia/Seoul';
  var out = [];
  vals.forEach(function (r, i) {
    var name = String(r[idx['이름'] - 1] || '').trim();
    if (!name) return;
    var cur = parseInt(r[idx['현재반'] - 1], 10) || 0;
    var no = parseInt(r[idx['번호'] - 1], 10) || 0;
    var flags = {};
    RB.FLAGS.forEach(function (f) {
      flags[f] = r[idx[f] - 1] === true || String(r[idx[f] - 1]).toUpperCase() === 'TRUE';
    });
    var sepRaw = rbIdCellText_(r[idx['분리배정(학생ID)'] - 1], tz);
    var togRaw = rbIdCellText_(r[idx['같은반희망(학생ID)'] - 1], tz);
    var togHardRaw = rbIdCellText_(r[idx['같은반필수(학생ID)'] - 1], tz);
    var sepRefs = rbParseIdRefs_(sepRaw);
    var togRefs = rbParseIdRefs_(togRaw);
    var togHardRefs = rbParseIdRefs_(togHardRaw);
    var rawId = String(r[idx['학생ID'] - 1] || '').trim();
    var avgRaw = idx['평균점수'] ? r[idx['평균점수'] - 1] : '';
    out.push({
      sepGroups: sepRefs.groups,
      togGroups: togRefs.groups,
      togHardGroups: togHardRefs.groups,
      avg: (avgRaw === '' || avgRaw === null || isNaN(Number(avgRaw))) ? null : Number(avgRaw),
      row: i + 2,
      id: rbNormId_(rawId) || '',
      cur: cur,
      no: no,
      name: name,
      gender: String(r[idx['성별'] - 1] || '').trim(),
      level: String(r[idx['학업성취'] - 1] || '').trim(),
      types: rbParseTags(r[idx['성향'] - 1]),
      strengths: rbParseTags(r[idx['강점'] - 1]),
      needs: rbParseTags(r[idx['지원필요점'] - 1]),
      flags: flags,
      sepRaw: sepRaw,
      sepIds: sepRefs.ids,
      sepBad: sepRefs.bad,
      togRaw: togRaw,
      togIds: togRefs.ids,
      togBad: togRefs.bad,
      togHardRaw: togHardRaw,
      togHardIds: togHardRefs.ids,
      togHardBad: togHardRefs.bad,
      twinGroup: rbIdCellText_(r[idx['쌍둥이·형제(묶음)'] - 1], tz).trim(),
      twinMode: String(r[idx['쌍둥이·형제 배치'] - 1] || '').trim(),
      fix: parseInt(r[idx['고정반'] - 1], 10) || 0,
      assigned: parseInt(r[idx['배정반'] - 1], 10) || 0,
      newNo: parseInt(r[idx['새번호'] - 1], 10) || 0,
      memo: String(r[idx['메모'] - 1] || '')
    });
  });
  // '#묶음' 관계를 학생 쌍으로 펼치고, 묶음 관련 오류·경고는 rbValidateSt_에서 함께 보고한다.
  out.groupIssues = rbExpandRelationGroups(out, ss.getSheetByName(RB.SHEET.SETTINGS) ? rbReadSettings_(ss) : {});
  return out;
}

/** rbValidate + 관계 묶음 검사 결과 합치기 */
function rbValidateSt_(list, cfg) {
  var v = rbValidate(list, cfg);
  var g = list.groupIssues || { errors: [], warnings: [] };
  return { errors: g.errors.concat(v.errors), warnings: g.warnings.concat(v.warnings) };
}

function rbNum_(v, d) {
  var n = Number(v);
  return (v === '' || v === null || v === undefined || isNaN(n)) ? d : n;
}

function rbParseIdRefs_(raw) {
  var result = { ids: [], bad: [], groups: [] };
  String(raw || '').split(/[,，]/).forEach(function (token) {
    token = String(token).trim();
    if (!token) return;
    if (/^#\S+$/.test(token)) { if (result.groups.indexOf(token) < 0) result.groups.push(token); return; }
    var id = rbNormId_(token);
    if (id) result.ids.push(id);
    else result.bad.push(token);
  });
  return result;
}

function rbCoreOptions_(cfg) {
  return {
    k: cfg.k,
    maxSize: cfg.maxSize,
    iters: cfg.iters,
    weights: cfg.weights,
    restarts: 3,
    twinDefault: cfg.twinDefault
  };
}

function rbWriteSetting_(ss, name, value) {
  var sh = ss.getSheetByName(RB.SHEET.SETTINGS);
  var vals = sh.getRange(1, 1, sh.getLastRow(), 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0] || '').trim() === name) {
      sh.getRange(i + 1, 2).setValue(value);
      if (name === '상태') { var c = sh.getRange(i + 1, 2); if (c.setBackground) c.setBackground(rbStatusColor_(value)); }
      return;
    }
  }
  throw new Error('설정 항목을 찾을 수 없습니다: ' + name);
}

function rbBackupAssignments_(ss) {
  var roster = ss.getSheetByName(RB.SHEET.ROSTER);
  var backup = ss.getSheetByName('배정백업') || ss.insertSheet('배정백업');
  if (!backup.getLastRow()) {
    backup.getRange(1, 1, 1, 5).setValues([['백업ID', '시각', '학생ID', '배정반', '새번호']])
      .setFontWeight('bold').setBackground(RB.HEAD_COLOR);
  }
  var map = rbHeaderMap_(roster);
  var last = roster.getLastRow();
  if (last < 2) return;
  var width = roster.getLastColumn();
  var values = roster.getRange(2, 1, last - 1, width).getValues();
  var stamp = new Date();
  var backupId = String(stamp.getTime()) + '-' + String(Math.floor(Math.random() * 1000000000));
  var records = [];
  values.forEach(function (row, i) {
    var id = String(row[map['학생ID'] - 1] || '').trim();
    var assigned = row[map['배정반'] - 1];
    var newNo = row[map['새번호'] - 1];
    if (!id && !assigned && !newNo) return;
    if (!id) throw new Error('학생ID가 없는 배정 행이 있어 백업할 수 없습니다. 학생명단 A1 칸이 "학생ID"인지 확인하고 [반편성 > ① 초기 설정]을 실행하세요.');
    records.push([backupId, stamp, id, assigned || '', newNo || '']);
  });
  if (records.length) {
    backup.getRange(backup.getLastRow() + 1, 1, records.length, 5).setValues(records);
  }
  if (backup.hideSheet) backup.hideSheet();
}

function rbRestoreLastBackup() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var backup = ss.getSheetByName('배정백업');
  var roster = ss.getSheetByName(RB.SHEET.ROSTER);
  if (!backup || backup.getLastRow() < 2 || !roster) {
    ui.alert('복원할 배정 백업이 없습니다.');
    return;
  }
  if (ui.alert('이전 배정 복원', '가장 최근 백업으로 현재 배정반·새번호를 덮어쓸까요?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  var records = backup.getRange(2, 1, backup.getLastRow() - 1, 5).getValues();
  var latestId = '';
  var latestTime = -1;
  records.forEach(function (r) {
    var time = r[1] instanceof Date ? r[1].getTime() : new Date(r[1]).getTime();
    if (time > latestTime || (time === latestTime && String(r[0]) > latestId)) {
      latestTime = time;
      latestId = String(r[0]);
    }
  });
  var byIdLists = {};
  records.forEach(function (r) {
    if (String(r[0]) !== latestId) return;
    var item = { id: String(r[2] || ''), assigned: r[3], newNo: r[4] };
    if (item.id) {
      if (!byIdLists[item.id]) byIdLists[item.id] = [];
      byIdLists[item.id].push(item);
    }
  });
  var byId = {};
  var duplicateIds = [];
  Object.keys(byIdLists).forEach(function (id) {
    if (byIdLists[id].length === 1) byId[id] = byIdLists[id][0];
    else duplicateIds.push(id);
  });
  if (duplicateIds.length) {
    ui.alert('백업에 중복 학생ID가 있어 복원할 수 없습니다: ' + duplicateIds.join(', '));
    return;
  }
  var map = rbHeaderMap_(roster);
  var last = roster.getLastRow();
  var vals = roster.getRange(2, 1, Math.max(last - 1, 1), roster.getLastColumn()).getValues();
  var currentRows = {};
  vals.forEach(function (row, i) {
    var id = String(row[map['학생ID'] - 1] || '').trim();
    if (!id) return;
    if (currentRows[id] !== undefined) duplicateIds.push(id);
    else currentRows[id] = i;
  });
  if (duplicateIds.length) {
    ui.alert('현재 명단에 중복 학생ID가 있어 복원할 수 없습니다: ' + duplicateIds.join(', '));
    return;
  }
  var assignments = vals.map(function () { return ['']; });
  var numbers = vals.map(function () { return ['']; });
  Object.keys(byId).forEach(function (id) {
    var index = currentRows[id];
    if (index === undefined) return;
    assignments[index] = [byId[id].assigned || ''];
    numbers[index] = [byId[id].newNo || ''];
  });
  roster.getRange(2, map['배정반'], assignments.length, 1).setValues(assignments);
  roster.getRange(2, map['새번호'], numbers.length, 1).setValues(numbers);
  var cfg = rbReadSettings_(ss);
  var students = rbReadStudents_(ss);
  var validation = rbValidateSt_(students, cfg);
  if (validation.errors.length) {
    rbBuildCheck_(ss, cfg, validation, []);
    rbWriteSetting_(ss, '상태', '복원 완료 — 입력 오류');
    ui.alert('백업을 복원했지만 현재 입력 오류가 있습니다. [배정점검]을 확인하세요.');
    return;
  }
  rbBuildDashboard_(ss, cfg);
  var check = rbBuildCheck_(ss, cfg, validation);
  rbBuildNewList_(ss, cfg, check);
  rbWriteSetting_(ss, '상태', '최신');
  ui.alert('가장 최근 배정 백업을 복원했습니다.');
}


/* =========================== 자동 배정 실행 =========================== */

function rbAutoAssign() {
  var started = Date.now();
  var ss;
  try {
    ss = SpreadsheetApp.getActive();
    var ui = SpreadsheetApp.getUi();
    if (!ss.getSheetByName(RB.SHEET.ROSTER)) { ui.alert('먼저 [반편성 > ① 초기 설정]을 실행하세요.'); return; }
    var cfg = rbReadSettings_(ss);
    // 마지막 ① 초기 설정 뒤 반 수·명단 칸 수·체크박스 특성이 바뀌었으면 먼저 적용
    var savedSig = PropertiesService.getDocumentProperties().getProperty(RB_SIG_PROP);
    if (!savedSig) rbSaveStructSig_(cfg);
    else if (savedSig !== rbStructSig_(cfg) || cfg.status === '초기 설정 필요') {
      ss.toast('설정이 바뀌어 ① 초기 설정을 먼저 적용합니다…', '▶ 자동 반 배정', -1);
      if (rbSetup() === false) return;
      cfg = rbReadSettings_(ss);
      ss.toast('설정 적용 완료. 이어서 자동 배정합니다…', '▶ 자동 반 배정', -1);
    }
    var st = rbReadStudents_(ss);
    var validation = rbValidateSt_(st, cfg);
    if (st.length < cfg.k) {
      validation.errors.push({
        kind: '학생 수 부족',
        who: '학생명단',
        msg: '입력 학생 수(' + st.length + '명)가 새 학년 반 수(' + cfg.k + '개)보다 적습니다.'
      });
    }
    if (validation.errors.length) {
      rbBuildCheck_(ss, cfg, validation, []);
      rbWriteSetting_(ss, '상태', '입력 오류 — 배정 중단');
      ui.alert('입력 오류가 있어 배정을 중단했습니다. [배정점검]을 확인하세요.');
      return;
    }
    var already = st.filter(function (s) { return s.assigned; }).length;
    if (already) {
      var ans = ui.alert('자동 반 배정', '이미 배정반이 입력된 학생이 ' + already + '명 있습니다.\n덮어쓰고 새로 배정할까요? (고정반은 그대로 지킵니다)', ui.ButtonSet.YES_NO);
      if (ans !== ui.Button.YES) return;
    }
    rbBackupAssignments_(ss);
    ss.toast('배정 중입니다… (10~40초)', '반편성', 30);
    var res = rbAssignCore(st, rbCoreOptions_(cfg));
    var nums = rbNumber(st, res.cls, cfg.k, cfg.numbering);
    rbWriteAssignment_(ss, st, res.cls, nums);
    SpreadsheetApp.flush();
    rbBuildDashboard_(ss, cfg);
    var check = rbBuildCheck_(ss, cfg, validation, res.violations || []);
    rbBuildNewList_(ss, cfg, check);
    rbWriteSetting_(ss, '상태', (check.incompleteCount || (check.hardViolationCount && !cfg.exceptionReason)) ? '확인 필요' : '최신');
    ss.setActiveSheet(ss.getSheetByName(RB.SHEET.DASH));
    var msg = st.length + '명을 ' + cfg.k + '개 반에 배정했습니다.';
    if (check.hardViolationCount || check.incompleteCount) msg += '\n분리·필수 같은 반·쌍둥이 같은 반·고정 위반 또는 미배정 학생이 있습니다. 최종 명렬표 상태를 [배정점검]에서 확인하세요.';
    else if (check.issueCount) msg += '\n[배정점검]에 확인할 항목이 ' + check.issueCount + '개 있습니다.';
    ui.alert('자동 반 배정 완료', msg, ui.ButtonSet.OK);
  } finally {
    if (ss && ss.getSheetByName(RB.SHEET.SETTINGS)) {
      rbEnsureSettingRows_(ss.getSheetByName(RB.SHEET.SETTINGS));
      rbWriteSetting_(ss, '마지막 실행 시간(초)', Math.round((Date.now() - started) / 100) / 10);
    }
  }
}

/*
 * ② 자동 배정 진행 창: 설정 확인(바뀌었으면 ① 단계 먼저) → 입력 확인 → 배정 계산·쓰기 → 현황·점검 만들기.
 * 덮어쓰기 확인은 창 안에서 한다. rbAutoAssign()은 창 없이 같은 일을 한다.
 */
function rbAssignDialog() { rbProgressDialog_('assign', '▶ ② 자동 반 배정', 420); }

/** {needSetup} / {error} / {already, n, k} */
function rbAssignPrecheck() {
  var ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(RB.SHEET.ROSTER)) return { needSetup: true };
  var cfg = rbReadSettings_(ss);
  var savedSig = PropertiesService.getDocumentProperties().getProperty(RB_SIG_PROP);
  if (!savedSig) rbSaveStructSig_(cfg);
  else if (savedSig !== rbStructSig_(cfg) || cfg.status === '초기 설정 필요') return { needSetup: true };
  var st = rbReadStudents_(ss);
  var validation = rbValidateSt_(st, cfg);
  if (st.length < cfg.k) {
    validation.errors.push({ kind: '학생 수 부족', who: '학생명단',
      msg: '입력 학생 수(' + st.length + '명)가 새 학년 반 수(' + cfg.k + '개)보다 적습니다.' });
  }
  if (validation.errors.length) {
    rbBuildCheck_(ss, cfg, validation, []);
    rbWriteSetting_(ss, '상태', '입력 오류 — 배정 중단');
    ss.setActiveSheet(ss.getSheetByName(RB.SHEET.CHECK));
    return { error: '입력 오류 ' + validation.errors.length + '건이 있어 배정을 멈췄습니다. [배정점검] 탭을 확인하세요.' };
  }
  return { already: st.filter(function (s) { return s.assigned; }).length, n: st.length, k: cfg.k };
}

function rbAssignCompute() {
  var ss = SpreadsheetApp.getActive();
  var cfg = rbReadSettings_(ss);
  var st = rbReadStudents_(ss);
  rbBackupAssignments_(ss);
  var res = rbAssignCore(st, rbCoreOptions_(cfg));
  var nums = rbNumber(st, res.cls, cfg.k, cfg.numbering);
  rbWriteAssignment_(ss, st, res.cls, nums);
  SpreadsheetApp.flush();
  return { violations: res.violations || [] };
}

function rbAssignFinish(violations, seconds) {
  var ss = SpreadsheetApp.getActive();
  var cfg = rbReadSettings_(ss);
  var st = rbReadStudents_(ss);
  var validation = rbValidateSt_(st, cfg);
  rbBuildDashboard_(ss, cfg);
  var check = rbBuildCheck_(ss, cfg, validation, violations || []);
  rbBuildNewList_(ss, cfg, check);
  rbWriteSetting_(ss, '상태', (check.incompleteCount || (check.hardViolationCount && !cfg.exceptionReason)) ? '확인 필요' : '최신');
  rbEnsureSettingRows_(ss.getSheetByName(RB.SHEET.SETTINGS));
  if (seconds) rbWriteSetting_(ss, '마지막 실행 시간(초)', Math.round(Number(seconds) * 10) / 10);
  ss.setActiveSheet(ss.getSheetByName(RB.SHEET.DASH));
  var msg = st.length + '명을 ' + cfg.k + '개 반에 배정했습니다.';
  var warn = false;
  if (check.hardViolationCount || check.incompleteCount) { warn = true; msg += '\n분리·필수 같은 반·쌍둥이 같은 반·고정 위반 또는 미배정 학생이 있습니다. [배정점검]에서 확인하세요.'; }
  else if (check.issueCount) msg += '\n[배정점검]에 확인할 항목이 ' + check.issueCount + '개 있습니다.';
  return { msg: msg, warn: warn };
}

function rbWriteAssignment_(ss, st, cls, nums) {
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  var last = sh.getLastRow();
  var map = rbHeaderMap_(sh);
  var count = Math.max(last - 1, 1);
  var assignments = [];
  var numbers = [];
  for (var i = 0; i < count; i++) {
    assignments.push(['']);
    numbers.push(['']);
  }
  st.forEach(function (s, i) {
    assignments[s.row - 2] = [cls[i] ? cls[i] : ''];
    numbers[s.row - 2] = [cls[i] ? nums[i] : ''];
  });
  sh.getRange(2, map['배정반'], count, 1).setValues(assignments);
  sh.getRange(2, map['새번호'], count, 1).setValues(numbers);
}

function rbEvaluateCurrent() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var cfg = rbReadSettings_(ss);
  var st = rbReadStudents_(ss);
  var validation = rbValidateSt_(st, cfg);
  if (validation.errors.length) {
    rbBuildCheck_(ss, cfg, validation, []);
    ui.alert('입력 오류가 있어 평가할 수 없습니다. [배정점검]을 확인하세요.');
    return;
  }
  if (!st.length || st.some(function (s) { return s.assigned < 1 || s.assigned > cfg.k; })) {
    ui.alert('모든 학생에게 유효한 배정반을 입력한 뒤 평가하세요.');
    return;
  }
  var result = rbEvaluate(st, rbCoreOptions_(cfg));
  ui.alert('현재 배정 점수: ' + (Math.round(result.cost * 100) / 100) + '\n위반: ' + result.violations.length + '건');
}

function rbRefreshAll() {
  var ss = SpreadsheetApp.getActive();
  var cfg = rbReadSettings_(ss);
  rbApplyScoreVisibility_(ss);
  var st = rbReadStudents_(ss);
  var validation = rbValidateSt_(st, cfg);
  if (validation.errors.length) {
    rbBuildCheck_(ss, cfg, validation, []);
    rbWriteSetting_(ss, '상태', '입력 오류 — 새로고침 중단');
    ss.toast('입력 오류가 있어 새로고침을 중단했습니다. 배정점검을 확인하세요.', '반편성', 8);
    return;
  }
  var cls = st.map(function (s) { return s.assigned; });
  var nums = rbNumber(st, cls, cfg.k, cfg.numbering);
  rbWriteAssignment_(ss, st, cls, nums);
  SpreadsheetApp.flush();
  rbBuildDashboard_(ss, cfg);
  var check = rbBuildCheck_(ss, cfg, validation);
  rbBuildNewList_(ss, cfg, check);
  rbWriteSetting_(ss, '상태', (check.incompleteCount || (check.hardViolationCount && !cfg.exceptionReason)) ? '확인 필요' : '최신');
  ss.toast('새로고침 완료. 배정점검 확인 항목: ' + check.issueCount + '개', '반편성', 6);
}

function rbClearAssignment() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  if (ui.alert('배정 결과 지우기', '학생명단의 배정반·새번호를 모두 지울까요? (이름·특성은 그대로)', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  rbBackupAssignments_(ss);
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  var map = rbHeaderMap_(sh);
  sh.getRange(2, map['배정반'], Math.max(sh.getLastRow() - 1, 1), 1).clearContent();
  sh.getRange(2, map['새번호'], Math.max(sh.getLastRow() - 1, 1), 1).clearContent();
  rbRefreshAll();
}

/* =========================== 반별현황 =========================== */

function rbBuildDashboard_(ss, cfg) {
  var sh = rbEnsureSheet_(ss, RB.SHEET.DASH);
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.clear(); sh.clearConditionalFormatRules && sh.clearConditionalFormatRules();
  if (sh.getMaxColumns()) sh.showColumns(1, sh.getMaxColumns());
  var roster = ss.getSheetByName(RB.SHEET.ROSTER);
  var R = "'" + RB.SHEET.ROSTER + "'!";
  function colRef(h) { var L = rbLetter_(rbCol_(h, roster)); return R + '$' + L + '$2:$' + L; }
  var CLS = colRef('배정반'), NAME = colRef('이름');
  var k = cfg.k;
  var students = rbReadStudents_(ss);
  sh.getRange('A1').setValue('반별 현황 (학생명단의 [배정반] 기준, 실시간 반영)').setFontSize(14).setFontWeight('bold');
  sh.getRange('A2').setValue('새로고침 때 다시 만들어지는 탭입니다. 메모는 다른 탭에 적으세요. 평균과 2명 이상 차이는 붉게 표시됩니다.');

  var rules = [];
  function table(startRow, title, headers, cellFormula, opts) {
    opts = opts || {};
    sh.getRange(startRow, 1).setValue(title).setFontWeight('bold');
    var hr = startRow + 1;
    sh.getRange(hr, 1, 1, headers.length + 1).setValues([['반'].concat(headers)])
      .setFontWeight('bold').setBackground(RB.HEAD_COLOR).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    var rows = [];
    for (var c = 1; c <= k; c++) {
      var row = [c + '반'];
      headers.forEach(function (h, j) { row.push(cellFormula(c, h, j, hr + c)); });
      rows.push(row);
    }
    sh.getRange(hr + 1, 1, k, headers.length + 1).setValues(rows);
    var first = hr + 1, lastR = hr + k;
    var tot = ['합계'], avg = ['평균'];
    headers.forEach(function (h, j) {
      var L = rbLetter_(j + 2);
      tot.push(opts.noTotal && opts.noTotal.indexOf(h) >= 0 ? '' : '=SUM(' + L + first + ':' + L + lastR + ')');
      avg.push('=IFERROR(ROUND(AVERAGE(' + L + first + ':' + L + lastR + '),2),"")');
    });
    sh.getRange(lastR + 1, 1, 2, headers.length + 1).setValues([tot, avg]).setBackground('#f3f3f3');
    sh.getRange(hr, 1, k + 3, headers.length + 1).setBorder(true, true, true, true, true, true, '#bbbbbb', SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(first, 2, k + 2, headers.length).setHorizontalAlignment('center');
    // 편차 강조
    headers.forEach(function (h, j) {
      if (opts.noHighlight && opts.noHighlight.indexOf(h) >= 0) return;
      var L = rbLetter_(j + 2);
      var rng = sh.getRange(first, j + 2, k, 1);
      rules.push(SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=ABS(' + L + first + '-AVERAGE($' + L + '$' + first + ':$' + L + '$' + lastR + '))>=2')
        .setBackground(RB.FLAG_COLOR).setRanges([rng]).build());
    });
    return { header: hr, first: first, last: lastR, end: lastR + 2 };
  }

  var main = ['인원', '남', '여', '상', '중', '하', '학업성취 지수', '평균점수'].concat(RB.FLAGS);
  var t1 = table(4, '① 기본 구성', main, function (c, h, j, r) {
    var base = 'COUNTIFS(' + CLS + ',' + c + ',' + NAME + ',"<>"';
    if (h === '인원') return '=' + base + ')';
    if (h === '남' || h === '여') return '=' + base + ',' + colRef('성별') + ',"' + h + '")';
    if (RB.LEVELS.indexOf(h) >= 0) return '=' + base + ',' + colRef('학업성취') + ',"' + h + '")';
    if (h === '평균점수') return '=IFERROR(ROUND(AVERAGEIFS(' + colRef('평균점수') + ',' + CLS + ',' + c + '),1),"")';
    if (h === '학업성취 지수') return '=IFERROR(ROUND((E' + r + '*3+F' + r + '*2+G' + r + ')/(E' + r + '+F' + r + '+G' + r + '),2),"")';
    return '=' + base + ',' + colRef(h) + ',TRUE)';
  }, { noTotal: ['학업성취 지수', '평균점수'], noHighlight: ['학업성취 지수', '평균점수'] });
  sh.getRange(5, main.indexOf('학업성취 지수') + 2).setNote('학업성취 지수 = (상×3 + 중×2 + 하×1) ÷ 인원. 반끼리 값이 비슷할수록 학업성취가 고르게 섞인 것입니다. 평균과 0.15 이상 차이 나면 칸이 칠해집니다.');
  var avL = rbLetter_(main.indexOf('평균점수') + 2);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + avL + t1.first + '<>"",ABS(' + avL + t1.first + '-AVERAGE($' + avL + '$' + t1.first + ':$' + avL + '$' + t1.last + '))>=3)')
    .setBackground(RB.FLAG_COLOR).setRanges([sh.getRange(t1.first, main.indexOf('평균점수') + 2, k, 1)]).build());
  // 학업성취 지수 편차 강조(0.15 이상)
  var hiL = rbLetter_(main.indexOf('학업성취 지수') + 2);
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND(' + hiL + t1.first + '<>"",ABS(' + hiL + t1.first + '-AVERAGE($' + hiL + '$' + t1.first + ':$' + hiL + '$' + t1.last + '))>=0.15)')
    .setBackground(RB.FLAG_COLOR).setRanges([sh.getRange(t1.first, main.indexOf('학업성취 지수') + 2, k, 1)]).build());

  var catMaxCols = 0; // 분포표 중 가장 넓은 표의 항목 수 (그래프가 표를 가리지 않도록)
  function catTable(startRow, title, listItems, field) {
    var fieldKey = field === '성향' ? 'types' : field === '강점' ? 'strengths' : 'needs';
    // 설정 목록에 없는 태그(예전 이름 등)도 배정 계산에는 들어가므로 '(목록 외)' 열로 함께 보여 준다
    var extras = rbExtraTags_(students, fieldKey, listItems);
    // 지원필요점 표 맨 앞: 지원필요점이 하나라도 있는 학생 수 (배정 때 이것도 고르게 맞춘다)
    var ANY = '\u0000any';
    var items = (fieldKey === 'needs' ? [ANY] : []).concat(listItems, extras);
    catMaxCols = Math.max(catMaxCols, items.length);
    if (!items.length) return { end: startRow - 2 };
    sh.getRange(startRow, 1).setValue(title + (extras.length ? '  — 맨 뒤 "(목록 외)" 열은 설정 목록에 없는 태그(예전 이름 등): 목록 항목으로 다시 골라 주세요' : ''))
      .setFontWeight('bold');
    var hr = startRow + 1;
    var labels = items.map(function (t) {
      return t === ANY ? '지원 학생 수' : extras.indexOf(t) >= 0 ? '(목록 외) ' + t : t;
    });
    sh.getRange(hr, 1, 1, items.length + 1).setValues([['반'].concat(labels)])
      .setFontWeight('bold').setBackground(RB.HEAD_COLOR).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
    if (extras.length) sh.getRange(hr, items.length - extras.length + 2, 1, extras.length).setBackground(RB.FIX_COLOR);
    if (items[0] === ANY) sh.getRange(hr, 2).setBackground('#cfe2f3');
    var values = [];
    for (var c = 1; c <= k; c++) {
      var line = [c + '반'];
      var seenIds = {};
      items.forEach(function (tag) {
        var count = students.filter(function (student) {
          if (student.assigned !== c || !student.id) return false;
          if (!seenIds[tag]) seenIds[tag] = {};
          if (seenIds[tag][student.id]) return false;
          if (tag === ANY ? !student[fieldKey].length : student[fieldKey].indexOf(tag) < 0) return false;
          seenIds[tag][student.id] = true;
          return true;
        }).length;
        line.push(count);
      });
      values.push(line);
    }
    var first = hr + 1, lastR = hr + k;
    sh.getRange(first, 1, values.length, items.length + 1).setValues(values);
    var totals = ['합계'], averages = ['평균'];
    items.forEach(function (tag, index) {
      var total = values.reduce(function (sum, line) { return sum + line[index + 1]; }, 0);
      totals.push(total);
      averages.push(k ? Math.round(total / k * 100) / 100 : '');
    });
    sh.getRange(lastR + 1, 1, 2, items.length + 1).setValues([totals, averages]).setBackground('#f3f3f3');
    sh.getRange(hr, 1, k + 3, items.length + 1)
      .setBorder(true, true, true, true, true, true, '#bbbbbb', SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(first, 2, k + 2, items.length).setHorizontalAlignment('center');
    return { header: hr, first: first, last: lastR, end: lastR + 2 };
  }
  var t2 = catTable(t1.end + 3, '② 성향 분포', cfg.lists.types, '성향');
  var t3 = catTable(t2.end + 3, '③ 지원필요점 분포', cfg.lists.needs, '지원필요점');
  var t4 = catTable(t3.end + 3, '④ 강점 분포', cfg.lists.strengths, '강점');
  var prev = []; for (var p = 1; p <= cfg.curK; p++) prev.push('현재 ' + p + '반');
  var t5 = table(t4.end + 3, '⑤ 이전 반 구성 (새 반에 현재 각 반 학생이 몇 명씩 오는지)', prev, function (c, h, j) {
    return '=COUNTIFS(' + CLS + ',' + c + ',' + NAME + ',"<>",' + colRef('현재반') + ',' + (j + 1) + ')';
  });
  sh.setConditionalFormatRules(rules);
  sh.setColumnWidth(1, 60);
  sh.setColumnWidths(2, Math.max(14, main.length + 1), 72);
  sh.setFrozenColumns(1);
  // 쓰지 않는 열 숨김: 통지표 성적이 없으면 평균점수, 학업성취 가중치 0이면 상·중·하·학업성취 지수
  if (!cfg.useReport) sh.hideColumns(main.indexOf('평균점수') + 2);
  if (Number((cfg.weights || {})['학업성취']) === 0) {
    ['상', '중', '하', '학업성취 지수'].forEach(function (h) { sh.hideColumns(main.indexOf(h) + 2); });
  }

  // 그래프
  try {
    var chartCol = Math.max(main.length, catMaxCols, cfg.curK) + 3;
    // 그래프(폭 520px)가 시트 오른쪽 끝에 걸리면 Sheets가 왼쪽으로 밀어 표를 가리므로 열을 넉넉히 확보
    if (sh.getMaxColumns() < chartCol + 7) sh.insertColumnsAfter(sh.getMaxColumns(), chartCol + 7 - sh.getMaxColumns());
    var hr = t1.header, lr = t1.last;
    function colRange(name) { var cc = main.indexOf(name) + 2; return sh.getRange(hr, cc, k + 1, 1); }
    var labels = sh.getRange(hr, 1, k + 1, 1);
    var ch1 = sh.newChart().setChartType(Charts.ChartType.COLUMN)
      .addRange(labels).addRange(sh.getRange(hr, main.indexOf('남') + 2, k + 1, 2))
      .setNumHeaders(1).setOption('title', '반별 성별 구성').setOption('isStacked', true)
      .setOption('colors', ['#4a86e8', '#e06666']).setOption('width', 520).setOption('height', 300)
      .setPosition(4, chartCol, 0, 0).build();
    sh.insertChart(ch1);
    var ch2 = sh.newChart().setChartType(Charts.ChartType.COLUMN)
      .addRange(labels).addRange(sh.getRange(hr, main.indexOf('상') + 2, k + 1, 3))
      .setNumHeaders(1).setOption('title', '반별 학업성취 구성').setOption('isStacked', true)
      .setOption('colors', ['#6aa84f', '#f1c232', '#e69138']).setOption('width', 520).setOption('height', 300)
      .setPosition(20, chartCol, 0, 0).build();
    sh.insertChart(ch2);
    if (RB.FLAGS.length) {
      var ch3 = sh.newChart().setChartType(Charts.ChartType.COLUMN)
        .addRange(labels).addRange(sh.getRange(hr, main.indexOf(RB.FLAGS[0]) + 2, k + 1, RB.FLAGS.length))
        .setNumHeaders(1).setOption('title', '반별 체크박스 특성 학생 수').setOption('width', 520).setOption('height', 300)
        .setPosition(36, chartCol, 0, 0).build();
      sh.insertChart(ch3);
    }
    if (cfg.lists.types.length) {
      var ch4 = sh.newChart().setChartType(Charts.ChartType.COLUMN)
        .addRange(sh.getRange(t2.header, 1, k + 1, 1)).addRange(sh.getRange(t2.header, 2, k + 1, cfg.types.length))
        .setNumHeaders(1).setOption('title', '반별 성향 분포').setOption('isStacked', true)
        .setOption('width', 520).setOption('height', 300)
        .setPosition(52, chartCol, 0, 0).build();
      sh.insertChart(ch4);
    }
  } catch (e) {
    ss.toast('그래프를 만들지 못했습니다: ' + e.message, '반편성', 8);
  }
}

/** 학생들이 입력한 태그 중 설정 목록에 없는 것(처음 나온 순서). 순수 함수. */
function rbExtraTags_(students, fieldKey, listItems) {
  var known = {}, out = [];
  (listItems || []).forEach(function (t) { known[t] = true; });
  (students || []).forEach(function (st) {
    (st[fieldKey] || []).forEach(function (t) {
      if (t && !known[t]) { known[t] = true; out.push(t); }
    });
  });
  return out;
}

/* =========================== 새반명단 =========================== */

function rbBuildNewList_(ss, cfg, check) {
  var sh = rbEnsureSheet_(ss, RB.SHEET.NEWLIST);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear();
  var st = rbReadStudents_(ss);
  var k = cfg.k, W = 6; // 새번호, 이름, 성별, 이전 학생ID, 지원, 특성
  sh.getRange(1, 1).setValue('새 학년 반 명단 (학생명단의 배정반·새번호 기준. 고칠 때는 [③ 배정 조정 창] 또는 학생명단 배정반 수정 후 ④ 새로고침)').setFontWeight('bold');
  if (check && check.incompleteCount) {
    sh.getRange(2, 1).setValue('초안 — 미배정 학생 ' + check.incompleteCount + '명, 확정 불가')
      .setFontSize(14).setFontWeight('bold').setBackground(RB.FLAG_COLOR);
    return;
  }
  if (check && check.hardViolationCount) {
    if (!cfg.exceptionReason) {
      sh.getRange(2, 1).setValue('초안 — 분리·필수 같은 반·쌍둥이 같은 반·고정 위반 ' + check.hardViolationCount + '건, 확정 불가')
        .setFontSize(14).setFontWeight('bold').setBackground(RB.FLAG_COLOR);
      return;
    }
    sh.getRange(2, 1).setValue('예외 승인으로 명단 생성 — 사유와 날짜는 [배정점검]에서 확인')
      .setFontWeight('bold').setBackground(RB.FIX_COLOR);
  }
  var maxLen = 0, BLOCK = W + 1, GAP = 16;
  var widths = [36, 72, 36, 52, 96, 200]; // 번호, 이름, 성별, 이전, 지원, 특성
  var colors = ['#dbe8fb', '#e6f4ea', '#fef3e0', '#f3e8fd', '#fce8f3', '#e0f2f1'];
  var lists = [];
  for (var c = 1; c <= k; c++) {
    var list = st.filter(function (s) { return s.assigned === c; });
    list.sort(function (a, b) { return (a.newNo || 0) - (b.newNo || 0); });
    lists.push(list);
    maxLen = Math.max(maxLen, list.length);
  }
  // 열 너비: 반 블록(6열) + 사이 열(좁게). 예전 실행에서 남은 오른쪽 열도 기본 너비로 되돌린다.
  var totalCols = k * BLOCK;
  if (sh.getMaxColumns() < totalCols) sh.insertColumnsAfter(sh.getMaxColumns(), totalCols - sh.getMaxColumns());
  for (var b = 0; b < k; b++) {
    var c0 = b * BLOCK + 1;
    for (var w = 0; w < W; w++) sh.setColumnWidth(c0 + w, widths[w]);
    sh.setColumnWidth(c0 + W, GAP);
  }
  if (sh.getMaxColumns() > totalCols) sh.setColumnWidths(totalCols + 1, sh.getMaxColumns() - totalCols, 100);
  lists.forEach(function (list, b) {
    var c = b + 1, col = b * BLOCK + 1, color = colors[b % colors.length];
    var m = list.filter(function (s) { return s.gender === '남'; }).length;
    var f = list.filter(function (s) { return s.gender === '여'; }).length;
    sh.getRange(3, col, 1, W).merge().setValue(c + '반  (' + list.length + '명: 남 ' + m + ', 여 ' + f + ')')
      .setFontWeight('bold').setFontSize(12).setBackground(color).setHorizontalAlignment('center');
    sh.getRange(4, col, 1, W).setValues([['번호', '이름', '성별', '이전', '지원', '특성']])
      .setFontWeight('bold').setBackground(RB.HEAD_COLOR).setHorizontalAlignment('center');
    var rows = list.map(function (s) {
      var flags = RB.FLAGS.filter(function (fl) { return s.flags[fl]; })
        .map(function (fl) {
          return fl.replace('맞춤형학습지원', '맞춤형').replace('특수교육대상', '특수')
            .replace('개별화지도', '개별화').replace('생활행동 지원필요', '생활행동');
        });
      var traits = [];
      if (s.types.length) traits.push('성향: ' + s.types.join('/'));
      if (s.strengths.length) traits.push('강점: ' + s.strengths.join('/'));
      if (s.needs.length) traits.push('지원: ' + s.needs.join('/'));
      return [s.newNo || '', s.name, s.gender, s.id, flags.join(', '), traits.join(' | ')];
    });
    var height = Math.max(rows.length, 1);
    if (rows.length) {
      sh.getRange(5, col + 3, rows.length, 1).setNumberFormat('@'); // 이전 학생ID(1-06)가 날짜로 바뀌지 않게
      sh.getRange(5, col, rows.length, W).setValues(rows);
      sh.getRange(5, col, rows.length, 4).setHorizontalAlignment('center');
      sh.getRange(5, col + 4, rows.length, 2).setHorizontalAlignment('left').setWrap(true);
    }
    sh.getRange(3, col, height + 2, W)
      .setBorder(true, true, true, true, null, null, '#8eaadb', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    sh.getRange(4, col, height + 1, W)
      .setBorder(null, null, null, null, true, true, '#d0d7e5', SpreadsheetApp.BorderStyle.SOLID);
  });
  if (maxLen) sh.getRange(5, 1, maxLen, totalCols).setVerticalAlignment('middle').setFontSize(10);
  sh.setFrozenRows(4);
}

/* =========================== 배정점검 =========================== */

function rbBuildCheck_(ss, cfg, validation, assignmentViolations) {
  var sh = rbEnsureSheet_(ss, RB.SHEET.CHECK);
  sh.clear();
  var st = rbReadStudents_(ss);
  var k = cfg.k;
  var rows = [];
  validation = validation || rbValidateSt_(st, cfg);
  var gotAssignmentViolations = assignmentViolations !== undefined;
  assignmentViolations = assignmentViolations || [];
  var hardViolationCount = 0;
  var unassignedCount = 0;
  validation.errors.forEach(function (error) {
    rows.push([error.kind || '입력 오류', String(error.who || ''), String(error.msg || '')]);
  });
  validation.warnings.forEach(function (warning) {
    rows.push([warning.kind || '입력 경고', String(warning.who || ''), String(warning.msg || '')]);
  });

  var allAssigned = st.length > 0 && st.every(function (s) { return s.assigned >= 1 && s.assigned <= k; });
  if (!validation.errors.length && allAssigned && !gotAssignmentViolations) {
    var evaluated = rbEvaluate(st, rbCoreOptions_(cfg));
    assignmentViolations = assignmentViolations.concat(evaluated.violations || []);
  }
  var labels = {
    sep: '분리배정 위반',
    together: '같은 반 희망 불일치',
    togHard: '필수 같은 반 위반',
    twinSep: '쌍둥이 분리 위반',
    twinTogether: '쌍둥이 같은 반 불일치',
    dupName: '동명이인 같은 반',
    fixed: '고정반 불일치'
  };
  var fixedReported = {};
  assignmentViolations.forEach(function (violation) {
    var left = st[violation.i];
    var right = st[violation.j];
    var type = String(violation.type || '');
    var hard = type === 'sep' || type === 'togHard' || type === 'twinSep' ||
      type === 'twinTogether' || type === 'fixed';
    if (hard) hardViolationCount++;
    if (type === 'fixed' && left) fixedReported[left.id] = true;
    rows.push([
      labels[type] || type || '배정 위반',
      (left ? left.id + ' ' + left.name : String(violation.i)) +
        (right ? ' ↔ ' + right.id + ' ' + right.name : ''),
      (left && right && left.assigned === right.assigned)
        ? '둘 다 ' + left.assigned + '반입니다.'
        : '현재 배정에서 확인이 필요합니다.'
    ]);
  });
  st.forEach(function (s) {
    if (!s.assigned || s.assigned < 1 || s.assigned > k) {
      if (!validation.errors.length) {
        rows.push(['미배정/반 번호 오류', s.id + ' ' + s.name, '배정반이 비어 있거나 설정된 반 범위를 벗어났습니다.']);
      }
      unassignedCount++;
    }
    if (s.fix && s.assigned && s.fix !== s.assigned) {
      if (!fixedReported[s.id]) {
        rows.push(['고정반 불일치', s.id + ' ' + s.name, '고정반 ' + s.fix + ' / 배정반 ' + s.assigned]);
        hardViolationCount++;
      }
    }
  });
  if (validation.errors.length && unassignedCount) {
    rows.push(['미배정 요약', '학생명단', '미배정 또는 반 번호 오류 학생 ' + unassignedCount + '명입니다. 입력 오류 수정 후 다시 배정하세요.']);
  }
  var sizes = [];
  for (var c = 1; c <= k; c++) sizes.push(st.filter(function (s) { return s.assigned === c; }).length);
  if (sizes.length) {
    var mx = Math.max.apply(null, sizes), mn = Math.min.apply(null, sizes);
    if (mx - mn > 1) rows.push(['반 인원 차이', '최대 ' + mx + '명 / 최소 ' + mn + '명', '반별 인원: ' + sizes.join(', ')]);
  }
  if (!validation.errors.length && hardViolationCount && !unassignedCount && cfg.exceptionReason) {
    var approvalTime = cfg.exceptionApprovalTime;
    if (!approvalTime) {
      approvalTime = new Date();
      rbWriteSetting_(ss, '예외 승인 일시', approvalTime);
      cfg.exceptionApprovalTime = approvalTime;
    }
    var approvalText = approvalTime instanceof Date ? approvalTime.toLocaleString() : String(approvalTime);
    rows.push(['예외 승인', cfg.exceptionReason, '승인 일시: ' + approvalText]);
  }
  sh.getRange(1, 1).setValue('배정 점검 결과').setFontSize(14).setFontWeight('bold');
  sh.getRange(2, 1).setValue('확인할 항목 ' + rows.length + '개 (하드 제약 위반 ' + hardViolationCount + '건)');
  sh.getRange(4, 1, 1, 3).setValues([['구분', '대상', '내용']]).setFontWeight('bold').setBackground(RB.HEAD_COLOR).setHorizontalAlignment('center').setVerticalAlignment('middle');
  if (rows.length) sh.getRange(5, 1, rows.length, 3).setValues(rows);
  else sh.getRange(5, 1).setValue('문제 없음 ✔');
  sh.setColumnWidth(1, 130); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 360);

  // 현재 반별 학업성취 분포: 담임마다 상·중·하 기준이 다른지 배정 전에 확인 (학업성취 가중치 0이면 생략)
  if (Number((cfg.weights || {})['학업성취']) !== 0 && st.length) {
    var lv = rbLevelByCurrentClass_(st, cfg.curK);
    var top = 5 + Math.max(rows.length, 1) + 2;
    sh.getRange(top, 1).setValue('현재 반별 학업성취 분포 (참고: 담임이 판단한 인원 그대로 새 반마다 고르게 나눕니다)').setFontWeight('bold');
    var pctOf = function (r) {
      var f = r['상'] + r['중'] + r['하'];
      return f ? '상 ' + Math.round(r['상'] / f * 100) + '% · 중 ' + Math.round(r['중'] / f * 100) + '% · 하 ' + Math.round(r['하'] / f * 100) + '%' : '';
    };
    var lvRows = lv.rows.map(function (r) {
      return [r.cls + '반 (현재)', r['상'] + ' / ' + r['중'] + ' / ' + r['하'] + (r.blank ? '  · 미입력 ' + r.blank : ''), pctOf(r)];
    });
    lvRows.push(['학년 전체', lv.total['상'] + ' / ' + lv.total['중'] + ' / ' + lv.total['하'],
      lv.totalN ? '상 ' + Math.round(lv.total['상'] / lv.totalN * 100) + '% · 중 ' + Math.round(lv.total['중'] / lv.totalN * 100) + '% · 하 ' + Math.round(lv.total['하'] / lv.totalN * 100) + '%' : '']);
    sh.getRange(top + 1, 1, 1, 3).setValues([['현재 반', '상 / 중 / 하', '비율']]).setFontWeight('bold').setBackground(RB.HEAD_COLOR).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange(top + 2, 1, lvRows.length, 3).setValues(lvRows);
  }
  return {
    issueCount: rows.length,
    blockingCount: hardViolationCount + unassignedCount,
    hardViolationCount: hardViolationCount,
    incompleteCount: unassignedCount,
    unassignedCount: unassignedCount
  };
}

/* =========================== 가상 데이터 =========================== */

function rbFillDemo() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  if (!ss.getSheetByName(RB.SHEET.ROSTER)) rbSetup();
  var cfg = rbReadSettings_(ss);
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  var last = sh.getLastRow();
  rbFixIdTextColumns_(ss, sh, Math.max(last - 1, 1));
  var map = rbHeaderMap_(sh);
  var vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  var hasReal = vals.some(function (r) {
    var name = String(r[map['이름'] - 1] || '').trim();
    return name && !rbIsDemoRow_(r, map);
  });
  if (hasReal) { ui.alert('이미 실제 학생 이름이 입력되어 있어 가상 데이터를 넣지 않습니다.'); return; }
  function pick(arr, p) { return Math.random() < (p === undefined ? 1 : p) ? arr[Math.floor(Math.random() * arr.length)] : ''; }
  function pickTags(items, probability) {
    if (Math.random() >= probability || !items.length) return '';
    var first = pick(items);
    if (items.length < 2 || Math.random() >= 0.3) return first;
    var second = pick(items);
    return first === second ? first : first + ', ' + second;
  }
  var perClass = Math.min(cfg.rowsPerClass, 30);
  var mutable = ['이름', '성별', '학업성취', '성향', '강점', '지원필요점']
    .concat(RB.FLAGS, ['분리배정(학생ID)', '같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)',
      '쌍둥이·형제 배치', '고정반', '메모', '배정반', '새번호']);
  var eligible = {};
  vals.forEach(function (row, i) {
    var cur = parseInt(row[map['현재반'] - 1], 10) || 0;
    var no = parseInt(row[map['번호'] - 1], 10) || 0;
    if (cur >= 1 && cur <= cfg.curK && no >= 1 && no <= perClass) eligible[cur + '-' + no] = i;
    mutable.forEach(function (name) {
      row[map[name] - 1] = RB.FLAGS.indexOf(name) >= 0 ? false : '';
    });
  });
  var ids = Object.keys(eligible);
  ids.forEach(function (id) {
    var i = eligible[id], row = vals[i];
    var cur = parseInt(row[map['현재반'] - 1], 10), no = parseInt(row[map['번호'] - 1], 10);
    row[map['이름'] - 1] = '가상' + cur + '-' + (no < 10 ? '0' : '') + no;
    row[map['성별'] - 1] = Math.random() < 0.5 ? '남' : '여';
    var u = Math.random();
    row[map['학업성취'] - 1] = u < 0.25 ? '상' : u < 0.8 ? '중' : '하';
    row[map['성향'] - 1] = pickTags(cfg.lists.types, 0.9);
    row[map['강점'] - 1] = pickTags(cfg.lists.strengths, 0.7);
    row[map['지원필요점'] - 1] = pickTags(cfg.lists.needs, 0.35);
    RB.FLAGS.forEach(function (flag) { row[map[flag] - 1] = Math.random() < 0.06; });
    row[map['메모'] - 1] = '가상 자료';
  });
  var twinPairs = [
    { a: '1-1', b: '2-1', group: 'T1', mode: '분리' },
    { a: '3-1', b: '4-1', group: 'T2', mode: '분리' },
    { a: '5-1', b: '6-1', group: 'T3', mode: '같은 반' }
  ];
  twinPairs.forEach(function (pair) {
    [pair.a, pair.b].forEach(function (key) {
      if (eligible[key] === undefined) return;
      var row = vals[eligible[key]];
      row[map['쌍둥이·형제(묶음)'] - 1] = pair.group;
      row[map['쌍둥이·형제 배치'] - 1] = pair.mode;
    });
  });
  function link(field, a, b) {
    if (eligible[a] === undefined || eligible[b] === undefined) return;
    vals[eligible[a]][map[field] - 1] = rbNormId_(b);
    vals[eligible[b]][map[field] - 1] = rbNormId_(a);
  }
  link('분리배정(학생ID)', '1-3', '2-3');
  link('같은반희망(학생ID)', '1-4', '2-4');
  link('같은반희망(학생ID)', '3-5', '4-5');
  link('같은반희망(학생ID)', '5-6', '6-6');
  mutable.forEach(function (name) {
    var col = map[name];
    var columnValues = vals.map(function (row) { return [row[col - 1]]; });
    sh.getRange(2, col, columnValues.length, 1).setValues(columnValues);
  });
  ss.toast('가상 학생 ' + (perClass * cfg.curK) + '명을 넣었습니다. ② 자동 반 배정을 실행해 보세요.', '반편성', 6);
}

/** 가상 데이터 줄인지: 이름이 "가상"으로 시작하거나, 메모가 "가상 자료"(가상 데이터로 만든 줄의 표시)인 줄. 순수 함수. */
function rbIsDemoRow_(row, map) {
  var name = String(row[map['이름'] - 1] === null || row[map['이름'] - 1] === undefined ? '' : row[map['이름'] - 1]).trim();
  var memo = map['메모'] ? String(row[map['메모'] - 1] === null || row[map['메모'] - 1] === undefined ? '' : row[map['메모'] - 1]).trim() : '';
  return name.indexOf('가상') === 0 || memo === '가상 자료';
}

function rbClearDemo() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  if (!sh) return;
  rbLoadFlagNames_(ss);
  rbBackupAssignments_(ss);
  var last = sh.getLastRow();
  var map = rbHeaderMap_(sh);
  var vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
  var mutable = ['이름'].concat(rbStudentFields_());
  var cleared = 0;
  vals.forEach(function (row) {
    if (rbIsDemoRow_(row, map)) {
      cleared++;
      row[map['이름'] - 1] = '';
      rbClearStudentRow_(row, map);
    }
  });
  mutable.forEach(function (name) {
    var col = map[name];
    if (!col) return;
    var columnValues = vals.map(function (row) { return [row[col - 1]]; });
    sh.getRange(2, col, columnValues.length, 1).setValues(columnValues);
  });
  rbRefreshAll();
  ss.toast('가상 데이터 ' + cleared + '줄을 지웠습니다.', '반편성', 5);
}

