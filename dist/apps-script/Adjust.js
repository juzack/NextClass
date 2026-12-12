/* =========================== 배정 조정 창 (협의·수동 조정) =========================== */

function rbOpenAdjustDialog() {
  var ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(RB.SHEET.ROSTER)) {
    SpreadsheetApp.getUi().alert('먼저 [반편성 > ① 초기 설정]을 실행하세요.');
    return;
  }
  var html = HtmlService.createHtmlOutputFromFile('AdjustDialog').setWidth(1400).setHeight(860);
  SpreadsheetApp.getUi().showModelessDialog(html, '배정 조정 (협의하며 옮기기·맞바꾸기)');
}

/** 조정 창에 보낼 자료(순수 함수). students는 rbReadStudents_ 결과, pairs는 rbBuildModel_의 관계 쌍 */
function rbAdjustPayload_(students, cfg, pairs) {
  var flags = (cfg.flags || []).map(function (f) { return { name: f.name, strict: !!f.strict }; });
  return {
    k: cfg.k,
    flags: flags,
    levels: RB.LEVELS.slice(),
    students: students.map(function (s, i) {
      return {
        i: i, row: s.row, id: s.id || '', name: s.name, gender: s.gender || '', level: s.level || '',
        cur: s.cur || 0,
        cls: (s.assigned >= 1 && s.assigned <= cfg.k) ? s.assigned : 0,
        fix: (s.fix >= 1 && s.fix <= cfg.k) ? s.fix : 0,
        flags: flags.filter(function (f) { return s.flags && s.flags[f.name]; }).map(function (f) { return f.name; }),
        types: s.types || [], strengths: s.strengths || [], needs: s.needs || [],
        memo: s.memo || ''
      };
    }),
    pairs: (pairs || []).filter(function (p) { return p.type !== 'dupName'; })
      .map(function (p) { return { a: p.i, b: p.j, type: p.type, same: !!p.wantSame }; })
  };
}

function rbAdjGetData() {
  var ss = SpreadsheetApp.getActive();
  var cfg = rbReadSettings_(ss);
  var st = rbReadStudents_(ss);
  if (!st.length) throw new Error('학생명단에 학생이 없습니다.');
  var model = rbBuildModel_(st, rbCoreOptions_(cfg));
  var data = rbAdjustPayload_(st, cfg, model.pairs);
  data.assignedCount = st.filter(function (s) { return s.assigned >= 1 && s.assigned <= cfg.k; }).length;
  return JSON.stringify(data); // null 값이 undefined로 바뀌지 않도록 문자열로 보낸다
}

/**
 * 조정 내용 검사(순수 함수): 명단이 창을 연 뒤 바뀌었는지 확인.
 * rosterById: {학생ID: {row, assigned}}  changes: [{id, from, to}]
 */
function rbAdjustCheck_(changes, rosterById, k) {
  var problems = [];
  (changes || []).forEach(function (ch) {
    var cur = rosterById[ch.id];
    if (!cur) { problems.push(ch.id + ': 학생명단에서 찾을 수 없음'); return; }
    if ((cur.assigned || 0) !== (ch.from || 0)) problems.push(ch.id + ': 창을 연 뒤 배정반이 바뀜(' + (ch.from || '미배정') + '→' + (cur.assigned || '미배정') + ')');
    if (!(ch.to >= 1 && ch.to <= k)) problems.push(ch.id + ': 옮길 반 번호가 잘못됨');
  });
  return problems;
}

/** 조정 저장: 배정반을 바꾸고 [조정기록]에 남긴 뒤 결과 탭을 새로 만든다. */
function rbAdjSave(changesJson, note) {
  var changes = JSON.parse(changesJson || '[]');
  if (!changes.length) return { ok: false, msg: '바뀐 학생이 없습니다.' };
  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.getActive();
    var cfg = rbReadSettings_(ss);
    var sh = ss.getSheetByName(RB.SHEET.ROSTER);
    var map = rbHeaderMap_(sh);
    var last = sh.getLastRow();
    var vals = sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
    var byId = {};
    vals.forEach(function (r, i) {
      var id = rbNormId_(String(r[map['학생ID'] - 1] || '').trim());
      if (id && String(r[map['이름'] - 1] || '').trim()) {
        byId[id] = { row: i + 2, assigned: parseInt(r[map['배정반'] - 1], 10) || 0, name: String(r[map['이름'] - 1]).trim() };
      }
    });
    var problems = rbAdjustCheck_(changes, byId, cfg.k);
    if (problems.length) {
      return { ok: false, msg: '저장하지 못했습니다. 창을 다시 불러온 뒤 조정하세요.\n' + problems.slice(0, 10).join('\n') };
    }
    rbBackupAssignments_(ss);
    changes.forEach(function (ch) { sh.getRange(byId[ch.id].row, map['배정반']).setValue(ch.to); });
    var log = ss.getSheetByName('조정기록');
    if (!log) {
      log = ss.insertSheet('조정기록');
      log.getRange(1, 1, 1, 6).setValues([['시각', '학생ID', '이름', '이전 배정반', '새 배정반', '협의 내용']])
        .setFontWeight('bold').setBackground(RB.HEAD_COLOR);
      log.setColumnWidth(1, 140); log.setColumnWidth(6, 360); log.setFrozenRows(1);
      rbStyleTab_(log);
    }
    var stamp = new Date();
    var rows = changes.map(function (ch) {
      return [stamp, ch.id, byId[ch.id].name, ch.from ? ch.from + '반' : '미배정', ch.to + '반', String(note || '')];
    });
    var start = log.getLastRow() + 1;
    log.getRange(start, 2, rows.length, 1).setNumberFormat('@'); // 학생ID(1-06)가 날짜로 바뀌지 않게
    log.getRange(start, 1, rows.length, 6).setValues(rows);
    SpreadsheetApp.flush();
    rbRefreshAll();
    return { ok: true, msg: changes.length + '명의 배정반을 바꾸고 [조정기록]에 남겼습니다. 반별현황·새반명단·배정점검도 새로 만들었습니다.' };
  } finally {
    lock.releaseLock();
  }
}
