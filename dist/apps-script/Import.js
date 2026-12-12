/**
 * 통지표 성적 가져오기 (초기 단일 파일판 v2의 기능을 이식)
 * - 순수 함수(rbReadXlsxSheets, rbReportRecords, rbRankLevels, rbFolderId_)는 Node 테스트 가능
 * - 학생명단은 열 이름으로 찾아 쓰며, 이름·학업성취·점수 열만 다시 쓴다.
 */

/* =========================== 통지표 파싱 (순수 함수) =========================== */

/** XML 문자 해제 */
function rbXmlDecode_(s) {
  return String(s).replace(/&#x([0-9a-fA-F]+);/g, function (m, h) { return String.fromCharCode(parseInt(h, 16)); })
    .replace(/&#(\d+);/g, function (m, d) { return String.fromCharCode(parseInt(d, 10)); })
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}
function rbAttr_(tag, name) {
  var m = tag.match(new RegExp('\\s' + name + '="([^"]*)"'));
  return m ? rbXmlDecode_(m[1]) : null;
}

/**
 * 엑셀(xlsx/xlsm) 압축을 푼 XML 문자열들로 시트 값을 읽는다.
 * files: {경로: XML문자열}, sheetNames: 읽을 시트 이름 목록
 * 반환: {시트이름: {A1: 값, ...}}
 */
function rbReadXlsxSheets(files, sheetNames) {
  var wb = files['xl/workbook.xml'];
  var rels = files['xl/_rels/workbook.xml.rels'] || '';
  if (!wb) throw new Error('엑셀 형식이 아닙니다.');
  var relMap = {};
  (rels.match(/<Relationship\b[^>]*>/g) || []).forEach(function (t) {
    var target = rbAttr_(t, 'Target') || '';
    target = target.charAt(0) === '/' ? target.slice(1) : 'xl/' + target;
    relMap[rbAttr_(t, 'Id')] = target;
  });
  var sheetPath = {};
  (wb.match(/<sheet\b[^>]*>/g) || []).forEach(function (t) {
    var m = t.match(/\s\w+:id="([^"]+)"/);
    if (m) sheetPath[rbAttr_(t, 'name')] = relMap[m[1]];
  });
  var shared = [];
  var ss = files['xl/sharedStrings.xml'];
  if (ss) {
    ss = ss.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
    var re = /<si>([\s\S]*?)<\/si>|<si\/>/g, m2;
    while ((m2 = re.exec(ss))) {
      var txt = '', inner = m2[1] || '', re2 = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, m3;
      while ((m3 = re2.exec(inner))) txt += rbXmlDecode_(m3[1]);
      shared.push(txt);
    }
  }
  var out = {};
  sheetNames.forEach(function (name) {
    var xml = files[sheetPath[name]];
    if (!xml) return;
    var cells = {};
    var re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, m;
    while ((m = re.exec(xml))) {
      var attrs = m[1], inner = m[2] || '';
      var ref = rbAttr_(' ' + attrs, 'r'), t = rbAttr_(' ' + attrs, 't');
      var v = inner.match(/<v>([\s\S]*?)<\/v>/);
      var val = null;
      if (t === 's') val = v ? shared[parseInt(v[1], 10)] : null;
      else if (t === 'inlineStr') { var it = inner.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/); val = it ? rbXmlDecode_(it[1]) : null; }
      else if (t === 'str' || t === 'e') val = v ? rbXmlDecode_(v[1]) : null;
      else if (t === 'b') val = v ? v[1] === '1' : null;
      else val = v ? Number(v[1]) : null;
      if (val !== null && val !== '') cells[ref] = val;
    }
    out[name] = cells;
  });
  return out;
}

/**
 * 통지표 시트 값 → 학생 기록.
 * 양식: 전북 "친절한 통지표" 엑셀. [기본정보] J8 = 반, [학생명단] 3행부터
 *       A 번호, B 이름, C 국어, D 국어 성취, E 수학, F 수학 성취, G 영어, H 영어 성취
 */
var RB_REPORT_FORMAT = '전북 「친절한 통지표」 엑셀 양식';
function rbReportRecords(sheets, fileName) {
  if (!sheets['학생명단']) throw new Error(RB_REPORT_FORMAT + '이 아닙니다: [학생명단] 시트가 없습니다.');
  var list = sheets['학생명단'];
  var info = sheets['기본정보'] || {};
  var cls = parseInt(info['J8'], 10);
  if (!cls) { var fm = String(fileName).match(/(\d+)\s*반|\d-(\d+)/); cls = fm ? parseInt(fm[1] || fm[2], 10) : 0; }
  var recs = [];
  for (var r = 3; r <= 242; r++) {
    var name = String(list['B' + r] || '').trim();
    var no = parseInt(list['A' + r], 10) || (r - 2);
    if (!name || name === '전출') continue;
    var rec = { cls: cls, no: no, name: name, file: fileName, scores: {}, levels: {} };
    [['국어', 'C', 'D'], ['수학', 'E', 'F'], ['영어', 'G', 'H']].forEach(function (x) {
      var sc = list[x[1] + r];
      rec.scores[x[0]] = (typeof sc === 'number' && !isNaN(sc)) ? sc : null;
      rec.levels[x[0]] = String(list[x[2] + r] || '');
    });
    var arr = RB.SCORE_SUBJECTS.map(function (s) { return rec.scores[s]; }).filter(function (v) { return v !== null; });
    rec.avg = arr.length ? Math.round(arr.reduce(function (a, b) { return a + b; }, 0) / arr.length * 10) / 10 : null;
    recs.push(rec);
  }
  return { cls: cls, recs: recs };
}

/** 학년 전체 평균점수 순위로 상·중·하와 상위% 계산 */
function rbRankLevels(recs, topPct, lowPct) {
  // 평균이 숫자인 학생만 순위에 넣는다(전 과목 결시: null, 전달 중 undefined가 된 값도 제외)
  var sc = recs.filter(function (r) { return typeof r.avg === 'number' && isFinite(r.avg); });
  sc.sort(function (a, b) { return b.avg - a.avg; });
  var n = sc.length;
  sc.forEach(function (r) {
    // 동점자는 같은 순위(가장 높은 순위)
    var better = sc.filter(function (o) { return o.avg > r.avg; }).length;
    var pct = Math.round((better + 1) / n * 1000) / 10;
    r.pct = pct;
    r.level = pct <= topPct ? '상' : pct > 100 - lowPct ? '하' : '중';
  });
}

/**
 * 업로드 창을 거쳐 돌아온 기록을 정리한다(순수 함수).
 * google.script.run 전달 과정에서 null(결시)이 빠져 undefined가 되면 결시 학생이 순위 1등으로 잡히므로,
 * 점수·평균은 숫자가 아니면 모두 null로 되돌린다.
 */
function rbNormalizeRec_(rec) {
  var num = function (v) { return (typeof v === 'number' && isFinite(v)) ? v : null; };
  var scores = {}, levels = {};
  RB.SCORE_SUBJECTS.forEach(function (s) {
    scores[s] = num(rec && rec.scores ? rec.scores[s] : null);
    levels[s] = String(rec && rec.levels && rec.levels[s] !== undefined && rec.levels[s] !== null ? rec.levels[s] : '');
  });
  return {
    cls: rec.cls, no: rec.no, name: String(rec.name === undefined || rec.name === null ? '' : rec.name),
    file: String(rec.file || ''), scores: scores, levels: levels, avg: num(rec.avg)
  };
}

/**
 * 반·번호 줄에 다른 이름이 있어 반영하지 못한 학생 중, 명단의 이름을 통지표 이름으로 바꿔도 되는 줄을 찾는다(순수 함수).
 * - 같은 반 명단에 통지표 이름이 이미 있으면(번호만 다른 경우) 제외
 * - 명단의 기존 이름이 같은 반 통지표에 있으면(실제 학생이 번호만 다른 경우) 제외
 * 반환: [{ rowIndex, cls, no, tag, oldName, newName }]
 */
function rbNameMismatches_(recs, rosterRows, cols) {
  var norm = function (s) { return String(s === null || s === undefined ? '' : s).replace(/\s/g, ''); };
  var slot = {}, namesInClass = {}, reportNames = {};
  (rosterRows || []).forEach(function (row, i) {
    var c = rbPosInt_(row[cols.cur]), n = rbPosInt_(row[cols.no]);
    if (!c || !n) return;
    slot[c + '-' + n] = i;
    var nm = norm(row[cols.name]);
    if (nm) namesInClass[c + '|' + nm] = true;
  });
  (recs || []).forEach(function (r) { reportNames[rbPosInt_(r.cls) + '|' + norm(r.name)] = true; });
  var out = [];
  (recs || []).forEach(function (r) {
    var c = rbPosInt_(r.cls), n = rbPosInt_(r.no), nm = norm(r.name);
    if (!c || !n || !nm) return;
    var i = slot[c + '-' + n];
    if (i === undefined) return;
    var old = String(rosterRows[i][cols.name] === null || rosterRows[i][cols.name] === undefined ? '' : rosterRows[i][cols.name]).trim();
    if (!old || norm(old) === nm) return;
    if (namesInClass[c + '|' + nm]) return;
    if (reportNames[c + '|' + norm(old)]) return;
    out.push({ rowIndex: i, cls: c, no: n, tag: c + '-' + (n < 10 ? '0' : '') + n, oldName: old, newName: String(r.name).trim() });
  });
  return out;
}

/** [통지표원자료] 4행부터의 값 → 학생 기록(앞서 가져온 반을 다음 가져오기에 합치기 위함). 첫 빈 줄에서 멈춘다. */
function rbRawRowsToRecs_(rows) {
  var out = [];
  var num = function (v) { return (v === '' || v === null || v === undefined || isNaN(Number(v))) ? null : Number(v); };
  for (var i = 0; i < (rows || []).length; i++) {
    var r = rows[i];
    var cls = parseInt(r[0], 10), no = parseInt(r[1], 10);
    if (!cls || !no) break;
    out.push({
      cls: cls, no: no, name: String(r[2] || ''), file: String(r[12] || ''),
      scores: { '국어': num(r[3]), '수학': num(r[5]), '영어': num(r[7]) },
      levels: { '국어': String(r[4] || ''), '수학': String(r[6] || ''), '영어': String(r[8] || '') },
      avg: num(r[9])
    });
  }
  return out;
}

/**
 * 앞서 가져온 기록(oldRecs)과 이번 기록(newRecs)을 합친다. 이번에 읽은 반(newClasses)은 새 기록으로 바꾸고,
 * 나머지 반은 그대로 둔다. 반환: {recs(반·번호순), keptClasses}
 */
function rbMergeReportBatches_(oldRecs, newRecs, newClasses) {
  var fresh = {};
  (newClasses || []).forEach(function (c) { fresh[String(c)] = true; });
  var kept = {};
  var recs = (oldRecs || []).filter(function (r) {
    if (fresh[String(r.cls)]) return false;
    kept[r.cls] = true;
    return true;
  }).concat(newRecs || []);
  recs.sort(function (a, b) { return a.cls - b.cls || a.no - b.no; });
  return { recs: recs, keptClasses: Object.keys(kept).map(Number).sort(function (a, b) { return a - b; }) };
}

function rbFolderId_(s) {
  var m = String(s).match(/folders\/([\w-]+)/) || String(s).match(/[?&]id=([\w-]+)/) || String(s).match(/^([\w-]{20,})$/);
  return m ? m[1] : null;
}

/**
 * 교사 수동 보정 보존 규칙(순수 함수).
 * rosterVal: 지금 학생명단 값, prevAuto: 지난 가져오기 때 자동으로 넣은 값(없으면 undefined), newAuto: 이번 자동 값.
 * 지난 자동 값과 지금 명단 값이 다르면 교사가 고친 것으로 보고 유지한다.
 * 반환: {value, status: 'auto'|'kept'|'overwritten'}
 */
function rbMergeManual_(rosterVal, prevAuto, newAuto) {
  var cur = (rosterVal === null || rosterVal === undefined) ? '' : String(rosterVal).trim();
  var nv = (newAuto === null || newAuto === undefined) ? '' : newAuto;
  if (prevAuto !== undefined && cur !== '' && cur !== String(prevAuto).trim()) {
    return { value: rosterVal, status: 'kept' };
  }
  if (prevAuto === undefined && cur !== '' && cur !== String(nv).trim()) {
    return { value: nv, status: 'overwritten' };
  }
  return { value: nv, status: 'auto' };
}

/** 양의 정수 판정(숫자 또는 숫자 문자열만 허용; "사랑반" 등은 0) */
function rbPosInt_(v) {
  if (typeof v === 'number') return (v > 0 && Math.floor(v) === v && isFinite(v)) ? v : 0;
  var s = String(v === null || v === undefined ? '' : v).trim();
  return /^\d+$/.test(s) ? parseInt(s, 10) : 0;
}

/**
 * 통지표 기록을 수용하도록 [설정]의 현재 학년 반 수·명단 칸 수 확장 여부를 계산한다(순수 함수).
 * - 설정값을 줄이지 않고, 상한(반 수 30, 칸 수 60)을 넘는 값은 늘리지 않는다.
 * - 새 학년 반 수는 건드리지 않는다.
 * - 반환: { curK, rowsPerClass, changed: [{ key, label, from, to }] }
 */
function rbReportCapacity_(recs, cfg) {
  var MAX_CLASSES = 30, MAX_ROWS = 60;
  var curK = rbPosInt_(cfg && cfg.curK);
  var rowsPerClass = rbPosInt_(cfg && cfg.rowsPerClass);
  var maxCls = 0, maxNo = 0;
  (recs || []).forEach(function (r) {
    var c = rbPosInt_(r && r.cls);
    var n = rbPosInt_(r && r.no);
    if (c > 0 && c <= MAX_CLASSES) {
      if (c > maxCls) maxCls = c;
      if (n > 0 && n <= MAX_ROWS && n > maxNo) maxNo = n;
    }
  });
  var nextCurK = curK, nextRows = rowsPerClass, changed = [];
  if (curK > 0 && maxCls > curK) {
    nextCurK = maxCls;
    changed.push({ key: '현재 학년 반 수', label: '현재 학년 반 수', from: curK, to: nextCurK });
  }
  if (rowsPerClass > 0 && maxNo > rowsPerClass) {
    nextRows = maxNo;
    changed.push({ key: '명단 칸 수(반당)', label: '명단 칸 수', from: rowsPerClass, to: nextRows });
  }
  return { curK: nextCurK, rowsPerClass: nextRows, changed: changed };
}

/**
 * 통지표 기록(recs)을 학생명단 줄(rosterRows)에 매칭한다(순수 함수).
 * - cols: { cur, no, name } (생략 시 배열은 0,1,2 / 객체는 cur,no,name 사용)
 * - 1단계: 같은 반·같은 번호·같은 이름(띄어쓰기 무시) 정확 일치 우선 배정 (how: 'exact')
 * - 2단계:
 *   - 같은 반 명단에 같은 이름이 2명 이상이면 추측하지 않고 '동명이인 확인' 기록 후 건너뜀
 *   - 같은 반 명단에 같은 이름이 정확히 1명이면 그 줄에 매칭 (how: 'moved', '번호 다름' 기록; 이미 다른 기록이 붙었으면 '매칭 충돌')
 *   - 같은 반에 그 이름이 없으면: 해당 반·번호 줄이 비어 있으면 이름 채움 (how: 'filled'),
 *     다른 이름이 있으면 '이름 불일치', 줄이 없으면 '명단에 자리 없음'
 * - 한 명단 줄에는 최대 1개의 통지표 기록만 매칭된다.
 * - 반환: { matches: [{ rec, rowIndex, how: 'exact'|'filled'|'moved' }], issues: [[구분, 대상, 내용], ...] }
 */
function rbMatchReportToRoster_(recs, rosterRows, cols) {
  var norm = function (s) { return String(s === null || s === undefined ? '' : s).replace(/\s/g, ''); };
  var rowByKey = {}, rowInfo = [], rowsByClassName = {};
  (rosterRows || []).forEach(function (row, i) {
    var rawCur = cols ? row[cols.cur] : (Array.isArray(row) ? row[0] : row.cur);
    var rawNo = cols ? row[cols.no] : (Array.isArray(row) ? row[1] : row.no);
    var rawName = cols ? row[cols.name] : (Array.isArray(row) ? row[2] : row.name);
    var c = rbPosInt_(rawCur), n = rbPosInt_(rawNo);
    var name = String(rawName === null || rawName === undefined ? '' : rawName).trim();
    var nName = norm(name);
    rowInfo[i] = { cls: c, no: n, name: name, normName: nName };
    if (c && n) {
      rowByKey[c + '-' + n] = i;
      if (nName) {
        var key = c + '|' + nName;
        if (!rowsByClassName[key]) rowsByClassName[key] = [];
        rowsByClassName[key].push(i);
      }
    }
  });

  var list = recs || [];
  var usedRows = {};
  var results = new Array(list.length);

  // 1단계: 같은 반·같은 번호·같은 이름 정확 일치 우선
  list.forEach(function (rec, idx) {
    var c = rbPosInt_(rec && rec.cls), n = rbPosInt_(rec && rec.no);
    var tag = rec.cls + '-' + (rec.no < 10 ? '0' : '') + rec.no;
    var recNorm = norm(rec.name);
    var slotIdx = (c && n) ? rowByKey[c + '-' + n] : undefined;
    if (slotIdx !== undefined && rowInfo[slotIdx].normName !== '' && rowInfo[slotIdx].normName === recNorm) {
      if (usedRows[slotIdx]) {
        results[idx] = { issue: ['매칭 충돌', tag + ' ' + rec.name, '명단 ' + rowInfo[slotIdx].no + '번 줄에 이미 다른 통지표 기록이 반영되어 건너뛰었습니다.'] };
      } else {
        usedRows[slotIdx] = rec;
        results[idx] = { match: { rec: rec, rowIndex: slotIdx, how: 'exact' } };
      }
    }
  });

  // 2단계: 번호 다름·빈 칸 채움·동명이인·불일치·자리 없음 처리
  list.forEach(function (rec, idx) {
    if (results[idx]) return;
    var c = rbPosInt_(rec && rec.cls), n = rbPosInt_(rec && rec.no);
    var tag = rec.cls + '-' + (rec.no < 10 ? '0' : '') + rec.no;
    var recNorm = norm(rec.name);
    var slotIdx = (c && n) ? rowByKey[c + '-' + n] : undefined;
    var sameNameRows = (c && recNorm) ? (rowsByClassName[c + '|' + recNorm] || []) : [];

    if (sameNameRows.length >= 2) {
      results[idx] = { issue: ['동명이인 확인', tag + ' ' + rec.name, '같은 반 명단에 같은 이름이 ' + sameNameRows.length + '명 있어 자동 반영하지 않았습니다. 직접 확인하세요.'] };
      return;
    }
    if (sameNameRows.length === 1) {
      var targetIdx = sameNameRows[0];
      if (usedRows[targetIdx]) {
        results[idx] = { issue: ['매칭 충돌', tag + ' ' + rec.name, '명단 ' + rowInfo[targetIdx].no + '번 줄에 이미 다른 통지표 기록이 반영되어 건너뛰었습니다.'] };
      } else {
        usedRows[targetIdx] = rec;
        results[idx] = {
          match: { rec: rec, rowIndex: targetIdx, how: 'moved' },
          issue: ['번호 다름', tag + ' ' + rec.name, '명단 ' + rowInfo[targetIdx].no + '번 / 통지표 ' + rec.no + '번 → 명단 줄에 반영']
        };
      }
      return;
    }
    if (slotIdx === undefined) {
      results[idx] = { issue: ['명단에 자리 없음', tag + ' ' + rec.name, '학생명단에 ' + rec.cls + '반 ' + rec.no + '번 줄이 없습니다. 설정의 반 수·명단 칸 수를 확인하고 ① 초기 설정을 다시 실행하세요.'] };
      return;
    }
    if (rowInfo[slotIdx].normName === '') {
      if (usedRows[slotIdx]) {
        results[idx] = { issue: ['매칭 충돌', tag + ' ' + rec.name, '명단 ' + rowInfo[slotIdx].no + '번 줄에 이미 다른 통지표 기록이 반영되어 건너뛰었습니다.'] };
      } else {
        usedRows[slotIdx] = rec;
        results[idx] = { match: { rec: rec, rowIndex: slotIdx, how: 'filled' } };
      }
      return;
    }
    results[idx] = { issue: ['이름 불일치', tag, '학생명단 "' + rowInfo[slotIdx].name + '" / 통지표 "' + rec.name + '" → 반영하지 않음'] };
  });

  var matches = [], issues = [];
  results.forEach(function (r) {
    if (!r) return;
    if (r.match) matches.push(r.match);
    if (r.issue) issues.push(r.issue);
  });
  return { matches: matches, issues: issues };
}

/**
 * 이번 계산에 포함된 반(recs에 있는 반)에서, 학생명단에 이름은 있는데 통지표가 반영되지 않은 학생을 찾는다(순수 함수).
 * matchedRowIndices가 주어지면 실제로 반영된 명단 줄 기준으로 판정한다(번호 다름으로 맞춘 학생 제외).
 * 명단은 수정하지 않는다. 반환: [['통지표에 없음', '반-번호 이름', '전학 등 확인'], ...]
 */
function rbMissingInReports_(rosterRows, cols, recs, matchedRowIndices) {
  var inClasses = {}, inRecs = {};
  (recs || []).forEach(function (r) {
    var c = rbPosInt_(r && r.cls), n = rbPosInt_(r && r.no);
    if (c && n) {
      inClasses[c] = true;
      inRecs[c + '-' + n] = true;
    }
  });
  var useMatched = matchedRowIndices !== undefined && matchedRowIndices !== null;
  var matchedMap = {};
  if (useMatched) {
    if (Array.isArray(matchedRowIndices)) {
      matchedRowIndices.forEach(function (idx) { matchedMap[idx] = true; });
    } else {
      matchedMap = matchedRowIndices;
    }
  }
  var out = [];
  (rosterRows || []).forEach(function (row, idx) {
    var c = rbPosInt_(row[cols.cur]);
    var n = rbPosInt_(row[cols.no]);
    var name = String(row[cols.name] === null || row[cols.name] === undefined ? '' : row[cols.name]).trim();
    if (!c || !n || !name) return;
    if (!inClasses[c]) return;
    if (useMatched ? matchedMap[idx] : inRecs[c + '-' + n]) return;
    var tag = c + '-' + (n < 10 ? '0' : '') + n;
    out.push(['통지표에 없음', tag + ' ' + name, '전학 등 확인']);
  });
  return out;
}

/** 학생명단 전체에서 이름이 있고 성별이 비어 있는 줄 수를 센다(순수 함수). */
function rbCountMissingGender_(rosterRows, nameIdx, genderIdx) {
  if (nameIdx < 0 || genderIdx < 0) return 0;
  var count = 0;
  (rosterRows || []).forEach(function (row) {
    var name = String(row[nameIdx] === null || row[nameIdx] === undefined ? '' : row[nameIdx]).trim();
    var gender = String(row[genderIdx] === null || row[genderIdx] === undefined ? '' : row[genderIdx]).trim();
    if (name && !gender) count++;
  });
  return count;
}

/* =========================== 통지표 파일 읽기 / 가져오기 (Apps Script) =========================== */

function rbReadReportFile_(file) {
  var name = file.getName();
  var mime = file.getMimeType();
  if (mime === MimeType.GOOGLE_SHEETS) {
    var ss = SpreadsheetApp.openById(file.getId());
    var sheets = {};
    var list = ss.getSheetByName('학생명단'), info = ss.getSheetByName('기본정보');
    if (!list) return null;
    var cells = {};
    list.getRange('A3:H242').getValues().forEach(function (row, i) {
      'ABCDEFGH'.split('').forEach(function (L, j) { if (row[j] !== '' && row[j] !== null) cells[L + (i + 3)] = row[j]; });
    });
    sheets['학생명단'] = cells;
    sheets['기본정보'] = info ? { J8: info.getRange('J8').getValue() } : {};
    return rbReportRecords(sheets, name);
  }
  if (!/\.xls[xm]$/i.test(name)) return null;
  return rbReadReportBlob_(name, file.getBlob());
}

/** 엑셀(xlsx/xlsm) Blob → 통지표 기록 */
function rbReadReportBlob_(name, blob) {
  var parts = Utilities.unzip(blob.setContentType('application/zip'));
  var files = {};
  parts.forEach(function (p) {
    var n = p.getName();
    if (n === 'xl/workbook.xml' || n === 'xl/_rels/workbook.xml.rels' || n === 'xl/sharedStrings.xml' || /^xl\/worksheets\/sheet\d+\.xml$/.test(n))
      files[n] = p.getDataAsString('UTF-8');
  });
  return rbReportRecords(rbReadXlsxSheets(files, ['학생명단', '기본정보']), name);
}

function rbImportReports() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  if (!ss.getSheetByName(RB.SHEET.ROSTER)) rbSetup();
  var settings = ss.getSheetByName(RB.SHEET.SETTINGS);
  rbEnsureSettingRows_(settings);
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  rbEnsureRosterHeaders_(sh);
  var cfg = rbReadSettings_(ss);
  var folderId = rbFolderId_(cfg.reportFolder);
  if (!folderId) {
    var resp = ui.prompt('통지표로 명단·성적 가져오기', RB_REPORT_FORMAT + '(.xlsm/.xlsx, 또는 구글 시트로 변환한 파일)을 반별로 모아 둔 구글 드라이브 폴더 주소를 붙여넣으세요.', ui.ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui.Button.OK) return;
    folderId = rbFolderId_(resp.getResponseText());
    if (!folderId) { ui.alert('폴더 주소를 알아볼 수 없습니다. 드라이브에서 폴더를 열었을 때 주소창의 주소를 붙여넣으세요.'); return; }
    rbWriteSetting_(ss, '통지표 폴더 주소', 'https://drive.google.com/drive/folders/' + folderId);
  }
  ss.toast('통지표 파일을 읽는 중입니다…', '반편성', 30);
  var folder = DriveApp.getFolderById(folderId);
  var it = folder.getFiles();
  var all = [], fileLog = [], byClass = {};
  while (it.hasNext()) {
    var f = it.next();
    try {
      var res = rbReadReportFile_(f);
      if (!res) continue;
      if (!res.cls) { fileLog.push(['반 확인 불가', f.getName(), '기본정보 J8(반) 칸이 비어 있고 파일명에도 반 번호가 없습니다.']); continue; }
      if (byClass[res.cls]) { fileLog.push(['중복 파일', f.getName(), res.cls + '반 파일이 이미 있어 건너뜀: ' + byClass[res.cls]]); continue; }
      byClass[res.cls] = f.getName();
      all = all.concat(res.recs);
      fileLog.push(['읽음', f.getName(), res.cls + '반 ' + res.recs.length + '명']);
    } catch (e) {
      fileLog.push(['읽기 실패', f.getName(), e.message]);
    }
  }
  if (!all.length) { ui.alert('폴더에서 통지표 학생 자료를 찾지 못했습니다.\n' + fileLog.map(function (r) { return r.join(' / '); }).join('\n')); return; }
  var summary = rbApplyReports_(ss, all, fileLog, byClass);
  ui.alert('통지표 가져오기 완료', summary, ui.ButtonSet.OK);
}

/**
 * 읽어 온 통지표 기록을 학생명단·원자료·현황에 반영한다(폴더 방식과 업로드 방식 공통).
 * 반환: 결과 안내문
 */
function rbApplyReports_(ss, all, fileLog, byClass, opts) {
  opts = opts || {};
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  var cfg = rbReadSettings_(ss);
  var newCount = all.length;

  // 앞서 가져온 반의 원자료와 합쳐 학년 전체로 다시 계산한다(일부 반씩 나눠 올려도 같은 기준이 되도록).
  var oldRaw = ss.getSheetByName('통지표원자료');
  var oldVals = (oldRaw && oldRaw.getLastRow() >= 4) ? oldRaw.getRange(4, 1, oldRaw.getLastRow() - 3, 13).getValues() : [];
  var merged = rbMergeReportBatches_(rbRawRowsToRecs_(oldVals), all, Object.keys(byClass));
  all = merged.recs;
  if (merged.keptClasses.length) {
    fileLog = fileLog.concat([['이전 자료 포함', merged.keptClasses.join(', ') + '반', '앞서 가져온 자료를 함께 계산했습니다(학년 전체 순위).']]);
  }
  rbRankLevels(all, cfg.topPct, cfg.lowPct);

  // 통지표 반 수·번호가 설정보다 크면(상한 반 30·칸 60 이내) 설정을 늘리고 명단 줄을 자동 확장한다.
  var cap = rbReportCapacity_(all, cfg);
  var capMsg = '';
  if (cap.changed.length) {
    cap.changed.forEach(function (ch) { rbWriteSetting_(ss, ch.key, ch.to); });
    cfg.curK = cap.curK;
    cfg.rowsPerClass = cap.rowsPerClass;
    rbEnsureRoster_(ss, cfg);
    sh = ss.getSheetByName(RB.SHEET.ROSTER);
    capMsg = cap.changed.map(function (ch) { return ch.label + ' ' + ch.from + '→' + ch.to; }).join(', ');
    fileLog = fileLog.concat([['설정 자동 조정', capMsg, '통지표 인원에 맞춰 학생명단 줄을 자동으로 늘렸습니다.']]);
  }

  // 드롭다운·조건부 서식(성별 노란 칸 포함)을 늘 맞춘다: 이 업데이트 전에 만든 시트도 ① 초기 설정 없이 적용되도록
  rbApplyRosterValidation_(ss, cfg);

  // 학생명단에 반영 (열 이름 기준)
  var map = rbHeaderMap_(sh);
  var last = sh.getLastRow();
  var data = sh.getRange(2, 1, Math.max(last - 1, 1), sh.getLastColumn()).getValues();
  var col = function (h) { return map[h] - 1; };
  var rosterCols = { cur: col('현재반'), no: col('번호'), name: col('이름') };
  // 지난 가져오기의 자동 값(학업성취·평균점수): 교사 수동 보정을 알아보는 기준
  var prevAuto = {};
  for (var oi = 0; oi < oldVals.length; oi++) {
    var oc = parseInt(oldVals[oi][0], 10), on = parseInt(oldVals[oi][1], 10);
    if (!oc || !on) break;
    prevAuto[oc + '-' + on] = { avg: oldVals[oi][9], level: oldVals[oi][11] };
  }
  var matchRes = rbMatchReportToRoster_(all, data, rosterCols);
  var issues = matchRes.issues.slice();
  var filledNames = 0, matchedExisting = 0, movedCount = 0, applied = 0, keptCount = 0;
  var matchedRows = {};
  matchRes.matches.forEach(function (match) {
    var rec = match.rec;
    var row = data[match.rowIndex];
    var tag = rec.cls + '-' + (rec.no < 10 ? '0' : '') + rec.no;
    matchedRows[match.rowIndex] = true;
    if (match.how === 'filled') {
      row[col('이름')] = rec.name;
      filledNames++;
    } else {
      matchedExisting++;
      if (match.how === 'moved') movedCount++;
    }
    RB.SCORE_SUBJECTS.forEach(function (s) { row[col(s)] = rec.scores[s] === null ? '결시' : rec.scores[s]; });
    var prev = prevAuto[rec.cls + '-' + rec.no] || {};
    row[col('성적상위(%)')] = rec.pct === undefined ? '' : rec.pct;
    [['평균점수', 'avg', rec.avg === null ? '' : rec.avg], ['학업성취', 'level', rec.level || '']].forEach(function (x) {
      if (x[1] === 'level' && !rec.level) {
        issues.push(['전 과목 결시', tag + ' ' + rec.name, '학업성취는 담임이 직접 고르세요.']);
        return;
      }
      var before = row[col(x[0])];
      var m = rbMergeManual_(before, prev[x[1]], x[2]);
      row[col(x[0])] = m.value;
      if (m.status === 'kept') { keptCount++; issues.push(['수동 보정 유지', tag + ' ' + rec.name, x[0] + ': 교사 입력 "' + before + '" 유지 (통지표 자동 값 "' + x[2] + '")']); }
      if (m.status === 'overwritten') issues.push(['기존 값 덮어씀', tag + ' ' + rec.name, x[0] + ': "' + before + '" → "' + x[2] + '" (처음 가져오기)']);
    });
    applied++;
  });
  var unmatchedCount = all.length - applied;
  var missingInReports = rbMissingInReports_(data, rosterCols, all, matchedRows);
  if (missingInReports.length) issues = issues.concat(missingInReports);
  var missingGender = rbCountMissingGender_(data, col('이름'), col('성별'));
  if (applied) rbBackupAssignments_(ss);
  // 이름·학업성취·점수 열만 다시 쓰기 (체크박스 등 다른 칸은 건드리지 않음)
  ['이름', '학업성취'].concat(RB.SCORE_SUBJECTS, ['평균점수', '성적상위(%)']).forEach(function (h) {
    sh.getRange(2, map[h], data.length, 1).setValues(data.map(function (r) { return [r[col(h)]]; }));
  });

  // 원자료 시트 (개인정보 포함: 공유 범위 주의)
  var raw = rbEnsureSheet_(ss, '통지표원자료');
  raw.clear();
  raw.getRange(1, 1).setValue('통지표에서 가져온 원자료 (' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm') + ')  — 학업성취: 학년 평균점수 상위 ' + cfg.topPct + '% 상, 하위 ' + cfg.lowPct + '% 하').setFontWeight('bold');
  var head = ['반', '번호', '이름', '국어', '국어 성취', '수학', '수학 성취', '영어', '영어 성취', '평균점수', '상위(%)', '학업성취', '파일'];
  var rows = all.map(function (r) {
    return [r.cls, r.no, r.name, r.scores['국어'], r.levels['국어'], r.scores['수학'], r.levels['수학'], r.scores['영어'], r.levels['영어'],
            r.avg === null ? '' : r.avg, r.pct === undefined ? '' : r.pct, r.level || '', r.file].map(function (v) { return v === null ? '' : v; });
  });
  raw.getRange(3, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(RB.HEAD_COLOR);
  raw.getRange(4, 1, rows.length, head.length).setValues(rows);
  var logStart = rows.length + 6;
  raw.getRange(logStart, 1).setValue('가져오기 기록').setFontWeight('bold');
  var log = fileLog.concat(issues);
  raw.getRange(logStart + 1, 1, log.length, 3).setValues(log);
  raw.setFrozenRows(3);

  SpreadsheetApp.flush();
  // 업로드 창은 진행 단계를 보여 주려고 새로고침을 따로 부른다(rbRefreshAfterUpload)
  if (!opts.deferRefresh) rbRefreshAll();
  var classes = Object.keys(byClass).sort(function (a, b) { return a - b; }).join(', ');
  var have = {};
  all.forEach(function (r) { have[r.cls] = true; });
  var haveList = Object.keys(have).map(Number).sort(function (a, b) { return a - b; });
  var missing = [];
  for (var k = 1; k <= (parseInt(cfg.curK, 10) || 0); k++) if (!have[k]) missing.push(k);
  return ('이번에 읽은 반: ' + classes + ' (' + newCount + '명)\n' +
    '지금까지 가져온 반: ' + haveList.join(', ') + ' (' + all.length + '명)\n' +
    (capMsg ? '설정 자동 조정: ' + capMsg + '\n' : '') +
    (missing.length ? '아직 없는 반: ' + missing.join(', ') + ' → 나중에 그 반 파일만 올리면 합쳐서 학년 전체 순위를 다시 계산합니다.\n' : '') +
    '반영 결과: 이름 새로 채움 ' + filledNames + '명, 기존 명단과 맞춤 ' + matchedExisting + '명(번호 다름 ' + movedCount + '명), 반영 못함 ' + unmatchedCount + '명\n' +
    (missingGender ? '성별 미입력 ' + missingGender + '명 → 학생명단에서 노란 칸을 채우세요\n' : '') +
    '학업성취: 학년 평균점수 상위 ' + cfg.topPct + '% → 상, 하위 ' + cfg.lowPct + '% → 하\n' +
    (keptCount ? '교사 수동 보정 ' + keptCount + '건은 그대로 두었습니다.\n' : '') +
    (issues.length ? '확인할 항목 ' + issues.length + '개 → [통지표원자료] 시트 아래쪽' : '문제 없음'));
}

/* =========================== 파일 직접 업로드 =========================== */

function rbOpenReportUpload() {
  var ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(RB.SHEET.ROSTER)) rbSetup();
  var html = HtmlService.createHtmlOutputFromFile('ReportUpload').setWidth(580).setHeight(560);
  SpreadsheetApp.getUi().showModalDialog(html, '통지표로 명단·성적 가져오기 (파일 업로드)');
}

/** 업로드 창에서 파일 하나씩 호출: base64 → 통지표 기록. 드라이브에 저장하지 않는다. */
function rbParseUploadedReport(name, base64) {
  name = String(name || '');
  if (!/\.xls[xm]$/i.test(name)) return { ok: false, name: name, msg: '엑셀(.xlsx/.xlsm) 파일만 읽을 수 있습니다.' };
  try {
    var blob = Utilities.newBlob(Utilities.base64Decode(base64), 'application/zip', name);
    var res = rbReadReportBlob_(name, blob);
    if (!res || !res.cls) return { ok: false, name: name, msg: '기본정보 J8(반) 칸이 비어 있고 파일명에도 반 번호가 없습니다.' };
    return { ok: true, name: name, cls: res.cls, recs: res.recs };
  } catch (e) {
    return { ok: false, name: name, msg: '읽기 실패: ' + e.message };
  }
}

/**
 * 업로드 창에서 마지막에 한 번 호출: 반별 결과를 모아 학생명단에 반영.
 * opts.deferRefresh: true면 현황·새반명단·점검 새로고침을 하지 않는다(창이 rbRefreshAfterUpload를 따로 부름).
 */
function rbFinishUploadedReports(results, opts) {
  opts = opts || {};
  var ss = SpreadsheetApp.getActive();
  var settings = ss.getSheetByName(RB.SHEET.SETTINGS);
  rbEnsureSettingRows_(settings);
  rbEnsureRosterHeaders_(ss.getSheetByName(RB.SHEET.ROSTER));
  var all = [], fileLog = [], byClass = {};
  (results || []).forEach(function (r) {
    if (!r.ok) { fileLog.push(['읽기 실패', r.name, r.msg]); return; }
    if (byClass[r.cls]) { fileLog.push(['중복 파일', r.name, r.cls + '반 파일이 이미 있어 건너뜀: ' + byClass[r.cls]]); return; }
    byClass[r.cls] = r.name;
    all = all.concat((r.recs || []).map(rbNormalizeRec_));
    fileLog.push(['읽음', r.name, r.cls + '반 ' + r.recs.length + '명']);
  });
  if (!all.length) {
    return { ok: false, msg: '읽을 수 있는 통지표 학생 자료가 없습니다.\n' + fileLog.map(function (x) { return x.join(' / '); }).join('\n') };
  }
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    return { ok: true, msg: rbApplyReports_(ss, all, fileLog, byClass, { deferRefresh: !!opts.deferRefresh }), refreshPending: !!opts.deferRefresh };
  } finally {
    lock.releaseLock();
  }
}

/** 업로드 창의 마지막 단계: 현황·새반명단·배정점검 새로고침 */
function rbRefreshAfterUpload() {
  rbRefreshAll();
  return true;
}

/* =========================== 이름 불일치 줄 정리 =========================== */

/**
 * 메뉴: 반·번호 줄에 다른 이름이 있어 통지표를 반영하지 못한 줄을 통지표 이름으로 바꾼다.
 * 그 줄의 다른 입력(성별·특성·관계·메모·배정·점수)은 다른 학생 것이므로 비운 뒤, [통지표원자료]로 다시 반영한다.
 */
function rbReplaceMismatchedNames() {
  var ss = SpreadsheetApp.getActive(), ui = SpreadsheetApp.getUi();
  var raw = ss.getSheetByName('통지표원자료');
  var recs = (raw && raw.getLastRow() >= 4) ? rbRawRowsToRecs_(raw.getRange(4, 1, raw.getLastRow() - 3, 13).getValues()) : [];
  if (!recs.length) { ui.alert('먼저 통지표를 가져오세요. [통지표원자료] 탭에 가져온 자료가 없습니다.'); return; }
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  var map = rbHeaderMap_(sh);
  var data = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), sh.getLastColumn()).getValues();
  var cols = { cur: map['현재반'] - 1, no: map['번호'] - 1, name: map['이름'] - 1 };
  var list = rbNameMismatches_(recs, data, cols);
  if (!list.length) { ui.alert('바꿀 줄이 없습니다. 이름이 다른 줄이 없거나, 번호만 다른 학생이라 자동으로 맞춰집니다.'); return; }
  var lines = list.slice(0, 15).map(function (x) { return x.tag + '  ' + x.oldName + ' → ' + x.newName; });
  if (list.length > 15) lines.push('… 외 ' + (list.length - 15) + '줄');
  var ans = ui.alert('명단 이름을 통지표 이름으로 바꾸기',
    lines.join('\n') + '\n\n이 ' + list.length + '줄의 이름을 바꾸고, 그 줄의 성별·학업성취·특성·관계·메모·배정 입력도 지웁니다(다른 학생의 자료이므로).\n' +
    '다른 학생의 관계 칸에 이 학생ID가 적혀 있으면 따로 확인하세요. 계속할까요?', ui.ButtonSet.YES_NO);
  if (ans !== ui.Button.YES) return;
  rbBackupAssignments_(ss);
  var log = [];
  list.forEach(function (x) {
    var row = data[x.rowIndex];
    rbClearStudentRow_(row, map);
    row[cols.name] = x.newName;
    log.push(['이름 바꿈', x.tag, x.oldName + ' → ' + x.newName + ' (그 줄의 다른 입력은 비움)']);
  });
  ['이름'].concat(rbStudentFields_()).forEach(function (h) {
    if (!map[h]) return;
    sh.getRange(2, map[h], data.length, 1).setValues(data.map(function (r) { return [r[map[h] - 1]]; }));
  });
  var byClass = {};
  recs.forEach(function (r) { byClass[r.cls] = r.file || '통지표원자료'; });
  var summary = rbApplyReports_(ss, recs, log, byClass);
  ui.alert('이름 바꾸기 완료', list.length + '줄의 이름을 바꾸고 통지표 자료를 다시 반영했습니다.\n\n' + summary, ui.ButtonSet.OK);
}

// Node 테스트용 (Apps Script 에서는 무시됨)
if (typeof module !== 'undefined') {
  module.exports = {
    rbRawRowsToRecs_: rbRawRowsToRecs_,
    rbMergeReportBatches_: rbMergeReportBatches_,
    rbMergeManual_: rbMergeManual_,
    rbReportCapacity_: rbReportCapacity_,
    rbMatchReportToRoster_: rbMatchReportToRoster_,
    rbMissingInReports_: rbMissingInReports_,
    rbCountMissingGender_: rbCountMissingGender_,
    rbNormalizeRec_: rbNormalizeRec_,
    rbNameMismatches_: rbNameMismatches_,
    rbReadXlsxSheets: rbReadXlsxSheets,
    rbReportRecords: rbReportRecords,
    rbRankLevels: rbRankLevels,
    rbFolderId_: rbFolderId_
  };
}
