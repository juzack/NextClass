function rbOpenRelationSidebar() {
  SpreadsheetApp.getUi().showSidebar(
    HtmlService.createHtmlOutputFromFile('RelationSidebar').setTitle('관계 묶음 편집')
  );
}

function rbOpenRelationDialog() {
  var html = HtmlService.createHtmlOutputFromFile('RelationSidebar')
    .setWidth(1280)
    .setHeight(800);
  SpreadsheetApp.getUi().showModelessDialog(html, '관계 묶음 편집');
}

function rbRelSetToken_(cellText, token, on) {
  token = String(token || '').trim();
  if (!token) throw new Error('관계 토큰이 비어 있습니다.');
  var tokens = [];
  String(cellText || '').split(/[,，]/).forEach(function (value) {
    value = String(value).trim();
    if (value && tokens.indexOf(value) < 0) tokens.push(value);
  });
  var index = tokens.indexOf(token);
  if (on && index < 0) tokens.push(token);
  if (!on && index >= 0) tokens.splice(index, 1);
  return tokens.join(', ');
}

function rbRelGetData() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  if (!sh) throw new Error('학생명단 시트를 찾을 수 없습니다. 먼저 초기 설정을 실행하세요.');
  var cfg = rbReadSettings_(ss);
  rbEnsureRosterHeaders_(sh); // 새 열(같은반필수 등)이 없으면 먼저 추가
  var map = rbHeaderMap_(sh);
  var required = ['학생ID', '현재반', '번호', '이름', '성별', '분리배정(학생ID)',
    '같은반희망(학생ID)', '같은반필수(학생ID)', '쌍둥이·형제(묶음)', '쌍둥이·형제 배치'];
  required.forEach(function (name) {
    if (!map[name]) throw new Error('학생명단 헤더를 찾을 수 없습니다: ' + name);
  });

  var last = sh.getLastRow();
  var width = sh.getLastColumn();
  var vals = last > 1 ? sh.getRange(2, 1, last - 1, width).getValues() : [];
  var tz = ss.getSpreadsheetTimeZone();
  var students = [];
  var byId = Object.create(null);
  vals.forEach(function (row, i) {
    var id = rbNormId_(rbIdCellText_(row[map['학생ID'] - 1], tz));
    var name = rbIdCellText_(row[map['이름'] - 1], tz).trim();
    if (!id || !name) return;
    var student = {
      id: id,
      name: name,
      cur: parseInt(row[map['현재반'] - 1], 10) || 0,
      no: parseInt(row[map['번호'] - 1], 10) || 0,
      gender: rbIdCellText_(row[map['성별'] - 1], tz).trim()
    };
    students.push(student);
    if (!byId[id]) byId[id] = student;
  });

  var groups = { sep: {}, tog: {}, togHard: {}, twin: {} };
  var pairs = { sep: [], tog: [], togHard: [] };
  var pairSeen = { sep: Object.create(null), tog: Object.create(null), togHard: Object.create(null) };
  vals.forEach(function (row, i) {
    var id = rbNormId_(rbIdCellText_(row[map['학생ID'] - 1], tz));
    if (!id || !byId[id]) return;
    [['sep', '분리배정(학생ID)'], ['tog', '같은반희망(학생ID)'],
      ['togHard', '같은반필수(학생ID)']].forEach(function (spec) {
      var cellText = rbIdCellText_(row[map[spec[1]] - 1], tz);
      var parsed = rbParseIdRefs_(cellText);
      parsed.groups.forEach(function (tag) {
        if (!Object.prototype.hasOwnProperty.call(groups[spec[0]], tag)) {
          rbRelDefineValue_(groups[spec[0]], tag, []);
        }
        if (groups[spec[0]][tag].indexOf(id) < 0) groups[spec[0]][tag].push(id);
      });
      parsed.ids.forEach(function (otherId) {
        if (!byId[otherId] || otherId === id) return;
        var key = id + '>' + otherId;
        if (pairSeen[spec[0]][key]) return;
        pairSeen[spec[0]][key] = true;
        pairs[spec[0]].push([id, otherId]);
      });
    });

    var twinGroup = rbIdCellText_(row[map['쌍둥이·형제(묶음)'] - 1], tz).trim();
    if (twinGroup) {
      if (!Object.prototype.hasOwnProperty.call(groups.twin, twinGroup)) {
        rbRelDefineValue_(groups.twin, twinGroup, { mode: '', ids: [] });
      }
      var twin = groups.twin[twinGroup];
      if (twin.ids.indexOf(id) < 0) twin.ids.push(id);
      if (!twin.mode) twin.mode = rbIdCellText_(row[map['쌍둥이·형제 배치'] - 1], tz).trim();
    }
  });

  var nextSep = rbRelNextTag_(groups.sep, '#');
  var nextTog = rbRelNextTag_(groups.tog, '#');
  var nextTogHard = rbRelNextTag_(groups.togHard, '#');
  var nextTwin = rbRelNextTag_(groups.twin, 'T');
  return {
    students: students,
    groups: groups,
    pairs: pairs,
    nextTag: { sep: nextSep, tog: nextTog, togHard: nextTogHard, twin: nextTwin },
    cfg: { k: cfg.k }
  };
}

function rbRelDefineValue_(object, key, value) {
  Object.defineProperty(object, key, {
    value: value,
    enumerable: true,
    configurable: true,
    writable: true
  });
}

function rbRelNextTag_(groups, prefix) {
  var index = 0;
  var candidate = '';
  do {
    var n = index++;
    var suffix = '';
    do {
      suffix = String.fromCharCode(65 + (n % 26)) + suffix;
      n = Math.floor(n / 26) - 1;
    } while (n >= 0);
    candidate = prefix === 'T' ? 'T' + index : prefix + suffix;
  } while (Object.prototype.hasOwnProperty.call(groups, candidate));
  return candidate;
}

function rbRelSelectedIds() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  if (!sh) throw new Error('학생명단 시트를 찾을 수 없습니다.');
  var activeSheet = ss.getActiveSheet();
  if (!activeSheet || activeSheet.getName() !== RB.SHEET.ROSTER) return [];
  var idCol = rbCol_('학생ID', sh);
  var rangeList = ss.getActiveRangeList();
  var ranges = rangeList ? rangeList.getRanges() : [];
  if (!ranges.length) {
    var activeRange = ss.getActiveRange();
    if (activeRange) ranges.push(activeRange);
  }
  var ids = [];
  ranges.forEach(function (range) {
    if (range.getSheet().getName() !== RB.SHEET.ROSTER) return;
    var firstRow = Math.max(2, range.getRow());
    var lastRow = Math.min(sh.getLastRow(), range.getLastRow());
    if (lastRow < firstRow) return;
    var values = sh.getRange(firstRow, idCol, lastRow - firstRow + 1, 1).getValues();
    values.forEach(function (row) {
      var id = rbNormId_(rbIdCellText_(row[0], ss.getSpreadsheetTimeZone()));
      if (id && ids.indexOf(id) < 0) ids.push(id);
    });
  });
  return ids;
}

function rbRelSaveGroup(kind, tag, ids, mode) {
  kind = rbRelKind_(kind);
  tag = rbRelTag_(kind, tag);
  var selected = rbRelNormalizeIds_(ids);
  if (!selected.length) throw new Error('묶음에 포함할 학생을 한 명 이상 선택하세요.');
  if (kind === 'twin' && mode && ['분리', '같은 반', '상관없음'].indexOf(mode) < 0) {
    throw new Error('쌍둥이 배치 방식이 올바르지 않습니다.');
  }

  rbRelWithLock_(function () {
    var context = rbRelRosterContext_();
    rbRelEnsureStudents_(selected, context);
    var sh = context.sheet;
    var targetRows = [];
    if (kind === 'sep' || kind === 'tog' || kind === 'togHard') {
      var header = rbRelHeader_(kind);
      var col = rbCol_(header, sh);
      var range = sh.getRange(2, col, Math.max(context.last - 1, 1), 1);
      range.setNumberFormat('@');
      var values = range.getValues();
      values.forEach(function (row, i) {
        var text = rbIdCellText_(row[0], context.timeZone);
        text = rbRelSetToken_(text, tag, false);
        if (selected.indexOf(context.idsByRow[i]) >= 0) text = rbRelSetToken_(text, tag, true);
        targetRows.push([text]);
      });
      range.setValues(targetRows);
    } else {
      var groupCol = rbCol_('쌍둥이·형제(묶음)', sh);
      var modeCol = rbCol_('쌍둥이·형제 배치', sh);
      var groupRange = sh.getRange(2, groupCol, Math.max(context.last - 1, 1), 1);
      var modeRange = sh.getRange(2, modeCol, Math.max(context.last - 1, 1), 1);
      groupRange.setNumberFormat('@');
      modeRange.setNumberFormat('@');
      var groupValues = groupRange.getValues();
      var modeValues = modeRange.getValues();
      for (var i = 0; i < groupValues.length; i++) {
        var existing = rbIdCellText_(groupValues[i][0], context.timeZone).trim();
        if (existing === tag && selected.indexOf(context.idsByRow[i]) < 0) {
          groupValues[i][0] = '';
          modeValues[i][0] = '';
        } else if (selected.indexOf(context.idsByRow[i]) >= 0) {
          groupValues[i][0] = tag;
          modeValues[i][0] = mode || '';
        }
      }
      groupRange.setValues(groupValues);
      modeRange.setValues(modeValues);
    }
    rbWriteSetting_(context.spreadsheet, '상태', '새로고침 필요');
  });
  return rbRelGetData();
}

function rbRelDeleteGroup(kind, tag) {
  kind = rbRelKind_(kind);
  tag = rbRelTag_(kind, tag);
  rbRelWithLock_(function () {
    var context = rbRelRosterContext_();
    var sh = context.sheet;
    if (kind === 'sep' || kind === 'tog' || kind === 'togHard') {
      var header = rbRelHeader_(kind);
      var range = sh.getRange(2, rbCol_(header, sh), Math.max(context.last - 1, 1), 1);
      range.setNumberFormat('@');
      var values = range.getValues().map(function (row) {
        return [rbRelSetToken_(rbIdCellText_(row[0], context.timeZone), tag, false)];
      });
      range.setValues(values);
    } else {
      var groupRange = sh.getRange(2, rbCol_('쌍둥이·형제(묶음)', sh), Math.max(context.last - 1, 1), 1);
      var modeRange = sh.getRange(2, rbCol_('쌍둥이·형제 배치', sh), Math.max(context.last - 1, 1), 1);
      groupRange.setNumberFormat('@');
      modeRange.setNumberFormat('@');
      var groups = groupRange.getValues();
      var modes = modeRange.getValues();
      for (var i = 0; i < groups.length; i++) {
        if (rbIdCellText_(groups[i][0], context.timeZone).trim() === tag) {
          groups[i][0] = '';
          modes[i][0] = '';
        }
      }
      groupRange.setValues(groups);
      modeRange.setValues(modes);
    }
    rbWriteSetting_(context.spreadsheet, '상태', '새로고침 필요');
  });
  return rbRelGetData();
}

function rbRelPairEdit(kind, idA, idB, add) {
  return rbRelHubEdit(kind, idA, [idB], add);
}

function rbRelHubEdit(kind, anchorId, otherIds, add) {
  if (kind !== 'sep' && kind !== 'tog' && kind !== 'togHard') {
    throw new Error('직접 관계 종류는 sep, tog 또는 togHard이어야 합니다.');
  }
  if (add !== true && add !== false) throw new Error('관계 추가 여부가 올바르지 않습니다.');
  anchorId = rbRelNormalizeId_(anchorId);
  var others = rbRelNormalizeIds_(otherIds).filter(function (id) { return id !== anchorId; });
  if (!others.length) return rbRelGetData();
  rbRelWithLock_(function () {
    var context = rbRelRosterContext_();
    rbRelEnsureStudents_([anchorId].concat(others), context);
    var header = rbRelHeader_(kind);
    var col = rbCol_(header, context.sheet);
    var range = context.sheet.getRange(2, col, Math.max(context.last - 1, 1), 1);
    range.setNumberFormat('@');
    var values = range.getValues();
    for (var i = 0; i < values.length; i++) {
      var sourceId = context.idsByRow[i];
      var text = rbIdCellText_(values[i][0], context.timeZone);
      if (sourceId === anchorId) {
        others.forEach(function (otherId) {
          text = rbRelSetToken_(text, otherId, add === true);
        });
      } else if (add !== true && others.indexOf(sourceId) >= 0) {
        text = rbRelSetToken_(text, anchorId, false);
      }
      values[i][0] = text;
    }
    range.setValues(values);
    rbWriteSetting_(context.spreadsheet, '상태', '새로고침 필요');
  });
  return rbRelGetData();
}

function rbRelKind_(kind) {
  if (kind !== 'sep' && kind !== 'tog' && kind !== 'togHard' && kind !== 'twin') {
    throw new Error('관계 종류가 올바르지 않습니다.');
  }
  return kind;
}

function rbRelTag_(kind, tag) {
  tag = String(tag || '').trim();
  if (kind !== 'twin') {
    if (!/^#[^\s,，]+$/.test(tag)) throw new Error('분리·같은반 묶음 이름은 #A처럼 #과 공백 없는 이름으로 입력하세요.');
  } else if (!tag || /[,，]/.test(tag)) {
    throw new Error('쌍둥이·형제 묶음 이름을 입력하세요. 쉼표는 사용할 수 없습니다.');
  }
  return tag;
}

function rbRelHeader_(kind) {
  if (kind === 'sep') return '분리배정(학생ID)';
  if (kind === 'tog') return '같은반희망(학생ID)';
  if (kind === 'togHard') return '같은반필수(학생ID)';
  throw new Error('학생ID 관계 종류가 올바르지 않습니다: ' + kind);
}

function rbRelNormalizeId_(id) {
  var normalized = rbNormId_(id);
  if (!normalized) throw new Error('학생ID 형식이 올바르지 않습니다: ' + id);
  return normalized;
}

function rbRelNormalizeIds_(ids) {
  if (!Array.isArray(ids)) throw new Error('학생 목록이 올바르지 않습니다.');
  var out = [];
  ids.forEach(function (id) {
    var normalized = rbRelNormalizeId_(id);
    if (out.indexOf(normalized) < 0) out.push(normalized);
  });
  return out;
}

function rbRelRosterContext_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(RB.SHEET.ROSTER);
  if (!sh) throw new Error('학생명단 시트를 찾을 수 없습니다.');
  var map = rbHeaderMap_(sh);
  ['학생ID', '이름', '분리배정(학생ID)', '같은반희망(학생ID)', '같은반필수(학생ID)',
    '쌍둥이·형제(묶음)', '쌍둥이·형제 배치'].forEach(function (name) {
    if (!map[name]) throw new Error('학생명단 헤더를 찾을 수 없습니다: ' + name);
  });
  var last = sh.getLastRow();
  var vals = last > 1 ? sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues() : [];
  var rowsById = Object.create(null);
  var idsByRow = [];
  var namesById = Object.create(null);
  vals.forEach(function (row, i) {
    var id = rbNormId_(rbIdCellText_(row[map['학생ID'] - 1], ss.getSpreadsheetTimeZone()));
    idsByRow.push(id || '');
    if (!id) return;
    if (rowsById[id] !== undefined) throw new Error('학생명단에 중복 학생ID가 있습니다: ' + id);
    rowsById[id] = i + 2;
    namesById[id] = rbIdCellText_(row[map['이름'] - 1], ss.getSpreadsheetTimeZone()).trim();
  });
  return {
    spreadsheet: ss,
    sheet: sh,
    map: map,
    last: last,
    values: vals,
    rowsById: rowsById,
    idsByRow: idsByRow,
    namesById: namesById,
    timeZone: ss.getSpreadsheetTimeZone()
  };
}

function rbRelEnsureStudents_(ids, context) {
  ids.forEach(function (id) {
    if (context.rowsById[id] === undefined || !context.namesById[id]) {
      throw new Error('학생명단에서 학생을 찾을 수 없습니다: ' + id);
    }
  });
}

function rbRelWithLock_(callback) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}

if (typeof module !== 'undefined') {
  module.exports = { rbRelSetToken_: rbRelSetToken_ };
}
