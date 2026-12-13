'use strict';
// tests/sheets.test.js의 MockRange를 바탕으로 한 브라우저 전용 축소 구현.
(function () {
  const colNum = s => [...s].reduce((a, x) => a * 26 + x.charCodeAt(0) - 64, 0);
  function bounds(args, sheet) {
    if (typeof args[0] !== 'string') return { row: args[0], col: args[1], rows: args[2] || 1, cols: args[3] || 1 };
    const s = args[0].replace(/\$/g, '').toUpperCase();
    let m = s.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
    if (m) return { row: +m[2], col: colNum(m[1]), rows: (m[4] ? +m[4] : +m[2]) - +m[2] + 1, cols: (m[3] ? colNum(m[3]) : colNum(m[1])) - colNum(m[1]) + 1 };
    m = s.match(/^(\d+):(\d+)$/);
    if (m) return { row: +m[1], col: 1, rows: +m[2] - +m[1] + 1, cols: sheet.maxCols };
    throw Error('지원하지 않는 범위: ' + s);
  }
  class MockRange {
    constructor(sheet, b) { this.sheet = sheet; this.bounds = b; }
    each(fn) { let b = this.bounds; for (let r = 0; r < b.rows; r++) for (let c = 0; c < b.cols; c++) fn(this.sheet.cell(b.row + r, b.col + c), r, c); return this; }
    matrix(fn) { let b = this.bounds; return Array.from({ length: b.rows }, (_, r) => Array.from({ length: b.cols }, (_, c) => fn(this.sheet.cell(b.row + r, b.col + c), r, c))); }
    getValues() { return this.matrix(x => x.formula ? this.sheet.formula(x.formula) : (x.value ?? '')); }
    getValue() { return this.getValues()[0][0]; }
    getDisplayValues() { return this.getValues().map(row => row.map(v => v == null ? '' : String(v))); }
    getDisplayValue() { return this.getDisplayValues()[0][0]; }
    setValue(v) { return this.each(x => { if (typeof v === 'string' && v.startsWith('=')) { x.formula = v; x.value = ''; } else { x.value = v; delete x.formula; } }); }
    setValues(v) { if (v.length !== this.bounds.rows || v.some(row => row.length !== this.bounds.cols)) throw Error('setValues 크기가 범위와 다릅니다'); return this.each((x, r, c) => { const val = v[r][c]; if (typeof val === 'string' && val.startsWith('=')) { x.formula = val; x.value = ''; } else { x.value = val; delete x.formula; } }); }
    setFormulas(v) { return this.each((x, r, c) => { x.formula = v[r][c]; x.value = ''; }); }
    setFormula(v) { return this.each(x => { x.formula = v; x.value = ''; }); }
    getBackgrounds() { return this.matrix(x => x.background || '#ffffff'); }
    setBackgrounds(v) { return this.each((x, r, c) => { x.background = v[r][c]; }); }
    getDataValidation() { return this.sheet.cell(this.bounds.row, this.bounds.col).validation || null; }
    setDataValidation(v) { return this.each(x => { x.validation = v; }); }
    clearDataValidations() { return this.setDataValidation(null); }
    insertCheckboxes() { return this.each(x => { x.validation = { type: 'checkbox' }; if (x.value === '' || x.value == null) x.value = false; }); }
    copyTo(target) { const v = this.getDataValidation(); target.setDataValidation(v); return this; }
    clearContent() { return this.each(x => { x.value = ''; delete x.formula; }); }
    clear() { return this.each(x => { for (const key of Object.keys(x)) delete x[key]; }); }
    clearNote() { return this.setNote(null); }
    getSheet() { return this.sheet; } getRow() { return this.bounds.row; } getColumn() { return this.bounds.col; }
    getLastColumn() { return this.bounds.col + this.bounds.cols - 1; } getNumRows() { return this.bounds.rows; } getNumColumns() { return this.bounds.cols; }
    merge() { this.sheet.merges.push({ ...this.bounds }); return this; }
    breakApart() { this.sheet.merges = []; return this; }
    protect() { return this.sheet.protect(); }
  }
  for (const [method, prop] of Object.entries({ setBackground: 'background', setFontWeight: 'weight', setFontColor: 'color', setFontStyle: 'fontStyle', setFontSize: 'fontSize', setHorizontalAlignment: 'align', setVerticalAlignment: 'valign', setWrap: 'wrap', setNote: 'note' })) {
    MockRange.prototype[method] = function (value) { return this.each(x => { x[prop] = value; }); };
  }
  for (const method of ['setBorder', 'setNumberFormat', 'setFontFamily']) MockRange.prototype[method] = function () { return this; };
  class MockSheet {
    constructor(name) { this.name = name; this.data = new Map(); this.maxRows = 1000; this.maxCols = 26; this.widths = {}; this.heights = {}; this.hiddenColumns = new Set(); this.merges = []; this.frozenRows = 0; this.hidden = false; this.protections = []; }
    cell(r, c) { if (r < 1 || c < 1) throw Error('잘못된 셀 위치: ' + r + ',' + c); this.maxRows = Math.max(r, this.maxRows); this.maxCols = Math.max(c, this.maxCols); const key = r + ',' + c; if (!this.data.has(key)) this.data.set(key, {}); return this.data.get(key); }
    getRange() { return new MockRange(this, bounds(arguments, this)); }
    getName() { return this.name; } getMaxRows() { return this.maxRows; } getMaxColumns() { return this.maxCols; }
    getLastRow() { let n = 0; for (const [key, x] of this.data) if ((x.value !== undefined && x.value !== '' && x.value !== null) || x.formula) n = Math.max(n, +key.split(',')[0]); return n; }
    getLastColumn() { let n = 0; for (const [key, x] of this.data) if ((x.value !== undefined && x.value !== '' && x.value !== null) || x.formula) n = Math.max(n, +key.split(',')[1]); return n; }
    formula(f) {
      let m = f.match(/=IF\(OR\(([A-Z]+)(\d+)="",([A-Z]+)(\d+)=""\)/i);
      if (m) { let a = this.cell(+m[2], colNum(m[1])).value, b = this.cell(+m[4], colNum(m[3])).value; return a && b ? a + '-' + String(b).padStart(2, '0') : ''; }
      const val = (sheet, r, c) => { const x = sheet.data.get(r + ',' + c) || {}; return x.formula ? sheet.formula(x.formula) : (x.value ?? ''); };
      m = f.match(/^=COUNTIFS\((.*)\)$/);
      if (m) {
        const parts = m[1].split(','), conditions = [];
        for (let i = 0; i < parts.length; i += 2) { const ref = parts[i].match(/^'([^']+)'!\$([A-Z]+)\$2:\$[A-Z]+$/); if (!ref) return ''; const sheet = ss.getSheetByName(ref[1]); let want = parts[i + 1]; if (want === 'TRUE') want = true; else if (want.startsWith('"')) want = want.slice(1, -1); else want = Number(want); conditions.push({ sheet, col: colNum(ref[2]), want }); }
        const sheet = conditions[0].sheet; let n = 0;
        for (let r = 2, end = sheet.getLastRow(); r <= end; r++) if (conditions.every(x => { const v = val(x.sheet, r, x.col); return x.want === '<>' ? v !== '' : String(v) === String(x.want); })) n++;
        return n;
      }
      m = f.match(/^=SUM\(([A-Z]+)(\d+):[A-Z]+(\d+)\)$/);
      if (m) { let sum = 0; for (let r = +m[2]; r <= +m[3]; r++) sum += Number(val(this, r, colNum(m[1]))) || 0; return sum; }
      m = f.match(/^=IFERROR\(ROUND\(AVERAGE\(([A-Z]+)(\d+):[A-Z]+(\d+)\),2\),""\)$/);
      if (m) { const a = []; for (let r = +m[2]; r <= +m[3]; r++) { let v = val(this, r, colNum(m[1])); if (typeof v === 'number') a.push(v); } return a.length ? Math.round(a.reduce((x, y) => x + y, 0) / a.length * 100) / 100 : ''; }
      m = f.match(/^=IFERROR\(ROUND\(\(E(\d+)\*3\+F\d+\*2\+G\d+\)\/\(E\d+\+F\d+\+G\d+\),2\),""\)$/);
      if (m) { const r = +m[1], e = +val(this, r, 5), g = +val(this, r, 7), mid = +val(this, r, 6), total = e + mid + g; return total ? Math.round((e * 3 + mid * 2 + g) / total * 100) / 100 : ''; }
      m = f.match(/^=IFERROR\(ROUND\(AVERAGEIFS\('([^']+)'!\$([A-Z]+)\$2:\$[A-Z]+,'[^']+'!\$([A-Z]+)\$2:\$[A-Z]+,(\d+)\),1\),""\)$/);
      if (m) { const sheet = ss.getSheetByName(m[1]), values = []; for (let r = 2, end = sheet.getLastRow(); r <= end; r++) { const v = val(sheet, r, colNum(m[2])); if (typeof v === 'number' && Number(val(sheet, r, colNum(m[3]))) === +m[4]) values.push(v); } return values.length ? Math.round(values.reduce((a, b) => a + b, 0) / values.length * 10) / 10 : ''; }
      // 스파크라인 등 위에서 명시하지 않은 수식은 계산하지 않는다.
      return '';
    }
    clear() { this.data.clear(); this.merges = []; return this; }
    setColumnWidth(c, w) { this.widths[c] = w; return this; } setColumnWidths(c, n, w) { for (let i = 0; i < n; i++) this.widths[c + i] = w; return this; }
    setRowHeight(r, h) { this.heights[r] = h; return this; } setFrozenRows(n) { this.frozenRows = n; return this; } setFrozenColumns(n) { this.frozenCols = n; return this; }
    setTabColor(c) { this.tabColor = c; return this; } setHiddenGridlines() { return this; }
    hideColumns(c, n = 1) { for (let i = 0; i < n; i++) this.hiddenColumns.add(c + i); return this; }
    showColumns(c, n = 1) { for (let i = 0; i < n; i++) this.hiddenColumns.delete(c + i); return this; }
    hideRows() { return this; } showRows() { return this; } hideSheet() { this.hidden = true; return this; }
    insertRowsAfter(after, n) { this.shift('row', after, n); this.maxRows += n; return this; }
    deleteRow(r) { this.shift('row', r - 1, -1); return this; }
    insertColumnsAfter(after, n) { this.shift('col', after, n); this.maxCols += n; return this; }
    insertColumnAfter(c) { return this.insertColumnsAfter(c, 1); } insertColumnBefore(c) { return this.insertColumnsAfter(c - 1, 1); }
    deleteColumn(c) { this.shift('col', c - 1, -1); return this; }
    shift(axis, after, n) { const next = new Map(); for (const [key, value] of this.data) { let [r, c] = key.split(',').map(Number); let v = axis === 'row' ? r : c; if (n < 0 && v === after + 1) continue; if (v > after) { if (axis === 'row') r += n; else c += n; } next.set(r + ',' + c, value); } this.data = next; }
    getProtections() { return this.protections; }
    protect() { const p = { description: '', getDescription() { return this.description; }, setDescription(s) { this.description = s; return this; }, setWarningOnly() { return this; } }; this.protections.push(p); return p; }
    setConditionalFormatRules() { return this; } clearConditionalFormatRules() { return this; }
    newChart() { return noopBuilder(); } insertChart() { return this; } getCharts() { return []; } removeChart() { return this; }
  }
  function noopBuilder() { return new Proxy({}, { get: (_, k) => k === 'build' ? () => ({}) : () => noopBuilder() }); }
  class Menu { constructor(name) { this.name = name; this.items = []; } addItem(label, fn) { this.items.push({ label, fn }); return this; } addSeparator() { this.items.push({ separator: true }); return this; } addSubMenu(menu) { this.items.push({ label: menu.name, submenu: menu }); return this; } addToUi() { window.trialMenu = this; return this; } }
  const ss = {
    sheets: [], active: null,
    getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; },
    insertSheet(n, i) { let s = new MockSheet(n); if (typeof i === 'number') this.sheets.splice(i, 0, s); else this.sheets.push(s); if (!this.active) this.active = s; return s; },
    getSheets() { return this.sheets.slice(); }, getActiveSheet() { return this.active; }, setActiveSheet(s) { this.active = s; return s; },
    deleteSheet(s) { this.sheets.splice(this.sheets.indexOf(s), 1); if (this.active === s) this.active = this.sheets[0]; },
    moveActiveSheet(pos) { this.sheets.splice(this.sheets.indexOf(this.active), 1); this.sheets.splice(pos - 1, 0, this.active); },
    toast(s, title) { if (window.trialToast) window.trialToast((title ? title + '\n' : '') + s); }, getSpreadsheetTimeZone() { return 'Asia/Seoul'; }
  };
  ss.insertSheet('시트1');
  const ui = {
    ButtonSet: { OK: 'OK', YES_NO: 'YES_NO', OK_CANCEL: 'OK_CANCEL' }, Button: { OK: 'OK', YES: 'YES', NO: 'NO', CANCEL: 'CANCEL', CLOSE: 'CLOSE' },
    createMenu: n => new Menu(n),
    alert(...a) { const isChoice = a.includes('YES_NO') || a.includes('OK_CANCEL'); const text = a.filter(x => !['OK', 'YES_NO', 'OK_CANCEL'].includes(x)).join('\n\n'); if (isChoice) return confirm(text) ? (a.includes('YES_NO') ? 'YES' : 'OK') : (a.includes('YES_NO') ? 'NO' : 'CANCEL'); alert(text); return 'OK'; },
    prompt(...a) { const result = prompt(a.filter(x => !['OK', 'YES_NO', 'OK_CANCEL'].includes(x)).join('\n\n')); return { getSelectedButton: () => result === null ? 'CANCEL' : 'OK', getResponseText: () => result || '' }; },
    showModalDialog: (html, title) => window.trialShowDialog(html, title), showModelessDialog: (html, title) => window.trialShowDialog(html, title), showSidebar: html => window.trialShowDialog(html, html.title || '사이드바')
  };
  function validation() { const rule = {}; const b = { requireValueInList(list) { rule.type = 'list'; rule.list = list; return b; }, requireValueInRange(range) { rule.type = 'range'; rule.range = range; return b; }, requireNumberBetween(a, z) { rule.type = 'number'; rule.min = a; rule.max = z; return b; }, setAllowInvalid(v) { rule.allowInvalid = v; return b; }, setHelpText(v) { rule.help = v; return b; }, build() { return rule; } }; return b; }
  const props = {};
  window.SpreadsheetApp = { getActive: () => ss, getActiveSpreadsheet: () => ss, getUi: () => ui, flush() {}, newDataValidation: validation, newConditionalFormatRule: noopBuilder, BorderStyle: { SOLID: 'SOLID', SOLID_MEDIUM: 'SOLID_MEDIUM' }, ProtectionType: { SHEET: 'SHEET', RANGE: 'RANGE' }, CopyPasteType: { PASTE_DATA_VALIDATION: 'PASTE_DATA_VALIDATION' } };
  window.Charts = { ChartType: { COLUMN: 'COLUMN', BAR: 'BAR', PIE: 'PIE' } };
  window.PropertiesService = { getDocumentProperties: () => ({ getProperty: k => props[k] || null, setProperty(k, v) { props[k] = String(v); return this; }, deleteProperty(k) { delete props[k]; return this; } }) };
  window.LockService = { getDocumentLock: () => ({ waitLock() {}, releaseLock() {}, tryLock: () => true }) };
  function output(name, vars) { return { name, vars, width: 600, height: 500, setWidth(v) { this.width = v; return this; }, setHeight(v) { this.height = v; return this; }, setTitle(v) { this.title = v; return this; } }; }
  window.HtmlService = { createHtmlOutputFromFile: name => output(name, {}), createTemplateFromFile(name) { return { evaluate() { return output(name, this); } }; } };
})();
