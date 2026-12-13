'use strict';
(function () {
  const ss = SpreadsheetApp.getActive();
  const $ = id => document.getElementById(id);
  let toastTimer;
  window.trialToast = text => { $('toast').textContent = text; $('toast').style.display = 'block'; clearTimeout(toastTimer); toastTimer = setTimeout(() => { $('toast').style.display = 'none'; }, 5000); };
  const disabled = new Set(['rbImportReports', 'rbOpenReportUpload', 'rbReplaceMismatchedNames']);
  window.trialInvoke = function (name, args) {
    if (disabled.has(name)) throw Error('체험판에서는 통지표 가져오기를 지원하지 않습니다.');
    if (!/^[a-zA-Z][a-zA-Z0-9]*$/.test(name) || typeof window[name] !== 'function') throw Error('호출할 수 없는 함수: ' + name);
    try { return window[name](...args); } finally { render(); }
  };
  window.trialCloseDialog = function () { $('dialog-layer').replaceChildren(); render(); };
  window.trialShowDialog = function (html, title) {
    let source = window.DIALOG_FILES[html.name];
    if (!source) throw Error('HTML 파일을 찾을 수 없습니다: ' + html.name);
    source = source.replace(/<base\b[^>]*>/gi, '');
    source = source.replace(/<\?(!?=)\s*(\w+)\s*\?>/g, (_, raw, key) => {
      const value = String(html.vars[key] ?? '');
      return raw === '!=' ? value : value.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
    });
    // Apps Script의 비동기 체인과 host.close를 같은 탭의 함수에 연결한다.
    const bridge = `<script>(function(){function runner(ok,fail){return new Proxy({}, {get:function(_,name){if(name==='withSuccessHandler')return function(f){return runner(f,fail)};if(name==='withFailureHandler')return function(f){return runner(ok,f)};return function(){var args=Array.from(arguments);setTimeout(function(){try{var result=parent.trialInvoke(String(name),args);if(ok)ok(result)}catch(e){if(fail)fail(e);else console.error(e)}},0)}}})}window.google={script:{run:runner(),host:{close:function(){parent.trialCloseDialog()},setHeight:function(){},setWidth:function(){}}}}})();<\/script>`;
    source = source.replace(/<head([^>]*)>/i, '<head$1>' + bridge);
    const overlay = document.createElement('div'); overlay.className = 'overlay';
    const box = document.createElement('section'); box.className = 'dialog'; box.style.width = Math.min(html.width + 20, innerWidth * .96) + 'px'; box.style.height = Math.min(html.height + 48, innerHeight * .94) + 'px';
    const head = document.createElement('div'); head.className = 'dialog-head'; head.append(document.createTextNode(title));
    const close = document.createElement('button'); close.textContent = '×'; close.setAttribute('aria-label', '닫기'); close.onclick = window.trialCloseDialog; head.append(close);
    const iframe = document.createElement('iframe'); iframe.title = title; iframe.srcdoc = source;
    box.append(head, iframe); overlay.append(box); $('dialog-layer').replaceChildren(overlay);
  };
  function letter(c) { let s = ''; while (c) { c--; s = String.fromCharCode(65 + c % 26) + s; c = Math.floor(c / 26); } return s; }
  function selectCell(td, sh, r, c) { $('cell-address').textContent = letter(c) + r; $('cell-value').textContent = sh.getRange(r, c).getDisplayValue(); }
  function edit(sh, r, c, value, oldValue) {
    const range = sh.getRange(r, c); range.setValue(value);
    try { if (typeof onEdit === 'function') onEdit({ source: ss, range, value, oldValue }); } catch (e) { console.error(e); alert('편집 처리 오류: ' + e.message); }
    render();
  }
  function render() {
    const sh = ss.getActiveSheet(); if (!sh) return;
    const tabs = $('tabs'); tabs.replaceChildren();
    ss.getSheets().filter(s => !s.hidden).forEach(s => { const btn = document.createElement('button'); btn.textContent = s.name; btn.className = s === sh ? 'active' : ''; if (s.tabColor) btn.style.borderTop = '3px solid ' + s.tabColor; btn.onclick = () => { ss.setActiveSheet(s); $('grid-scroll').scrollTo(0, 0); render(); }; tabs.append(btn); });
    const cols = Math.min(Math.max(sh.getLastColumn(), 12), 50), rows = Math.min(Math.max(sh.getLastRow() + 5, 35), 500);
    const shown = Array.from({ length: cols }, (_, i) => i + 1).filter(c => !sh.hiddenColumns.has(c));
    const grid = $('grid'); grid.replaceChildren(); grid.style.width = (45 + shown.reduce((n, c) => n + (sh.widths[c] || 100), 0)) + 'px';
    const cg = document.createElement('colgroup'); const first = document.createElement('col'); first.style.width = '45px'; cg.append(first);
    shown.forEach(c => { const col = document.createElement('col'); col.style.width = (sh.widths[c] || 100) + 'px'; cg.append(col); }); grid.append(cg);
    const thead = document.createElement('thead'), hr = document.createElement('tr'); const corner = document.createElement('th'); corner.textContent = ''; hr.append(corner);
    shown.forEach(c => { const th = document.createElement('th'); th.textContent = letter(c); th.style.width = (sh.widths[c] || 100) + 'px'; hr.append(th); }); thead.append(hr); grid.append(thead);
    const body = document.createElement('tbody');
    for (let r = 1; r <= rows; r++) {
      const tr = document.createElement('tr'); if (sh.heights[r]) tr.style.height = sh.heights[r] + 'px';
      const rn = document.createElement('th'); rn.className = 'rownum'; rn.textContent = r; tr.append(rn);
      for (const c of shown) {
        const merge = sh.merges.find(m => r >= m.row && r < m.row + m.rows && c >= m.col && c < m.col + m.cols);
        if (merge && (r !== merge.row || c !== merge.col)) continue;
        const x = sh.data.get(r + ',' + c) || {}; const td = document.createElement('td');
        if (merge) { td.colSpan = shown.filter(k => k >= merge.col && k < merge.col + merge.cols).length || 1; td.rowSpan = merge.rows; }
        if (x.background) td.style.background = x.background; if (x.color) td.style.color = x.color; if (x.weight) td.style.fontWeight = x.weight; if (x.fontStyle) td.style.fontStyle = x.fontStyle; if (x.fontSize) td.style.fontSize = x.fontSize + 'px'; if (x.align) td.style.textAlign = x.align; if (x.valign) td.style.verticalAlign = x.valign; if (x.wrap) td.style.whiteSpace = 'pre-wrap'; if (x.note) td.title = x.note;
        const value = x.formula ? sh.formula(x.formula) : (x.value ?? ''); const editable = sh.name === '학생명단' && r > 1 && !x.formula;
        if (editable && x.validation && x.validation.type === 'checkbox') { const input = document.createElement('input'); input.type = 'checkbox'; input.checked = value === true; input.onchange = () => edit(sh, r, c, input.checked, value); td.append(input); }
        else if (editable && x.validation && ['list', 'range'].includes(x.validation.type) && !x.validation.allowInvalid) {
          const select = document.createElement('select'); let opts = x.validation.type === 'list' ? x.validation.list : x.validation.range.getDisplayValues().flat().filter(Boolean); opts = [...new Set(['', String(value), ...opts.map(String)])];
          opts.forEach(v => { const o = document.createElement('option'); o.value = v; o.textContent = v; o.selected = v === String(value); select.append(o); }); select.onchange = () => edit(sh, r, c, select.value, value); td.append(select);
        } else if (editable && x.validation && ['list', 'range'].includes(x.validation.type)) {
          const input = document.createElement('input'), list = document.createElement('datalist'); const id = 'list-' + r + '-' + c; input.setAttribute('list', id); input.value = value; list.id = id;
          const options = x.validation.type === 'list' ? x.validation.list : x.validation.range.getDisplayValues().flat().filter(Boolean);
          options.forEach(v => { const o = document.createElement('option'); o.value = v; list.append(o); }); input.onchange = () => edit(sh, r, c, input.value, value); td.append(input, list);
        } else {
          td.textContent = value;
          if (editable) { td.contentEditable = 'true'; td.classList.add('editable'); td.onblur = () => { let v = td.textContent; if (v !== String(value)) { if (/^\d+(\.\d+)?$/.test(v)) v = Number(v); edit(sh, r, c, v, value); } }; td.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); td.blur(); } }; }
          else if (!merge && !x.wrap && typeof value === 'string' && value.length * 7 > (sh.widths[c] || 100) - 12) {
            // 시트처럼 오른쪽 빈 셀에는 긴 글자가 이어져 보인다.
            let width = sh.widths[c] || 100;
            for (const next of shown.filter(n => n > c)) { const v = sh.data.get(r + ',' + next); if (v && (v.formula || (v.value !== undefined && v.value !== ''))) break; if (sh.merges.some(m => r >= m.row && r < m.row + m.rows && next >= m.col && next < m.col + m.cols)) break; width += sh.widths[next] || 100; if (width >= 900) break; }
            if (width > (sh.widths[c] || 100)) { td.style.position = 'relative'; td.style.overflow = 'visible'; const span = document.createElement('span'); span.className = 'overflow-label'; span.style.maxWidth = (width - 12) + 'px'; span.style.background = x.background || '#fff'; span.textContent = value; td.replaceChildren(span); }
          }
        }
        td.onclick = () => selectCell(td, sh, r, c);
        if (r <= sh.frozenRows) { td.style.position = 'sticky'; td.style.top = (25 + (r - 1) * 24) + 'px'; td.style.zIndex = '1'; if (!x.background) td.style.background = '#fff'; }
        tr.append(td);
      }
      body.append(tr);
    }
    grid.append(body);
  }
  function menuBox(menu, x, y, level) {
    [...$('menu-layer').querySelectorAll('.menu')].forEach(el => { if (+el.dataset.level >= level) el.remove(); });
    const box = document.createElement('div'); box.className = 'menu'; box.dataset.level = level; box.style.left = x + 'px'; box.style.top = y + 'px';
    menu.items.forEach(item => {
      const el = document.createElement('div');
      if (item.separator) { el.className = 'menu-separator'; box.append(el); return; }
      el.className = 'menu-item'; el.textContent = item.label;
      if (item.submenu) { const arrow = document.createElement('span'); arrow.className = 'arrow'; arrow.textContent = '▶'; el.append(arrow); el.onmouseenter = () => { const rect = el.getBoundingClientRect(); menuBox(item.submenu, rect.right - 2, rect.top, level + 1); }; el.onclick = e => { e.stopPropagation(); const rect = el.getBoundingClientRect(); menuBox(item.submenu, rect.right - 2, rect.top, level + 1); }; }
      else el.onclick = e => { e.stopPropagation(); $('menu-layer').replaceChildren(); try { window.trialInvoke(item.fn, []); } catch (error) { console.error(error); alert('실행하지 못했습니다: ' + error.message); } };
      box.append(el);
    }); $('menu-layer').append(box);
  }
  $('menu-button').onclick = e => { e.stopPropagation(); if ($('menu-layer').children.length) { $('menu-layer').replaceChildren(); return; } const rect = e.currentTarget.getBoundingClientRect(); menuBox(window.trialMenu, rect.left, rect.bottom, 0); };
  document.addEventListener('click', e => { if (!e.target.closest('.menu')) $('menu-layer').replaceChildren(); });
  onOpen();
  // 실제 배포 템플릿처럼 ① 초기 설정을 마친 상태로 시작한다(창 없이 같은 단계 실행).
  try {
    rbSetup();
    var ssStart = SpreadsheetApp.getActive(), guide = ssStart.getSheetByName(RB.SHEET.GUIDE);
    if (guide) ssStart.setActiveSheet(guide);
  } catch (error) { console.error('초기 설정 실패', error); }
  $('dialog-layer').replaceChildren(); $('toast').textContent = ''; $('toast').style.display = 'none';
  render();
})();
