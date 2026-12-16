/* 오피스 라이트 — 앱 간 연계 (스프레드시트 ↔ 문서 ↔ 프레젠테이션) */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;
  const KC = 16384;

  async function pickTarget(type, what) {
    const open = OL.app.tabs.filter((t) => t.type === type);
    const label = OL.TYPE_INFO[type].label;
    if (!open.length) return OL.app.newDoc(type);
    const v = await OL.menu([{ header: `${what}을(를) 넣을 ${label}` }].concat(open.map((t) => ({ label: t.title, value: t.id, icon: OL.TYPE_INFO[type].icon }))).concat([{ sep: true }, { label: `새 ${label}`, value: '__new', icon: 'plus' }]), { x: window.innerWidth / 2 - 120, y: 120 });
    if (!v) return null;
    if (v === '__new') return OL.app.newDoc(type);
    const tab = OL.app.tabs.find((t) => t.id === v);
    OL.app.activate(tab.id);
    return tab;
  }

  function excelData(xl) {
    let b = xl.selBounds();
    if (b.r1 === b.r2 && b.c1 === b.c2) b = xl.currentRegion(xl.sel.ar, xl.sel.ac);
    const sh = xl.sh;
    const rows = [];
    for (let r = b.r1; r <= Math.min(b.r2, b.r1 + 300); r++) {
      if (xl.rowH(r) === 0) continue;
      const row = [];
      for (let c = b.c1; c <= Math.min(b.c2, b.c1 + 30); c++) {
        if (xl.colW(c) === 0) continue;
        const cell = sh.get(r, c);
        const d = xl.display(cell);
        const s = (cell && cell.s) || {};
        const m = sh.mergeAt(r, c);
        row.push({ text: d.t, b: !!s.b, i: !!s.i, color: s.color, fill: s.fill, align: s.h || (d.a === 'r' ? 'right' : d.a === 'c' ? 'center' : 'left'), w: xl.colW(c), covered: m && !(m.r1 === r && m.c1 === c), cs: m && m.r1 === r && m.c1 === c ? Math.min(m.c2, b.c2) - c + 1 : 1, rs: m && m.r1 === r && m.c1 === c ? Math.min(m.r2, b.r2) - r + 1 : 1 });
      }
      rows.push(row);
    }
    return { rows, bounds: b, truncated: b.r2 - b.r1 > 300 || b.c2 - b.c1 > 30 };
  }
  async function excelToWord(xl) {
    const d = excelData(xl);
    if (!d.rows.length) return;
    const total = d.rows[0].reduce((a, c) => a + c.w, 0);
    let html = `<table style="border-collapse:collapse;width:${Math.min(100, Math.round((total / 640) * 100))}%"><colgroup>${d.rows[0].map((c) => `<col style="width:${((c.w / total) * 100).toFixed(1)}%">`).join('')}</colgroup><tbody>`;
    d.rows.forEach((row) => {
      html += '<tr>';
      row.forEach((c) => {
        if (c.covered) return;
        let st = 'border:1px solid #000000;';
        if (c.fill) st += `background-color:${c.fill};`;
        let ps = `text-align:${c.align}`;
        let inner = OL.esc(c.text).replace(/\n/g, '<br>');
        if (c.b) inner = `<b>${inner}</b>`;
        if (c.i) inner = `<i>${inner}</i>`;
        if (c.color) inner = `<span style="color:${c.color}">${inner}</span>`;
        html += `<td style="${st}"${c.cs > 1 ? ` colspan="${c.cs}"` : ''}${c.rs > 1 ? ` rowspan="${c.rs}"` : ''}><p style="${ps}">${inner || '<br>'}</p></td>`;
      });
      html += '</tr>';
    });
    html += '</tbody></table><p><br></p>';
    const tab = await pickTarget('word', '표');
    if (!tab) return;
    const ed = tab.editor;
    if (!ed.range()) ed.focusEnd();
    ed.insertHTML(html);
    OL.toast(`표(${d.rows.length}행 × ${d.rows[0].length}열)를 '${tab.title}'에 넣었습니다.` + (d.truncated ? ' (300행·30열까지만)' : ''), 'ok');
  }
  async function excelToPpt(xl) {
    const d = excelData(xl);
    if (!d.rows.length) return;
    let rows = d.rows.map((r) => r.filter((c) => !c.covered));
    const C = Math.max(...rows.map((r) => r.length));
    if (rows.length > 15) { OL.toast('슬라이드에는 처음 15행만 넣습니다. 행이 많으면 여러 번 나눠 보내세요.', 'warn'); rows = rows.slice(0, 15); }
    const tab = await pickTarget('ppt', '표');
    if (!tab) return;
    const ed = tab.editor;
    ed.addSlide('titleOnly');
    const t = ed.slide.els.find((e) => e.ph === 'title');
    if (t) { t.paras[0].runs = [OL.pp.run(xl.sh.name, Object.assign({}, t.paras[0].runs[0] || {}, { t: undefined, size: 28, b: 1 }))]; t.paras[0].runs[0].t = xl.sh.name; }
    ed.undoStack.pop();
    ed.insertTable(rows.length, C, rows.map((r) => r.map((c) => ({ text: c.text, b: c.b, align: c.align }))));
    OL.toast(`'${tab.title}'에 표 슬라이드를 추가했습니다.`, 'ok');
  }
  async function sendImage(bytes, mime, w, hh, target) {
    const tab = await pickTarget(target === 'ppt' ? 'ppt' : 'word', '그림');
    if (!tab) return;
    const ed = tab.editor;
    if (target === 'ppt') { ed.addSlide('titleOnly'); ed.undoStack.pop(); ed.insertImageBytes(bytes, mime, w, hh); }
    else { if (!ed.range()) ed.focusEnd(); ed.insertImageBytes(bytes, mime, w, hh); }
    OL.toast(`'${tab.title}'에 그림을 넣었습니다.`, 'ok');
  }

  /* ---------- Word → slides ---------- */
  function wordOutline(we) {
    const body = we.body;
    const hs = OL.$$(':scope > h1, :scope > h2, :scope > h3', body);
    const levels = new Set(hs.map((x) => x.tagName));
    const titleTag = levels.has('H1') && levels.has('H2') ? 'H2' : levels.has('H1') ? 'H1' : levels.has('H2') ? 'H2' : null;
    const sectionTag = titleTag === 'H2' && levels.has('H1') ? 'H1' : null;
    let deckTitle = we.tab ? we.tab.title : '프레젠테이션';
    const sections = [];
    let cur = null;
    const textOf = (el) => el.innerText.replace(/\s+/g, ' ').trim();
    const push = (s) => { sections.push(s); cur = s; };
    if (!titleTag) {
      // no headings: group paragraphs 6 per slide, title = first sentence
      const ps = OL.$$(':scope > p, :scope > ul > li, :scope > ol > li', body).map(textOf).filter(Boolean);
      for (let i = 0; i < ps.length; i += 6) {
        const chunk = ps.slice(i, i + 6);
        const first = chunk[0].split(/(?<=[.!?。])\s/)[0].slice(0, 40);
        sections.push({ title: first, items: chunk.map((t) => ({ text: t.length > 160 ? t.slice(0, 157) + '…' : t, lvl: 0 })) });
      }
      return { deckTitle, sections, noHeadings: true };
    }
    const kids = Array.from(body.children).filter((el) => textOf(el) || el.querySelector('img,table') || el.tagName === 'TABLE');
    let skip = null;
    if (kids[0] && /^H[1-3]$/.test(kids[0].tagName) && kids[1] && /^H[1-3]$/.test(kids[1].tagName) && kids[0].tagName <= kids[1].tagName) { deckTitle = textOf(kids[0]); skip = kids[0]; }
    kids.forEach((el) => {
      const tag = el.tagName;
      if (el === skip) return;
      if (sectionTag && tag === sectionTag) { push({ title: textOf(el), section: true, items: [] }); return; }
      if (tag === titleTag) { push({ title: textOf(el), items: [] }); return; }
      if (!cur) push({ title: deckTitle, items: [] });
      else if (cur.section) cur.section = false;
      if (tag === 'H3' || tag === 'H4') { cur.items.push({ text: textOf(el), lvl: 0 }); return; }
      if (tag === 'P' || tag === 'BLOCKQUOTE') {
        const img = el.querySelector('img');
        if (img && !cur.image) { const r = we.images.get(img.getAttribute('src')); if (r) cur.image = { bytes: r.bytes, mime: r.mime, w: img.offsetWidth || parseFloat(img.style.width) || 400, h: img.offsetHeight || parseFloat(img.style.height) || 300 }; }
        const t = textOf(el);
        if (t) cur.items.push({ text: t.length > 160 ? t.slice(0, 157) + '…' : t, lvl: titleTag === 'H2' ? 0 : 0 });
        return;
      }
      if (tag === 'UL' || tag === 'OL') {
        const walk = (list, lvl) => Array.from(list.children).forEach((li) => { const clone = li.cloneNode(true); clone.querySelectorAll('ul,ol').forEach((x) => x.remove()); const t = clone.innerText.replace(/\s+/g, ' ').trim(); if (t) cur.items.push({ text: t, lvl: Math.min(lvl, 2) }); li.querySelectorAll(':scope > ul, :scope > ol').forEach((sub) => walk(sub, lvl + 1)); });
        walk(el, 0);
        return;
      }
      if (tag === 'TABLE' && !cur.table) cur.table = Array.from(el.rows).map((tr) => Array.from(tr.cells).map((td) => td.innerText.replace(/\s+/g, ' ').trim()));
    });
    return { deckTitle, sections };
  }
  async function wordToPpt(we) {
    const o = wordOutline(we);
    if (!o.sections.length) { OL.toast('슬라이드로 만들 내용이 없습니다. 문단에 [제목 1]/[제목 2] 스타일을 지정해 보세요.', 'warn'); return; }
    const tab = await OL.app.newDoc('ppt');
    tab.editor.loadOutline(o.deckTitle, o.sections);
    tab.title = o.deckTitle.slice(0, 40) || tab.title;
    OL.app.setDirty(tab, true);
    OL.app.renderTabs();
    OL.toast(o.noHeadings ? "제목 스타일이 없어 문단을 묶어 슬라이드를 만들었습니다. [홈 > 스타일]에서 '제목 1·2'를 쓰면 더 깔끔하게 나뉩니다." : `슬라이드 ${tab.editor.model.slides.length}장을 만들었습니다.`, { type: 'ok', ms: 5000 });
  }
  async function pptToWord(pe) {
    if (pe.editing) pe.endEdit();
    const out = pe.getOutline();
    let html = `<h1>${OL.esc(pe.tab.title)}</h1>`;
    out.forEach((s, i) => {
      html += `<h2>${OL.esc(s.title || `슬라이드 ${i + 1}`)}</h2>`;
      if (s.items.length) {
        let lvl = -1;
        s.items.forEach((it) => {
          const L = Math.min(it.lvl, 3);
          while (lvl < L) { html += '<ul>'; lvl++; }
          while (lvl > L) { html += '</ul>'; lvl--; }
          html += `<li>${OL.esc(it.text)}</li>`;
        });
        while (lvl >= 0) { html += '</ul>'; lvl--; }
      }
      s.tables.forEach((t) => { html += '<table style="border-collapse:collapse;width:100%"><tbody>' + t.map((r, ri) => '<tr>' + r.map((c) => `<td style="border:1px solid #000000${ri === 0 ? ';background-color:#dbe5f1' : ''}"><p>${ri === 0 ? '<b>' + OL.esc(c) + '</b>' : OL.esc(c)}</p></td>`).join('') + '</tr>').join('') + '</tbody></table><p><br></p>'; });
      if (s.notes) html += `<p style="color:#555555"><i>발표 메모: ${OL.esc(s.notes).replace(/\n/g, '<br>')}</i></p>`;
    });
    const tab = await OL.app.newDoc('word');
    tab.editor.body.innerHTML = html;
    tab.editor.resetUndo();
    tab.title = pe.tab.title + '_개요';
    OL.app.setDirty(tab, true);
    OL.app.renderTabs();
    OL.toast('슬라이드 제목·내용·노트로 문서를 만들었습니다.', 'ok');
  }
  async function wordTableToExcel(we) {
    let table = we.cellAtSel() ? we.cellAtSel().closest('table') : we.body.querySelector('table');
    if (!table) { OL.toast('문서에 표가 없습니다.', 'warn'); return; }
    const grid = we.gridOf(table);
    const tab = await OL.app.newDoc('excel');
    const xl = tab.editor;
    xl.tx(() => {
      const seen = new Set();
      grid.forEach((row, r) => row.forEach((td, c) => {
        if (!td) return;
        if (seen.has(td)) return;
        seen.add(td);
        xl.setInput(r, c, td.innerText.replace(/ /g, ' ').trim());
        if (r === 0) { const cell = xl.sh.get(r, c) || {}; xl.put(xl.si, r, c, Object.assign({}, cell, { s: OL.xl.patchStyle(cell.s, { b: 1, fill: '#dbe5f1', h: 'center' }) })); }
        if (td.colSpan > 1 || td.rowSpan > 1) { xl.markMeta(); xl.sh.merges.push({ r1: r, c1: c, r2: r + td.rowSpan - 1, c2: c + td.colSpan - 1 }); }
      }));
    });
    xl.autoFitCols(OL.xlRange(0, (grid[0] || []).length - 1));
    xl.undoStack = [];
    OL.app.setDirty(tab, true);
    OL.toast('표를 새 스프레드시트로 보냈습니다. 숫자는 계산할 수 있는 값으로 바뀝니다.', 'ok');
  }

  OL.bridge = { excelToWord, excelToPpt, sendImage, wordToPpt, pptToWord, wordTableToExcel, wordOutline };
})();
