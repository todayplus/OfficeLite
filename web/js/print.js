/* 오피스 라이트 — 인쇄 미리보기 · 인쇄 · PDF 저장 */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;
  const desk = window.olDesktop || null;
  const MM = 96 / 25.4;

  // slide rendering CSS (shared by the app and by print documents)
  const SLIDE_CSS = `
.ps{position:relative;overflow:hidden;font-family:'맑은 고딕','Malgun Gothic',sans-serif;color:#000;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.ps .pe{position:absolute;box-sizing:border-box;transform-origin:50% 50%}
.ps .pe-svg{position:absolute;left:0;top:0;overflow:visible}
.ps .pe-image img{display:block;user-select:none}
.ps .pe-crop{position:absolute;inset:0;overflow:hidden}
.ps .pe-text{position:absolute;inset:0;display:flex;flex-direction:column;box-sizing:border-box;overflow:visible}
.ps .pe-text.v-top{justify-content:flex-start}.ps .pe-text.v-middle{justify-content:center}.ps .pe-text.v-bottom{justify-content:flex-end}
.ps .pe-tx{outline:none;word-wrap:break-word;overflow-wrap:break-word;white-space:pre-wrap}
.ps .pe-text.nowrap .pe-tx{white-space:pre}
.ps .pe-tx p{margin:0;white-space:pre-wrap}
.ps .pe-tx a{color:inherit}
.ps .pe-table{border-collapse:collapse;table-layout:fixed}
.ps .pe-table td{padding:3px 6px;box-sizing:border-box;overflow:hidden}
.ps .ph-hint{position:absolute;inset:0;padding:inherit;color:#9aa0a6 !important;pointer-events:none;display:flex;align-items:center;justify-content:inherit}
.ps .pe-text.v-top .ph-hint{align-items:flex-start}
`;
  OL.SLIDE_CSS = SLIDE_CSS;
  const st = document.createElement('style');
  st.textContent = SLIDE_CSS;
  document.head.appendChild(st);

  const PREVIEW_CSS = `
:host{display:block}
.pages{display:flex;flex-direction:column;align-items:center;gap:18px;padding:18px}
.page{position:relative;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.25);overflow:hidden;flex:none}
.page .inner{position:absolute;overflow:hidden}
.pnum{position:absolute;left:0;right:0;font:9pt 'Malgun Gothic',sans-serif;color:#444}
.hdr,.ftr{position:absolute;font:9pt 'Malgun Gothic',sans-serif;color:#444;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.strip{display:flex;gap:24px;padding:18px;align-items:flex-start;width:max-content}
.flowwrap{position:relative}
.sizer{overflow:hidden}
`;
  // 인쇄용 CSS의 body 규칙(문서 기본 글꼴·크기·줄 간격)은 그림자 DOM 안에서는 맞는 요소가 없어
  // 적용되지 않음 → 미리보기에서는 본문 상자에 걸어 줌(안 그러면 앱 글꼴로 조판돼 쪽수가 달라짐)
  const scopeBody = (css, sel) => String(css || '').replace(/(^|[}\s;])body(\s*\{)/g, `$1${sel}$2`);

  function docFor(job, o) {
    const ed = job.editor;
    if (job.kind === 'flow') {
      return { kind: 'flow', job, html: job.html, paper: { w: job.page.w / MM, h: job.page.h / MM } };
    }
    if (job.kind === 'excel') {
      const r = ed.printPages(o);
      const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${OL.esc(job.title)}</title><style>${r.css}</style></head><body>${r.pages.join('')}</body></html>`;
      return { kind: 'pages', pages: r.pages.map((p) => ({ html: p })), css: r.css, paper: r.paper, html, margin: { x: r.paper.mx, y: r.paper.my }, footer: true };
    }
    if (job.kind === 'slides') {
      const m = ed.model;
      const idx = m.slides.map((s, i) => i).filter((i) => o.hidden || !m.slides[i].hidden);
      const W = m.w, H = m.h;
      let pages = [], css = SLIDE_CSS + 'body{margin:0}.sp{break-after:page;overflow:hidden;position:relative}.sp:last-child{break-after:auto}.cell{position:absolute;overflow:hidden;border:1px solid #bbb;box-sizing:border-box}.nt{position:absolute;font:12pt/1.6 "Malgun Gothic",sans-serif;white-space:pre-wrap;color:#222}.hn{position:absolute;font:9pt "Malgun Gothic",sans-serif;color:#666}';
      let paper;
      const slideBox = (i, x, y, w, hh, border) => { const k = Math.min(w / W, hh / H); const ox = x + (w - W * k) / 2, oy = y + (hh - H * k) / 2; return `<div class="cell" style="left:${ox}px;top:${oy}px;width:${W * k}px;height:${H * k}px;${border ? '' : 'border:none'}"><div style="transform:scale(${k});transform-origin:0 0">${ed.slideHTMLFor(i, true)}</div></div>`; };
      if (o.layout === 'slide') {
        paper = { w: W / MM, h: H / MM, mx: 0, my: 0 };
        css += `@page{size:${(W / MM).toFixed(2)}mm ${(H / MM).toFixed(2)}mm;margin:0}`;
        pages = idx.map((i) => `<div class="sp" style="width:${W}px;height:${H}px">${ed.slideHTMLFor(i, true)}</div>`);
      } else {
        paper = { w: 210, h: 297, mx: 12, my: 12 };
        css += '@page{size:210mm 297mm;margin:12mm;@bottom-center{content:counter(page);font-size:9pt;color:#666}}';
        const PW = (210 - 24) * MM, PH = (297 - 24) * MM - 4;
        if (o.layout === 'notes') {
          pages = idx.map((i) => `<div class="sp" style="width:${PW}px;height:${PH}px">${slideBox(i, 0, 0, PW, PH * 0.45, true)}<div class="nt" style="left:0;top:${PH * 0.5}px;width:${PW}px;height:${PH * 0.5}px">${OL.esc(m.slides[i].notes || '')}</div><div class="hn" style="right:0;top:${PH * 0.46}px">슬라이드 ${i + 1}</div></div>`);
        } else {
          const n = +o.layout.replace('handout', '') || 4;
          const cols = n === 2 ? 1 : 2, rows = n === 2 ? 2 : n === 4 ? 2 : 3;
          const gap = 14, cw = (PW - gap * (cols - 1)) / cols, chh = (PH - gap * (rows - 1)) / rows;
          for (let p = 0; p < idx.length; p += n) {
            let inner = '';
            idx.slice(p, p + n).forEach((i, j) => { const c = j % cols, r = Math.floor(j / cols); inner += slideBox(i, c * (cw + gap), r * (chh + gap), cw, chh - 14, true) + `<div class="hn" style="left:${c * (cw + gap)}px;top:${r * (chh + gap) + chh - 12}px">${i + 1}</div>`; });
            pages.push(`<div class="sp" style="width:${PW}px;height:${PH}px">${inner}</div>`);
          }
        }
      }
      const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${OL.esc(job.title)}</title><style>${css}</style></head><body>${pages.join('')}</body></html>`;
      return { kind: 'pages', pages: pages.map((p) => ({ html: p })), css, paper, html, margin: { x: paper.mx, y: paper.my }, footer: o.layout !== 'slide' };
    }
    throw new Error('인쇄할 수 없는 문서입니다.');
  }

  function renderPages(doc, root) {
    const W = doc.paper.w * MM, H = doc.paper.h * MM;
    const mx = (doc.margin.x || 0) * MM, my = (doc.margin.y || 0) * MM;
    let html = `<style>${PREVIEW_CSS}${scopeBody(doc.css, '.page')}</style><div class="pages">`;
    doc.pages.forEach((p, i) => {
      html += `<div class="page" style="width:${W}px;height:${H}px"><div class="inner" style="left:${mx}px;top:${my}px;width:${W - 2 * mx}px;height:${H - 2 * my}px">${p.html}</div>${doc.footer ? `<div class="pnum" style="bottom:${Math.max(4, my / 2 - 6)}px;text-align:center">${i + 1}${doc.kind === 'pages' && doc.css.includes('counter(pages)') ? ' / ' + doc.pages.length : ''}</div>` : ''}</div>`;
    });
    root.innerHTML = html + '</div>';
    return doc.pages.length;
  }
  async function renderFlow(doc, root) {
    const j = doc.job;
    const p = j.page;
    const cw = p.w - p.ml - p.mr, ch = p.h - p.mt - p.mb;
    const G = p.ml + p.mr + 24;
    root.innerHTML = `<style>${PREVIEW_CSS}${scopeBody(j.css, '.cols')}.cols{column-width:${cw}px;column-gap:${G}px;column-fill:auto;height:${ch}px;width:${cw}px;position:relative;z-index:1}</style><div class="sizer"><div class="strip"><div class="flowwrap" style="margin:${p.mt}px ${p.mr}px ${p.mb}px ${p.ml}px"><div class="bgs"></div><div class="cols doc">${j.firstHeader ? `<div class="ol-fphdr" style="margin-top:${-Math.max(0, p.mt - (p.hd || 0))}px;min-height:${Math.max(0, p.mt - (p.hd || 0))}px">${j.firstHeader}</div>` : ''}${j.body.replace(/<div class="ol-pagebreak"[^>]*><\/div>/g, '<div style="break-after:column"></div>')}</div></div></div></div>`;
    const cols = root.querySelector('.cols');
    await Promise.all(Array.from(cols.querySelectorAll('img')).map((i) => (i.complete ? null : new Promise((r) => { i.onload = i.onerror = r; }))));
    try { if (document.fonts) await document.fonts.ready; } catch (e) {}
    await OL.nextFrame();
    // 쪽 수는 내용이 실제로 끝나는 단으로 셈(scrollWidth만 쓰면 반올림·넘침에 따라 마지막 쪽 배경이 빠질 수 있음)
    const c0 = cols.getBoundingClientRect();
    let last = 0;
    for (let el = cols.lastElementChild; el; el = el.previousElementSibling) {
      for (const r of el.getClientRects()) if (r.width > 0 || r.height > 0) last = Math.max(last, Math.floor((r.left - c0.left + 1) / (cw + G)));
      if (last) break;
    }
    const n = Math.max(1, Math.round((cols.scrollWidth + G) / (cw + G)), last + 1);
    const bgs = root.querySelector('.bgs');
    const pn = j.pageNum;
    let bg = '';
    for (let i = 0; i < n; i++) {
      const left = i * (cw + G) - p.ml;
      bg += `<div class="page" style="position:absolute;left:${left}px;top:${-p.mt}px;width:${p.w}px;height:${p.h}px;z-index:0">`;
      const fp = j.firstOnly && i === 0;
      const hdrT = fp ? '' : j.header, ftrT = fp ? j.footerFirst : j.footer;
      if (hdrT) bg += `<div class="hdr" style="left:${p.ml}px;right:${p.mr}px;top:${Math.max(6, p.mt / 2 - 8)}px;text-align:center">${OL.esc(hdrT.replace(/\s*\n\s*/g, ' '))}</div>`;
      if (ftrT) bg += `<div class="ftr" style="left:${p.ml}px;right:${p.mr}px;bottom:${Math.max(6, p.mb / 2 - 8)}px">${OL.esc(ftrT.replace(/\s*\n\s*/g, ' '))}</div>`;
      const pnHere = pn && (!j.firstOnly || !pn.where || !pn.where.length || pn.where.includes(fp ? 'first' : 'default'));
      if (pnHere) { const t = pn.fmt === '-n-' ? `- ${i + 1} -` : pn.fmt === 'n/N' ? `${i + 1} / ${n}` : String(i + 1); bg += `<div class="pnum" style="${pn.pos === 'top' ? 'top' : 'bottom'}:${Math.max(6, (pn.pos === 'top' ? p.mt : p.mb) / 2 - 8)}px;left:${p.ml}px;right:${p.mr}px;text-align:${pn.align}">${t}</div>`; }
      bg += '</div>';
    }
    bgs.innerHTML = bg;
    const wrap = root.querySelector('.flowwrap');
    wrap.style.width = n * (cw + G) - G + 'px';
    wrap.style.height = ch + 'px';
    return n;
  }

  async function printHTML(html, toPDF, name) {
    if (desk) {
      if (toPDF) {
        const bytes = await desk.printToPDF(html);
        const r = await OL.fileio.saveAs(new Blob([bytes], { type: 'application/pdf' }), name + '.pdf', 'pdf', 'PDF 문서');
        if (r) OL.toast(`'${r.name}'(으)로 저장했습니다.`, 'ok');
      } else await desk.print(html);
      return;
    }
    if (OL.inArtifact) {
      // 미리보기 창(아티팩트)은 인쇄 창을 열 수 없음 → 인쇄용 HTML 파일로 저장
      const ok = await OL.download(new Blob([html], { type: 'text/html' }), name + '_인쇄용.html');
      if (ok) OL.toast('이 화면에서는 인쇄 창을 열 수 없어 인쇄용 파일(.html)로 저장했습니다. 파일을 브라우저로 열고 Ctrl+P를 눌러 인쇄하거나 PDF로 저장하세요.', { type: 'ok', ms: 9000 });
      return;
    }
    const ifr = h('iframe', { style: { position: 'fixed', right: '0', bottom: '0', width: '1px', height: '1px', border: '0', opacity: '0' }, title: 'print' });
    document.body.appendChild(ifr);
    await new Promise((res) => { ifr.onload = res; ifr.srcdoc = html; });
    const d = ifr.contentDocument;
    await Promise.all(Array.from(d.images).map((i) => (i.complete ? null : new Promise((r) => { i.onload = i.onerror = r; }))));
    try { if (d.fonts) await d.fonts.ready; } catch (e) {}
    await OL.sleep(120);
    if (toPDF) OL.toast("인쇄 창의 '대상'을 'PDF로 저장'으로 선택한 뒤 저장하세요.", { ms: 7000 });
    try { ifr.contentWindow.focus(); ifr.contentWindow.print(); }
    catch (e) {
      OL.toast('이 화면에서는 인쇄 창을 열 수 없습니다. 인쇄용 HTML 파일을 내려받습니다.', 'warn');
      OL.download(new Blob([html], { type: 'text/html' }), name + '_인쇄용.html');
    }
    setTimeout(() => ifr.remove(), 1000);
  }

  async function preview(tab, mode) {
    const ed = tab.editor;
    if (ed.endEdit) ed.endEdit();
    if (ed.editing && ed.commitEdit) ed.commitEdit();
    const job = ed.printJob();
    const o = { orient: 'portrait', fit: 'width', grid: false, selection: false, paper: 'A4', layout: 'slide', hidden: false };
    if (job.kind === 'excel') { const s = ed.sel; if (s.r1 !== s.r2 || s.c1 !== s.c2) o.selection = false; }
    const side = h('div', { class: 'pp-side' });
    const host = h('div', { class: 'pp-view' });
    const root = host.attachShadow({ mode: 'open' });
    const info = h('div', { class: 'pp-info' });
    const zoomSel = h('select', { class: 'input' }, ['맞춤', '50%', '75%', '100%'].map((x) => h('option', { value: x, text: x })));
    const ctl = (label, el) => side.appendChild(h('label', { class: 'field' }, h('span', { text: label }), el));
    const sel = (opts, val, key) => { const s = h('select', { class: 'input' }, opts.map(([v, l]) => h('option', { value: v, text: l, selected: v === val }))); s.addEventListener('change', () => { o[key] = s.value; build(); }); return s; };
    const chk = (label, key) => { const c = h('input', { type: 'checkbox', checked: !!o[key] }); c.addEventListener('change', () => { o[key] = c.checked; build(); }); side.appendChild(h('label', { class: 'check' }, c, h('span', { text: label }))); };
    side.appendChild(h('div', { class: 'pp-title', text: job.title }));
    if (job.kind === 'excel') {
      ctl('용지', sel([['A4', 'A4'], ['A3', 'A3'], ['B5', 'B5'], ['Letter', 'Letter']], o.paper, 'paper'));
      ctl('방향', sel([['portrait', '세로'], ['landscape', '가로']], o.orient, 'orient'));
      ctl('배율', sel([['width', '모든 열을 한 페이지에 맞춤'], ['page', '시트를 한 페이지에 맞춤'], ['none', '실제 크기']], o.fit, 'fit'));
      chk('눈금선 인쇄', 'grid');
      chk('선택 영역만 인쇄', 'selection');
      side.appendChild(h('div', { class: 'hint', text: '틀 고정한 머리글 행은 페이지마다 반복됩니다.' }));
    } else if (job.kind === 'slides') {
      ctl('인쇄 모양', sel([['slide', '전체 페이지 슬라이드'], ['handout2', '유인물 (2슬라이드)'], ['handout4', '유인물 (4슬라이드)'], ['handout6', '유인물 (6슬라이드)'], ['notes', '슬라이드 노트']], o.layout, 'layout'));
      chk('숨긴 슬라이드 포함', 'hidden');
    } else {
      side.appendChild(h('div', { class: 'hint', text: '용지 크기·여백·방향은 [레이아웃] 탭의 [페이지 설정]에서 바꿀 수 있습니다. 미리보기는 페이지를 옆으로 넘겨 봅니다.' }));
    }
    ctl('미리보기 크기', zoomSel);
    side.appendChild(info);
    let doc = null;
    const applyZoom = () => {
      const v = zoomSel.value;
      const inner = root.querySelector('.pages, .strip');
      if (!inner) return;
      let z = 1;
      if (v === '맞춤') { const pw = doc.paper.w * MM, ph = doc.paper.h * MM; z = doc.kind === 'flow' ? Math.min(1, (host.clientHeight - 40) / ph) : Math.min(1, (host.clientWidth - 40) / pw); }
      else z = parseInt(v, 10) / 100;
      if (doc.kind === 'flow') {
        // 흐름 문서는 확대·축소로 다시 조판되면(글자 폭·줄 높이 반올림) 단이 늘어 셈한 쪽 수와 어긋남
        // → 조판은 100% 그대로 두고 그림만 줄여 보여 줌
        const sizer = root.querySelector('.sizer');
        inner.style.transformOrigin = '0 0';
        inner.style.transform = z === 1 ? '' : `scale(${z})`;
        if (sizer) { sizer.style.width = inner.offsetWidth * z + 'px'; sizer.style.height = inner.offsetHeight * z + 'px'; }
      } else inner.style.zoom = z;
    };
    zoomSel.addEventListener('change', applyZoom);
    const build = async () => {
      info.textContent = '만드는 중…';
      try {
        doc = docFor(job, o);
        const n = doc.kind === 'flow' ? await renderFlow(doc, root) : renderPages(doc, root);
        info.textContent = `총 ${n}쪽` + (doc.kind === 'flow' ? ' (예상)' : '');
        applyZoom();
      } catch (e) { console.error(e); info.textContent = '미리보기를 만들 수 없습니다: ' + e.message; }
    };
    host.addEventListener('wheel', (e) => { if (doc && doc.kind === 'flow' && !e.shiftKey && Math.abs(e.deltaY) > Math.abs(e.deltaX)) { host.scrollLeft += e.deltaY; e.preventDefault(); } }, { passive: false });
    const body = h('div', { class: 'pp' }, side, host);
    const pdfFirst = mode === 'pdf';
    const v = await OL.modal({
      title: pdfFirst ? 'PDF로 저장' : '인쇄 미리보기', cls: 'print-modal', body, width: '92vw', noEnter: false,
      onOpen: () => build(),
      buttons: [{ label: '닫기', value: null }, { label: '인쇄', value: 'print', primary: !pdfFirst }, { label: 'PDF로 저장', value: 'pdf', primary: pdfFirst }],
    });
    if (!v || !doc) return;
    try { await printHTML(doc.html, v === 'pdf', job.title); }
    catch (e) { console.error(e); OL.toast('인쇄하지 못했습니다: ' + e.message, 'error'); }
  }

  OL.print = { preview, printHTML };
})();
