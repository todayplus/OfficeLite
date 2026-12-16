/* 오피스 라이트 — 문서 비교 */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;

  function blocksOf(html) {
    const doc = new DOMParser().parseFromString('<div>' + html + '</div>', 'text/html');
    const out = [];
    const walk = (el) => {
      for (const c of Array.from(el.children)) {
        const t = c.tagName;
        if (t === 'TABLE') { Array.from(c.rows).forEach((tr) => { const txt = Array.from(tr.cells).map((td) => td.textContent.replace(/\s+/g, ' ').trim()).join(' | '); if (txt.replace(/[|\s]/g, '')) out.push({ tag: 'tr', text: txt }); }); }
        else if (t === 'UL' || t === 'OL') { Array.from(c.children).forEach((li) => { const sub = Array.from(li.children).filter((x) => /^(UL|OL)$/.test(x.tagName)); const clone = li.cloneNode(true); clone.querySelectorAll('ul,ol').forEach((x) => x.remove()); const txt = clone.textContent.replace(/\s+/g, ' ').trim(); if (txt) out.push({ tag: 'li', text: txt }); sub.forEach((s) => walk({ children: [s] })); }); }
        else if (/^(P|H[1-6]|BLOCKQUOTE|LI|PRE)$/.test(t)) { const txt = c.textContent.replace(/ /g, ' ').replace(/[ \t]+/g, ' ').trim(); if (txt) out.push({ tag: t.toLowerCase(), text: txt }); }
        else if (c.children && c.children.length) walk(c);
        else { const txt = (c.textContent || '').trim(); if (txt) out.push({ tag: 'p', text: txt }); }
      }
    };
    walk(doc.body.firstChild);
    return out;
  }
  function similarity(a, b) {
    if (!a.length && !b.length) return 1;
    const parts = Diff.diffChars(a, b);
    let same = 0;
    parts.forEach((p) => { if (!p.added && !p.removed) same += p.value.length; });
    return (2 * same) / (a.length + b.length);
  }
  function diffBlocks(A, B) {
    const parts = Diff.diffArrays(A.map((x) => x.text), B.map((x) => x.text));
    const rows = [];
    let ia = 0, ib = 0;
    for (let k = 0; k < parts.length; k++) {
      const p = parts[k];
      if (!p.added && !p.removed) { p.value.forEach(() => { rows.push({ type: 'same', a: A[ia], b: B[ib] }); ia++; ib++; }); continue; }
      if (p.removed && parts[k + 1] && parts[k + 1].added) {
        const rem = p.value.map(() => A[ia++]), add = parts[k + 1].value.map(() => B[ib++]);
        k++;
        const n = Math.max(rem.length, add.length);
        for (let i = 0; i < n; i++) {
          const a = rem[i], b = add[i];
          if (a && b && similarity(a.text, b.text) > 0.35) rows.push({ type: 'mod', a, b });
          else { if (a) rows.push({ type: 'del', a }); if (b) rows.push({ type: 'ins', b }); }
        }
        continue;
      }
      if (p.removed) p.value.forEach(() => rows.push({ type: 'del', a: A[ia++] }));
      else p.value.forEach(() => rows.push({ type: 'ins', b: B[ib++] }));
    }
    return rows;
  }
  function wordDiff(a, b) { return Diff.diffWordsWithSpace(a, b); }

  class CompareView {
    constructor(tab, data) {
      this.type = 'compare';
      this.tab = tab;
      this.data = data;
      this.mode = 'unified';
      this.idx = -1;
      this.zoom = 1;
      this.el = h('div', { class: 'doc-view compare-view' });
      this.head = h('div', { class: 'cmp-head' });
      this.body = h('div', { class: 'cmp-body' });
      this.el.append(this.head, this.body);
      this.render();
    }
    stats() {
      let ins = 0, del = 0, mod = 0;
      this.data.rows.forEach((r) => { if (r.type === 'ins') ins++; else if (r.type === 'del') del++; else if (r.type === 'mod') mod++; });
      return { ins, del, mod, total: ins + del + mod };
    }
    unifiedHTML(forDoc) {
      const tagOf = (x) => (/^h[1-6]$/.test(x.tag) ? x.tag : 'p');
      return this.data.rows.map((r, i) => {
        const id = r.type === 'same' ? '' : ` data-ch="${i}"`;
        if (r.type === 'same') return `<${tagOf(r.a)}>${OL.esc(r.a.text)}</${tagOf(r.a)}>`;
        if (r.type === 'del') return `<${tagOf(r.a)}${id}><del>${OL.esc(r.a.text)}</del></${tagOf(r.a)}>`;
        if (r.type === 'ins') return `<${tagOf(r.b)}${id}><ins>${OL.esc(r.b.text)}</ins></${tagOf(r.b)}>`;
        const parts = wordDiff(r.a.text, r.b.text);
        return `<${tagOf(r.b)}${id}>` + parts.map((p) => (p.added ? `<ins>${OL.esc(p.value)}</ins>` : p.removed ? `<del>${OL.esc(p.value)}</del>` : OL.esc(p.value))).join('') + `</${tagOf(r.b)}>`;
      }).join('');
    }
    sideHTML() {
      let html = `<table class="cmp-side"><colgroup><col style="width:50%"><col style="width:50%"></colgroup><thead><tr><th>${OL.esc(this.data.nameA)} (원본)</th><th>${OL.esc(this.data.nameB)} (수정본)</th></tr></thead><tbody>`;
      this.data.rows.forEach((r, i) => {
        let a = '', b = '';
        if (r.type === 'same') { a = OL.esc(r.a.text); b = OL.esc(r.b.text); }
        else if (r.type === 'del') { a = `<del>${OL.esc(r.a.text)}</del>`; }
        else if (r.type === 'ins') { b = `<ins>${OL.esc(r.b.text)}</ins>`; }
        else { const parts = wordDiff(r.a.text, r.b.text); a = parts.filter((p) => !p.added).map((p) => (p.removed ? `<del>${OL.esc(p.value)}</del>` : OL.esc(p.value))).join(''); b = parts.filter((p) => !p.removed).map((p) => (p.added ? `<ins>${OL.esc(p.value)}</ins>` : OL.esc(p.value))).join(''); }
        html += `<tr class="${r.type}"${r.type === 'same' ? '' : ` data-ch="${i}"`}><td>${a}</td><td>${b}</td></tr>`;
      });
      return html + '</tbody></table>';
    }
    render() {
      const s = this.stats();
      this.head.innerHTML = '';
      this.head.append(
        h('div', { class: 'cmp-title' }, h('b', { text: '문서 비교' }), h('span', { text: ` ${this.data.nameA} → ${this.data.nameB}` })),
        h('div', { class: 'cmp-stats' }, h('span', { class: 'c-ins', text: `추가 ${s.ins}` }), h('span', { class: 'c-del', text: `삭제 ${s.del}` }), h('span', { class: 'c-mod', text: `수정 ${s.mod}` })));
      this.body.innerHTML = '';
      const page = h('div', { class: 'cmp-page ol-doc' + (this.mode === 'side' ? ' side' : '') });
      page.innerHTML = s.total === 0 ? '<p class="cmp-same">두 문서의 내용(텍스트)이 같습니다.</p>' : this.mode === 'side' ? this.sideHTML() : this.unifiedHTML();
      page.style.zoom = this.zoom;
      this.body.appendChild(page);
    }
    jump(d) {
      const chs = OL.$$('[data-ch]', this.body);
      if (!chs.length) return;
      this.idx = (this.idx + d + chs.length) % chs.length;
      chs.forEach((c) => c.classList.remove('cur'));
      chs[this.idx].classList.add('cur');
      chs[this.idx].scrollIntoView({ block: 'center', behavior: 'smooth' });
      OL.emit('status');
    }
    async trackedBlob() {
      await OL.need('word');
      const D = window.docx, H = window.docxHtml;
      const html = this.unifiedHTML();
      const author = OL.settings.get('author', '') || '문서 비교';
      const children = H.htmlToContent(html, { trackChanges: { author } });
      const f = '맑은 고딕';
      const doc = new D.Document({ creator: author, title: '비교 결과', styles: { default: { document: { run: { font: { ascii: f, eastAsia: f, hAnsi: f, cs: f }, size: 20 }, paragraph: { spacing: { after: 120, line: 307, lineRule: D.LineRuleType ? D.LineRuleType.AUTO : 'auto' } } } } }, sections: [{ children: Array.from(children) }] });
      return D.Packer.toBlob(doc);
    }
    async saveTracked() {
      try {
        const blob = await this.trackedBlob();
        const r = await OL.fileio.saveAs(blob, `비교결과_${OL.baseName(this.data.nameB)}.docx`, 'docx', 'Word 문서');
        if (r) OL.toast("변경 내용 추적 문서로 저장했습니다. Word의 [검토] 탭에서 하나씩 적용/거부할 수 있습니다.", { type: 'ok', ms: 5000 });
        return !!r;
      } catch (e) { OL.toast('저장하지 못했습니다: ' + e.message, 'error'); return false; }
    }
    async openAsDoc() {
      const tab = await OL.app.newDoc('word');
      tab.editor.body.innerHTML = this.unifiedHTML().replace(/<ins>/g, '<span style="color:#1a7f37;text-decoration:underline">').replace(/<\/ins>/g, '</span>').replace(/<del>/g, '<span style="color:#c62828;text-decoration:line-through">').replace(/<\/del>/g, '</span>');
      tab.editor.resetUndo();
      tab.title = '비교 결과';
      OL.app.setDirty(tab, true);
      OL.app.renderTabs();
    }
    // editor interface
    ribbon() {
      const E = this;
      return { tabs: [{ id: 'home', label: '비교', groups: [
        { label: '보기', items: [{ t: 'big', id: 'unified', icon: 'outline', label: '한 화면 보기', cmd: () => { E.mode = 'unified'; E.render(); OL.emit('ribbon-state'); } }, { t: 'big', id: 'side', icon: 'compare', label: '나란히 보기', cmd: () => { E.mode = 'side'; E.render(); OL.emit('ribbon-state'); } }] },
        { label: '변경 내용', items: [{ t: 'big', icon: 'chevleft', label: '이전 변경', cmd: () => E.jump(-1) }, { t: 'big', icon: 'chevright', label: '다음 변경', cmd: () => E.jump(1) }] },
        { label: '결과', items: [{ t: 'big', icon: 'save', label: '변경 추적 문서로 저장', title: 'Word에서 변경 내용을 적용/거부할 수 있는 .docx', cmd: () => E.saveTracked() }, { t: 'big', icon: 'word', label: '새 문서로 열기', cmd: () => E.openAsDoc() }] },
      ] }] };
    }
    state() { return { unified: this.mode === 'unified', side: this.mode === 'side' }; }
    status() { const s = this.stats(); const chs = OL.$$('[data-ch]', this.body).length; return [`변경 ${s.total}곳`, this.idx >= 0 ? `${this.idx + 1} / ${chs}` : '']; }
    setZoom(z) { this.zoom = OL.clamp(z, 0.3, 3); const p = this.body.firstChild; if (p) p.style.zoom = this.zoom; }
    fitWidth() { this.setZoom(1); }
    focus() {}
    toBlob() { return this.trackedBlob(); }
    printJob() {
      const MM = 96 / 25.4;
      const css = OL.word.docCSS({ font: '맑은 고딕', size: 10, lh: 1.6, after: 6 }, true) + '.doc ins{color:#1a7f37;text-decoration:underline}.doc del{color:#c62828}';
      const body = this.unifiedHTML();
      return { kind: 'flow', title: '비교 결과', css, body, page: { w: 210 * MM, h: 297 * MM, mt: 25 * MM, mb: 25 * MM, ml: 22 * MM, mr: 22 * MM }, header: `문서 비교: ${this.data.nameA} → ${this.data.nameB}`, footer: '', pageNum: { pos: 'bottom', align: 'center', fmt: 'n/N' }, html: `<!DOCTYPE html><html><head><meta charset="utf-8"><title>비교 결과</title><style>@page{size:A4;margin:25mm 22mm;@bottom-center{content:counter(page) " / " counter(pages);font-size:9pt}}${css}</style></head><body><div class="doc">${body}</div></body></html>` };
    }
    get finder() {
      const self = this;
      return {
        selectedText: () => getSelection().toString(),
        search(q, o) {
          const re = OL.ui.findRegex(q, o);
          const ranges = [];
          const w = document.createTreeWalker(self.body, NodeFilter.SHOW_TEXT);
          while (w.nextNode()) { const n = w.currentNode; re.lastIndex = 0; let m; while ((m = re.exec(n.nodeValue))) { const r = document.createRange(); r.setStart(n, m.index); r.setEnd(n, m.index + m[0].length); ranges.push(r); if (!m[0].length) re.lastIndex++; } }
          self._r = ranges;
          if (window.CSS && CSS.highlights) CSS.highlights.set('ol-find', new Highlight(...ranges));
          return ranges.length;
        },
        go(i) { const r = self._r[i]; if (!r) return; if (window.CSS && CSS.highlights) CSS.highlights.set('ol-find-cur', new Highlight(r)); r.startContainer.parentElement.scrollIntoView({ block: 'center' }); },
        replace() { OL.toast('비교 결과는 바꾸기를 할 수 없습니다.'); return 0; },
        replaceAll() { OL.toast('비교 결과는 바꾸기를 할 수 없습니다.'); return 0; },
        clear() { if (window.CSS && CSS.highlights) { CSS.highlights.delete('ol-find'); CSS.highlights.delete('ol-find-cur'); } },
        focus() {},
      };
    }
    destroy() {}
  }

  async function htmlOfFile(f) {
    const tmp = new OL.WordEditor(null);
    await tmp.load(f.data, f.name);
    const html = tmp.body.innerHTML;
    tmp.destroy();
    return html;
  }

  async function start(wordEditor) {
    await OL.need('diff');
    const body = h('div', { class: 'form' });
    const curName = wordEditor ? (wordEditor.tab.fileName || wordEditor.tab.title) : null;
    let fileA = null, fileB = null;
    const labA = h('span', { class: 'cmp-file', text: curName ? `현재 문서: ${curName}` : '선택 안 함' });
    const labB = h('span', { class: 'cmp-file', text: '선택 안 함' });
    const pick = async (which) => {
      const files = await OL.fileio.pickOpen({ types: ['word'], multiple: false });
      if (!files.length) return;
      if (which === 'A') { fileA = files[0]; labA.textContent = fileA.name; } else { fileB = files[0]; labB.textContent = fileB.name; }
    };
    body.append(
      h('div', { class: 'hint', text: '두 문서의 문단을 비교해 추가·삭제·수정된 곳을 색으로 표시합니다. 결과는 Word에서 하나씩 적용/거부할 수 있는 "변경 내용 추적" 문서로도 저장할 수 있습니다.' }),
      h('div', { class: 'field' }, h('span', { text: '원본 (이전 문서)' }), h('div', { class: 'cmp-pick' }, labA, h('button', { class: 'btn sm', text: '파일 선택…', onclick: () => pick('A') }))),
      h('div', { class: 'field' }, h('span', { text: '수정본 (새 문서)' }), h('div', { class: 'cmp-pick' }, labB, h('button', { class: 'btn sm', text: '파일 선택…', onclick: () => pick('B') }))),
    );
    const swap = h('label', { class: 'check' }, h('input', { type: 'checkbox' }), h('span', { text: '원본과 수정본 바꾸기' }));
    body.appendChild(swap);
    const ok = await OL.modal({ title: '문서 비교', body, width: 520, buttons: [{ label: '취소', value: false }, { label: '비교', value: true, primary: true, validate: () => { if (!(fileA || wordEditor) || !fileB) { OL.toast('비교할 두 문서를 고르세요.', 'warn'); return false; } return true; } }] });
    if (!ok) return;
    const done = OL.app.busy('비교하는 중…');
    try {
      let htmlA, nameA;
      if (fileA) { htmlA = await htmlOfFile(fileA); nameA = fileA.name; } else { htmlA = wordEditor.body.innerHTML; nameA = curName; }
      let htmlB = await htmlOfFile(fileB), nameB = fileB.name;
      if (swap.querySelector('input').checked) { [htmlA, htmlB] = [htmlB, htmlA]; [nameA, nameB] = [nameB, nameA]; }
      const rows = diffBlocks(blocksOf(htmlA), blocksOf(htmlB));
      const tab = { id: OL.uid('t'), type: 'compare', title: '비교: ' + OL.baseName(nameB), ref: null, dirty: false };
      tab.editor = new CompareView(tab, { rows, nameA, nameB });
      tab.editor.el.hidden = true;
      OL.app.addTab(tab);
      OL.app.activate(tab.id);
      const s = tab.editor.stats();
      OL.toast(s.total ? `달라진 곳 ${s.total}곳 (추가 ${s.ins} · 삭제 ${s.del} · 수정 ${s.mod})` : '두 문서의 내용이 같습니다.', 'ok');
    } catch (e) { console.error(e); OL.toast('비교하지 못했습니다: ' + e.message, 'error'); }
    finally { done(); }
  }
  OL.compare = { start, blocksOf, diffBlocks };
})();
