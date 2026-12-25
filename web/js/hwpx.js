/* 오피스 라이트 — 한글 문서(.hwpx, OWPML) 읽기·쓰기
 *  읽기: header.xml(글꼴·글자·문단·테두리·번호) + section*.xml → 문서 편집기 HTML
 *  쓰기: 문서 편집기 HTML → header.xml·section0.xml, 한컴 기본 패키지(hwpx-tpl.js)에 담아 zip
 *  단위: HWPUNIT = 1/7200 inch → CSS px × 75, pt × 100 */
(function () {
  'use strict';
  const OL = window.OL;
  const HU = 75;
  const LANGS = ['hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user'];
  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const kids = (el, name) => (el ? Array.prototype.filter.call(el.children, (c) => !name || c.localName === name) : []);
  const kid = (el, name) => { if (el) for (const c of el.children) if (c.localName === name) return c; return null; };
  const all = (el, name) => (el ? Array.from(el.getElementsByTagNameNS('*', name)) : []);
  const num = (v, d = 0) => { const x = parseFloat(v); return isFinite(x) ? x : d; };
  const r2 = (x) => Math.round(x * 100) / 100;
  const pt = (hu) => r2(num(hu) / 100);
  const px = (hu) => r2(num(hu) / HU);
  const at = (el, a, d) => { const v = el && el.getAttribute(a); return v == null ? d : v; };
  const hex = (c) => {
    if (!c) return null;
    let m = /^#([0-9a-f]{6})$/i.exec(c);
    if (m) return '#' + m[1].toLowerCase();
    m = /^#[0-9a-f]{2}([0-9a-f]{6})$/i.exec(c); // #AARRGGBB
    return m ? '#' + m[1].toLowerCase() : null;
  };
  const q = (f) => `'${String(f).replace(/'/g, '')}'`;
  const KO_FONT = /[가-힣]|^(Malgun|Batang|BatangChe|Gulim|GulimChe|Dotum|DotumChe|Gungsuh|Nanum|Noto (Sans|Serif) (KR|CJK)|HY|HCR|Hancom|Spoqa|Pretendard|Apple ?SD|Source Han)/i;

  /* ===================================================== 읽기 ===================================================== */

  const NUM_FMT = {
    DIGIT: (n) => String(n),
    CIRCLED_DIGIT: (n) => (n >= 1 && n <= 20 ? String.fromCharCode(0x2460 + n - 1) : `(${n})`),
    ROMAN_CAPITAL: (n) => roman(n),
    ROMAN_SMALL: (n) => roman(n).toLowerCase(),
    LATIN_CAPITAL: (n) => alpha(n),
    LATIN_SMALL: (n) => alpha(n).toLowerCase(),
    CIRCLED_LATIN_CAPITAL: (n) => (n >= 1 && n <= 26 ? String.fromCharCode(0x24b6 + n - 1) : alpha(n)),
    CIRCLED_LATIN_SMALL: (n) => (n >= 1 && n <= 26 ? String.fromCharCode(0x24d0 + n - 1) : alpha(n).toLowerCase()),
    HANGUL_SYLLABLE: (n) => cyc('가나다라마바사아자차카타파하', n),
    CIRCLED_HANGUL_SYLLABLE: (n) => (n >= 1 && n <= 14 ? String.fromCharCode(0x326e + n - 1) : cyc('가나다라마바사아자차카타파하', n)),
    HANGUL_JAMO: (n) => cyc('ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ', n),
    CIRCLED_HANGUL_JAMO: (n) => (n >= 1 && n <= 14 ? String.fromCharCode(0x3260 + n - 1) : cyc('ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ', n)),
    HANGUL_PHONETIC: (n) => cyc('일이삼사오육칠팔구십', n),
    IDEOGRAPH: (n) => cyc('一二三四五六七八九十', n),
    CIRCLED_IDEOGRAPH: (n) => (n >= 1 && n <= 10 ? String.fromCharCode(0x3280 + n - 1) : cyc('一二三四五六七八九十', n)),
  };
  function roman(n) { const v = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1], s = ['M', 'CM', 'D', 'CD', 'C', 'XC', 'L', 'XL', 'X', 'IX', 'V', 'IV', 'I']; let o = ''; for (let i = 0; i < v.length; i++) while (n >= v[i]) { o += s[i]; n -= v[i]; } return o || String(n); }
  function alpha(n) { let o = ''; while (n > 0) { n--; o = String.fromCharCode(65 + (n % 26)) + o; n = Math.floor(n / 26); } return o; }
  function cyc(chars, n) { return n >= 1 ? chars[(n - 1) % chars.length] : String(n); }

  const BORDER_CSS = { NONE: 'none', SOLID: 'solid', DASH: 'dashed', LONG_DASH: 'dashed', DASH_DOT: 'dashed', DASH_DOT_DOT: 'dashed', DOT: 'dotted', CIRCLE: 'dotted', DOUBLE_SLIM: 'double', SLIM_THICK: 'double', THICK_SLIM: 'double', SLIM_THICK_SLIM: 'double' };
  const mmOf = (w) => num(String(w || '').replace(/mm/i, ''), 0.12);

  function parseHeader(doc) {
    const H = { fonts: {}, char: new Map(), para: new Map(), bf: new Map(), style: new Map(), numbering: new Map(), bullet: new Map() };
    for (const ff of all(doc, 'fontface')) {
      const m = (H.fonts[(at(ff, 'lang', '') || '').toLowerCase()] = {});
      for (const f of kids(ff, 'font')) m[at(f, 'id')] = at(f, 'face', '');
    }
    for (const b of all(doc, 'borderFill')) {
      const side = (name) => { const e = kid(b, name); return { type: at(e, 'type', 'NONE'), mm: mmOf(at(e, 'width')), color: hex(at(e, 'color')) || '#000000' }; };
      const wb = all(b, 'winBrush')[0];
      let bg = wb ? hex(at(wb, 'faceColor')) : null;
      if (!bg) { const g = all(b, 'gradation')[0]; const c = g && all(g, 'color')[0]; if (c) bg = hex(at(c, 'value')); }
      H.bf.set(at(b, 'id'), { left: side('leftBorder'), right: side('rightBorder'), top: side('topBorder'), bottom: side('bottomBorder'), bg });
    }
    for (const c of all(doc, 'charPr')) {
      const fr = kid(c, 'fontRef'), u = kid(c, 'underline'), s = kid(c, 'strikeout'), sp = kid(c, 'spacing');
      const face = (lang) => { const m = H.fonts[lang] || {}; return m[at(fr, lang, '0')] || m['0'] || ''; };
      const ut = at(u, 'type', 'NONE');
      const sup = kid(c, 'supscript'), sub = kid(c, 'subscript');
      H.char.set(at(c, 'id'), {
        size: num(at(c, 'height'), 1000) / 100,
        color: hex(at(c, 'textColor')) || '#000000',
        shade: ((v) => (v && v !== '#ffffff' ? v : null))(hex(at(c, 'shadeColor'))),
        bold: !!kid(c, 'bold'), italic: !!kid(c, 'italic'),
        under: ut === 'BOTTOM', over: ut === 'TOP',
        strike: ut === 'CENTER' || (!!s && !/^(NONE|3D)$/i.test(at(s, 'shape', 'NONE'))),
        sup: !!sup && at(sup, 'type', '') !== 'NONE', sub: !!sub && at(sub, 'type', '') !== 'NONE',
        hangul: face('hangul'), latin: face('latin'),
        spacing: num(at(sp, 'hangul'), 0),
      });
    }
    for (const p of all(doc, 'paraPr')) {
      const sw = kid(p, 'switch'), cs = sw && kid(sw, 'case'), df = sw && kid(sw, 'default');
      let src = p, k = 1;
      if (cs) src = cs; else if (df) { src = df; k = 0.5; } // 기본(default) 갈래는 두 배 단위로 적힘
      const mg = kid(src, 'margin'), ls = kid(src, 'lineSpacing'), al = kid(p, 'align'), hd = kid(p, 'heading'), br = kid(p, 'breakSetting'), bd = kid(p, 'border');
      const mv = (name) => { if (!mg) return 0; const e = kid(mg, name); return (e ? num(at(e, 'value')) : num(at(mg, name === 'intent' ? 'indent' : name))) * k; };
      const lsType = at(ls, 'type', 'PERCENT');
      H.para.set(at(p, 'id'), {
        align: at(al, 'horizontal', at(p, 'align', 'JUSTIFY')),
        indent: mv('intent'), left: mv('left'), right: mv('right'), prev: mv('prev'), next: mv('next'),
        lsType, ls: lsType === 'PERCENT' ? num(at(ls, 'value'), 160) : num(at(ls, 'value'), 0) * k,
        head: hd ? { type: at(hd, 'type', 'NONE'), id: at(hd, 'idRef', '0'), level: num(at(hd, 'level'), 0) } : null,
        pageBreakBefore: at(br, 'pageBreakBefore', '0') === '1',
        bf: at(bd, 'borderFillIDRef', null),
      });
    }
    for (const s of all(doc, 'style')) H.style.set(at(s, 'id'), { name: at(s, 'name', ''), type: at(s, 'type', 'PARA'), para: at(s, 'paraPrIDRef', '0'), char: at(s, 'charPrIDRef', '0') });
    for (const nb of all(doc, 'numbering')) {
      const lv = {};
      for (const ph of kids(nb, 'paraHead')) lv[num(at(ph, 'level'), 1)] = { start: num(at(ph, 'start'), 1), fmt: at(ph, 'numFormat', 'DIGIT'), text: ph.textContent || '' };
      H.numbering.set(at(nb, 'id'), lv);
    }
    for (const b of all(doc, 'bullet')) H.bullet.set(at(b, 'id'), at(b, 'char', '•') || '•');
    return H;
  }

  const SHAPES = new Set(['container', 'rect', 'ellipse', 'polygon', 'curve', 'arc', 'line', 'connectLine', 'textart', 'ole', 'chart']);
  const DEF_CP = { size: 10, color: '#000000', shade: null, bold: false, italic: false, under: false, over: false, strike: false, sup: false, sub: false, hangul: '함초롬바탕', latin: '함초롬바탕', spacing: 0 };
  const DEF_PP = { align: 'JUSTIFY', indent: 0, left: 0, right: 0, prev: 0, next: 0, lsType: 'PERCENT', ls: 160, head: null, pageBreakBefore: false, bf: null };
  const IMG_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml', tif: 'image/tiff', tiff: 'image/tiff' };

  class Reader {
    constructor(H, images) {
      this.H = H; this.images = images;
      this.warn = new Set(); this.notes = [];
      this.page = null; this.hide = { header: false, footer: false, pageNum: false };
      this.parts = { header: null, footer: null }; this.pageNum = null; this.autoPN = null;
      this.cnt = {}; this.outline = '1'; this.mark = null; this.blocks = 0;
      const s0 = H.style.get('0');
      this.base = (s0 && H.char.get(s0.char)) || H.char.get('0') || DEF_CP;
      this.basePP = (s0 && H.para.get(s0.para)) || H.para.get('0') || DEF_PP;
      this.defFont = this.base.hangul || this.base.latin || '함초롬바탕';
    }
    famKey(cp) { return (cp.latin || '') + '|' + (cp.hangul || ''); }
    fam(cp) {
      const l = cp.latin || cp.hangul, k = cp.hangul || cp.latin;
      return l && k && l !== k ? `${q(l)},${q(k)}` : q(l || k || this.defFont);
    }
    /* ---- 문단 ---- */
    paras(list, ctx) { return list.map((p) => this.para(p, ctx)).join(''); }
    para(p, ctx) {
      const H = this.H;
      const pp = H.para.get(at(p, 'paraPrIDRef', '0')) || DEF_PP;
      const items = [];
      let pageBreak = !ctx.inner && (at(p, 'pageBreak', '0') === '1' || pp.pageBreakBefore) && this.blocks > 0;
      for (const run of kids(p, 'run')) {
        const cp = H.char.get(at(run, 'charPrIDRef', '0')) || DEF_CP;
        if (!items.cp0) items.cp0 = cp;
        for (const c of run.children) {
          const n = c.localName;
          if (n === 'secPr') this.secPr(c);
          else if (n === 'ctrl') this.ctrl(c, items, cp, ctx);
          else if (n === 't') this.text(c, items, cp);
          else if (n === 'tbl') items.push({ block: this.table(c, pp) });
          else if (n === 'pic') { const r = this.pic(c); items.push(r); if (r.caption) items.push({ block: r.caption }); }
          else if (n === 'equation') { const s = all(c, 'script')[0]; items.push({ text: s ? s.textContent.trim() : '[수식]', cp: Object.assign({}, cp, { italic: true }) }); this.warn.add('수식'); }
          else if (SHAPES.has(n)) this.shape(c, items);
        }
      }
      // 개요·번호·글머리표
      let prefix = '';
      const hd = pp.head;
      if (hd && hd.type !== 'NONE') prefix = this.heading(hd);
      // 글상자·표로 나뉜 문단을 블록으로 조립
      const segs = [];
      let cur = [];
      const flush = (force) => { if (cur.length || force) segs.push({ inline: cur }); cur = []; };
      for (const it of items) { if (it.block != null) { flush(false); segs.push({ block: it.block }); } else cur.push(it); }
      flush(!segs.length || cur.length > 0);
      if (ctx.hf && items.some((i) => i.autoPage)) {
        const txt = items.filter((i) => i.text != null && !i.autoPage).map((i) => i.text).join('');
        if (/^[\s\-–—]*$/.test(txt)) { this.autoPN = { pos: ctx.hf === 'footer' ? 'bottom' : 'top', align: pp.align === 'CENTER' ? 'center' : pp.align === 'RIGHT' ? 'right' : 'left', fmt: /[-–—]/.test(txt) ? '-n-' : 'n' }; return ''; }
      }
      let out = '';
      if (pageBreak) out += '<div class="ol-pagebreak" contenteditable="false"></div>';
      let first = true;
      for (const s of segs) {
        if (s.block != null) { out += s.block; continue; }
        const textItems = s.inline.filter((i) => i.text != null && i.text !== '');
        if (!first && !textItems.length && !s.inline.some((i) => i.html)) continue; // 표 뒤에 남은 빈 조각
        const base = this.dominant(textItems) || items.cp0 || this.base;
        const st = this.paraStyle(pp, base, ctx);
        if (s.inline.some((i) => i.center) && !textItems.length) st.push('text-align:center');
        let inner = (first && prefix ? `<span>${esc(prefix)}</span>` : '') + this.inline(s.inline, base);
        out += `<p${st.length ? ` style="${st.join(';')}"` : ''}>${inner || '<br>'}</p>`;
        first = false;
      }
      if (!ctx.inner) this.blocks++;
      return out;
    }
    dominant(items) {
      const cnt = new Map();
      for (const i of items) { if (i.cp) cnt.set(i.cp, (cnt.get(i.cp) || 0) + i.text.length); }
      let best = null, bn = -1;
      for (const [cp, k] of cnt) if (k > bn) { best = cp; bn = k; }
      return best;
    }
    paraStyle(pp, base, ctx) {
      const st = [];
      const al = pp.align;
      if (al === 'CENTER') st.push('text-align:center');
      else if (al === 'RIGHT') st.push('text-align:right');
      else if (al === 'JUSTIFY' || al === 'DISTRIBUTE' || al === 'DISTRIBUTE_SPACE') st.push('text-align:justify');
      const ml = pp.left + (pp.indent < 0 ? -pp.indent : 0);
      if (Math.abs(ml) >= 10) st.push(`margin-left:${pt(ml)}pt`);
      if (Math.abs(pp.indent) >= 10) st.push(`text-indent:${pt(pp.indent)}pt`);
      if (Math.abs(pp.right) >= 10) st.push(`margin-right:${pt(pp.right)}pt`);
      if (pp.prev >= 10) st.push(`margin-top:${pt(pp.prev)}pt`);
      if (pp.next >= 10) st.push(`margin-bottom:${pt(pp.next)}pt`);
      if (pp.lsType === 'PERCENT') { const v = r2(pp.ls / 100); if (ctx.inner || Math.abs(v - this.basePP.ls / 100) > 0.005) st.push('line-height:' + v); }
      else if (pp.lsType === 'FIXED' || pp.lsType === 'AT_LEAST') { if (pp.ls > 0) st.push(`line-height:${pt(pp.ls)}pt`); }
      if (this.famKey(base) !== this.famKey(this.base)) st.push('font-family:' + this.fam(base));
      if (base.size !== this.base.size) st.push(`font-size:${base.size}pt`);
      const bf = pp.bf && this.H.bf.get(pp.bf);
      if (bf && bf !== this.H.bf.get('2')) {
        const b = this.borders(bf);
        if (b.some((x) => !/:none$/.test(x))) st.push(...b.filter((x) => !/:none$/.test(x)), 'padding:2pt 0');
        if (bf.bg && bf.bg !== '#ffffff') st.push('background-color:' + bf.bg);
      }
      return st;
    }
    borders(bf) {
      return ['top', 'right', 'bottom', 'left'].map((s) => {
        const b = bf[s];
        const css = BORDER_CSS[b.type] || (b.type === 'NONE' ? 'none' : 'solid');
        if (css === 'none') return `border-${s}:none`;
        let w = r2(b.mm * 96 / 25.4);
        if (css === 'double') w = Math.max(3, w);
        return `border-${s}:${w}px ${css} ${b.color}`;
      });
    }
    runStyle(cp, base) {
      const st = [];
      if (this.famKey(cp) !== this.famKey(base)) st.push('font-family:' + this.fam(cp));
      if (cp.size !== base.size) st.push(`font-size:${cp.size}pt`);
      if (cp.bold) st.push('font-weight:bold');
      if (cp.italic) st.push('font-style:italic');
      const td = [];
      if (cp.under) td.push('underline');
      if (cp.over) td.push('overline');
      if (cp.strike) td.push('line-through');
      if (td.length) st.push('text-decoration:' + td.join(' '));
      if (cp.color && cp.color !== '#000000') st.push('color:' + cp.color);
      if (cp.spacing) st.push(`letter-spacing:${r2(cp.spacing / 100)}em`);
      return st;
    }
    inline(items, base) {
      let out = '', buf = '', key = null;
      const flush = () => {
        if (!buf) return;
        const [st, tag] = key ? JSON.parse(key) : [[], ''];
        const html = esc(buf).replace(/\t/g, '<span style="white-space:pre">\t</span>');
        const span = st.length ? `<span style="${st.join(';')}">${html}</span>` : html;
        out += tag ? `<${tag}>${span}</${tag}>` : span;
        buf = '';
      };
      for (const it of items) {
        if (it.html) { flush(); key = null; out += it.html; continue; }
        if (it.text == null || it.text === '') continue;
        const st = this.runStyle(it.cp, base);
        const bg = it.mark || it.cp.shade;
        if (bg) st.push('background-color:' + bg);
        const k = JSON.stringify([st, it.cp.sup ? 'sup' : it.cp.sub ? 'sub' : '']);
        if (k !== key) { flush(); key = k; }
        buf += it.text;
      }
      flush();
      return out;
    }
    text(t, items, cp) {
      for (const node of t.childNodes) {
        if (node.nodeType === 3) { if (node.nodeValue) items.push({ text: node.nodeValue.replace(/[\r\n]+/g, ''), cp, mark: this.mark }); continue; }
        if (node.nodeType !== 1) continue;
        switch (node.localName) {
          case 'tab': items.push({ text: '\t', cp, mark: this.mark }); break;
          case 'lineBreak': items.push({ html: '<br>' }); break;
          case 'nbSpace': items.push({ text: '\u00a0', cp, mark: this.mark }); break;
          case 'fwSpace': items.push({ text: '\u2007', cp, mark: this.mark }); break;
          case 'hyphen': items.push({ text: '-', cp, mark: this.mark }); break;
          case 'markpenBegin': this.mark = hex(at(node, 'color')) || '#ffff00'; break;
          case 'markpenEnd': this.mark = null; break;
          case 'insertBegin': case 'deleteBegin': this.warn.add('변경 내용 추적'); break;
          default: if (node.textContent) items.push({ text: node.textContent, cp, mark: this.mark });
        }
      }
    }
    ctrl(c, items, cp, ctx) {
      for (const x of c.children) {
        const n = x.localName;
        if (n === 'header' || n === 'footer') {
          const type = at(x, 'applyPageType', 'BOTH');
          const cur = this.parts[n];
          if (!cur || type === 'BOTH' || (cur.type !== 'BOTH' && type === 'ODD')) {
            const sl = kid(x, 'subList');
            const ps = kids(sl, 'p');
            this.autoPN = null;
            const html = this.paras(ps, { inner: true, hf: n });
            if (this.autoPN && !this.pageNum) this.pageNum = this.autoPN;
            const other = ps.map((p) => ({ t: all(p, 't').map((t) => t.textContent).join(''), jc: ((a) => (a === 'CENTER' ? 'center' : a === 'RIGHT' ? 'right' : ''))((this.H.para.get(at(p, 'paraPrIDRef', '0')) || DEF_PP).align) })).filter((o) => o.t.trim());
            this.parts[n] = { type, html, other };
          }
        } else if (n === 'pageNum') {
          const pos = at(x, 'pos', 'BOTTOM_CENTER');
          if (pos !== 'NONE') this.pageNum = { pos: /TOP/.test(pos) ? 'top' : 'bottom', align: /LEFT|INSIDE/.test(pos) ? 'left' : /RIGHT|OUTSIDE/.test(pos) ? 'right' : 'center', fmt: /[-–—]/.test(at(x, 'sideChar', '')) ? '-n-' : 'n' };
        } else if (n === 'pageHiding') {
          if (this.blocks === 0 && !ctx.inner) { if (at(x, 'hideHeader') === '1') this.hide.header = true; if (at(x, 'hideFooter') === '1') this.hide.footer = true; if (at(x, 'hidePageNum') === '1') this.hide.pageNum = true; }
        } else if (n === 'footNote' || n === 'endNote') {
          const k = this.notes.length + 1;
          this.notes.push(this.paras(kids(kid(x, 'subList'), 'p'), { inner: true }));
          items.push({ html: `<sup>${k})</sup>` });
          this.warn.add('각주·미주');
        } else if (n === 'fieldBegin') {
          if (at(x, 'type', '') === 'MEMO') this.warn.add('메모');
        } else if (n === 'autoNum') {
          if (at(x, 'numType', 'PAGE') === 'PAGE') items.push({ text: '#', cp, autoPage: true });
        }
      }
    }
    heading(hd) {
      const H = this.H;
      if (hd.type === 'BULLET') return (H.bullet.get(hd.id) || '•') + ' ';
      const id = hd.type === 'OUTLINE' ? this.outline : hd.id;
      const lv = H.numbering.get(id);
      if (!lv) return '';
      const L = hd.level + 1;
      const c = (this.cnt[id] = this.cnt[id] || {});
      c[L] = c[L] ? c[L] + 1 : (lv[L] ? lv[L].start : 1);
      for (let k = L + 1; k <= 10; k++) delete c[k];
      const tpl = lv[L] ? lv[L].text : '';
      if (!tpl) return '';
      const s = tpl.replace(/\^(\d+)/g, (m, k) => { k = +k; const f = NUM_FMT[(lv[k] || {}).fmt] || NUM_FMT.DIGIT; return f(c[k] || (lv[k] ? lv[k].start : 1)); });
      return s ? s + ' ' : '';
    }
    secPr(s) {
      if (this.page) return;
      const pp = kid(s, 'pagePr'), m = kid(pp, 'margin');
      let w = num(at(pp, 'width'), 59528), h = num(at(pp, 'height'), 84186);
      if (at(pp, 'landscape', 'WIDELY') === 'NARROWLY') { const a = Math.max(w, h), b = Math.min(w, h); w = a; h = b; }
      const top = num(at(m, 'top'), 5668), bottom = num(at(m, 'bottom'), 4252), hh = num(at(m, 'header'), 4252), ff = num(at(m, 'footer'), 4252);
      this.page = { w: w / HU, h: h / HU, ml: num(at(m, 'left'), 8504) / HU, mr: num(at(m, 'right'), 8504) / HU, mt: (top + hh) / HU, mb: (bottom + ff) / HU, hd: top / HU, fd: bottom / HU };
      const vis = kid(s, 'visibility');
      if (vis) { this.hide.header = at(vis, 'hideFirstHeader') === '1'; this.hide.footer = at(vis, 'hideFirstFooter') === '1'; this.hide.pageNum = at(vis, 'hideFirstPageNum') === '1'; }
      this.outline = at(s, 'outlineShapeIDRef', '1');
    }
    imgSize(o) {
      const sz = kid(o, 'sz'), cur = kid(o, 'curSz');
      const abs = sz && at(sz, 'widthRelTo', 'ABSOLUTE') === 'ABSOLUTE' && at(sz, 'heightRelTo', 'ABSOLUTE') === 'ABSOLUTE';
      const e = abs ? sz : cur || sz;
      return { w: px(at(e, 'width', 0)), h: px(at(e, 'height', 0)) };
    }
    pic(p) {
      const im = all(p, 'img')[0];
      const id = im && at(im, 'binaryItemIDRef');
      const { w, h } = this.imgSize(p);
      const pos = kid(p, 'pos');
      const center = pos && at(pos, 'treatAsChar', '1') !== '1' && at(pos, 'horzAlign', 'LEFT') === 'CENTER';
      const src = id && this.images.get(id);
      const cap = this.caption(p);
      if (!src) { this.warn.add('일부 그림(WMF·EMF 등)'); return { html: `<span style="display:inline-block;width:${w}px;height:${h}px;border:1px dashed #9aa3af;color:#9aa3af;font-size:9pt;text-align:center;line-height:${h}px">그림</span>`, center, caption: cap.html }; }
      return { html: `<img src="${src}" style="width:${w}px;height:${h}px">`, center, caption: cap.html };
    }
    shape(c, items) {
      this.warn.add('글상자·도형');
      if (c.localName === 'container') {
        for (const k of c.children) {
          if (k.localName === 'pic') { const r = this.pic(k); items.push(r); if (r.caption) items.push({ block: r.caption }); }
          else if (SHAPES.has(k.localName)) this.shape(k, items);
        }
        return;
      }
      const dt = kid(c, 'drawText');
      const html = dt ? this.paras(kids(kid(dt, 'subList'), 'p'), { inner: true }) : '';
      if (html) items.push({ block: html });
    }
    caption(o) {
      const cap = kid(o, 'caption');
      if (!cap) return { html: '', top: false };
      return { html: this.paras(kids(kid(cap, 'subList'), 'p'), { inner: true }), top: /TOP|LEFT/.test(at(cap, 'side', 'BOTTOM')) };
    }
    /* ---- 표 ---- */
    table(tbl, pp) {
      const inM = kid(tbl, 'inMargin');
      const dm = { left: num(at(inM, 'left'), 510), right: num(at(inM, 'right'), 510), top: num(at(inM, 'top'), 141), bottom: num(at(inM, 'bottom'), 141) };
      const cells = [];
      let colCnt = num(at(tbl, 'colCnt'), 0), rowCnt = 0;
      kids(tbl, 'tr').forEach((tr, ri) => {
        for (const tc of kids(tr, 'tc')) {
          const ad = kid(tc, 'cellAddr'), sp = kid(tc, 'cellSpan'), sz = kid(tc, 'cellSz'), cm = kid(tc, 'cellMargin'), sl = kid(tc, 'subList');
          const r = num(at(ad, 'rowAddr'), ri), c = num(at(ad, 'colAddr'), 0);
          const cs = Math.max(1, num(at(sp, 'colSpan'), 1)), rs = Math.max(1, num(at(sp, 'rowSpan'), 1));
          const m = at(tc, 'hasMargin', '0') === '1' && cm ? { left: num(at(cm, 'left')), right: num(at(cm, 'right')), top: num(at(cm, 'top')), bottom: num(at(cm, 'bottom')) } : dm;
          cells.push({ r, c, cs, rs, w: num(at(sz, 'width')), h: num(at(sz, 'height')), m, bf: this.H.bf.get(at(tc, 'borderFillIDRef', '')), va: at(sl, 'vertAlign', 'CENTER'), ps: kids(sl, 'p') });
          colCnt = Math.max(colCnt, c + cs); rowCnt = Math.max(rowCnt, r + rs);
        }
      });
      const widths = new Array(colCnt).fill(0);
      cells.filter((x) => x.cs === 1).forEach((x) => { widths[x.c] = Math.max(widths[x.c], x.w); });
      cells.filter((x) => x.cs > 1).sort((a, b) => a.cs - b.cs).forEach((x) => {
        const idx = []; let known = 0;
        for (let k = x.c; k < x.c + x.cs; k++) { if (widths[k]) known += widths[k]; else idx.push(k); }
        if (idx.length) idx.forEach((k) => { widths[k] = Math.max(1, (x.w - known) / idx.length); });
      });
      const tsz = kid(tbl, 'sz');
      const missing = widths.filter((w) => !w).length;
      if (missing) { const rest = Math.max(missing * 2000, num(at(tsz, 'width'), 42520) - widths.reduce((a, b) => a + b, 0)); widths.forEach((w, k) => { if (!w) widths[k] = rest / missing; }); }
      const rowH = new Array(rowCnt).fill(0);
      cells.filter((x) => x.rs === 1).forEach((x) => { rowH[x.r] = Math.max(rowH[x.r], x.h); });
      const W = widths.reduce((a, b) => a + b, 0);
      const pos = kid(tbl, 'pos');
      const inline = at(pos, 'treatAsChar', '1') === '1';
      const ha = inline ? pp.align : at(pos, 'horzAlign', 'LEFT');
      const st = ['border-collapse:collapse', `width:${px(W)}px`];
      if (ha === 'CENTER') st.push('margin-left:auto;margin-right:auto');
      else if (ha === 'RIGHT') st.push('margin-left:auto');
      let html = `<table style="${st.join(';')}"><colgroup>${widths.map((w) => `<col style="width:${px(w)}px">`).join('')}</colgroup><tbody>`;
      for (let r = 0; r < rowCnt; r++) {
        html += `<tr${rowH[r] ? ` style="height:${px(rowH[r])}px"` : ''}>`;
        cells.filter((x) => x.r === r).sort((a, b) => a.c - b.c).forEach((x) => {
          const s = x.bf ? this.borders(x.bf) : ['border:none'];
          if (x.bf && x.bf.bg && x.bf.bg !== '#ffffff') s.push('background-color:' + x.bf.bg);
          s.push('vertical-align:' + (x.va === 'TOP' ? 'top' : x.va === 'BOTTOM' ? 'bottom' : 'middle'));
          s.push(`padding:${px(x.m.top)}px ${px(x.m.right)}px ${px(x.m.bottom)}px ${px(x.m.left)}px`);
          const attrs = (x.cs > 1 ? ` colspan="${x.cs}"` : '') + (x.rs > 1 ? ` rowspan="${x.rs}"` : '');
          const inner = this.paras(x.ps, { inner: true, cell: true });
          html += `<td${attrs} style="${s.join(';')}">${inner || '<p><br></p>'}</td>`;
        });
        html += '</tr>';
      }
      html += '</tbody></table>';
      const cap = this.caption(tbl);
      return cap.html ? (cap.top ? cap.html + html : html + cap.html) : html;
    }
  }

  async function read(data, opt = {}) {
    const zip = await window.JSZip.loadAsync(data);
    const parse = async (path) => { const f = zip.file(path); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
    // content.hpf: 섹션 순서·그림 목록
    let hpfPath = 'Contents/content.hpf';
    const cont = await parse('META-INF/container.xml');
    if (cont) { const rf = all(cont, 'rootfile').map((e) => at(e, 'full-path', '')).find((p) => /\.hpf$/i.test(p)); if (rf) hpfPath = rf; }
    const hpf = await parse(hpfPath);
    if (!hpf && !zip.file('Contents/section0.xml')) throw new Error('한글 문서(.hwpx) 구조가 아닙니다.');
    const dir = hpfPath.includes('/') ? hpfPath.replace(/[^/]*$/, '') : '';
    const resolve = (href) => (zip.file(href) ? href : zip.file(dir + href) ? dir + href : href);
    const items = new Map();
    for (const it of all(hpf, 'item')) items.set(at(it, 'id'), { href: resolve(at(it, 'href', '')), type: at(it, 'media-type', '') });
    let sections = all(hpf, 'itemref').map((r) => items.get(at(r, 'idref'))).filter((x) => x && /section\d*\.xml$/i.test(x.href)).map((x) => x.href);
    if (!sections.length) sections = Object.keys(zip.files).filter((p) => /^Contents\/section\d+\.xml$/i.test(p)).sort((a, b) => num(a.replace(/\D/g, '')) - num(b.replace(/\D/g, '')));
    const headerItem = items.get('header');
    const hdoc = await parse(headerItem ? headerItem.href : 'Contents/header.xml');
    const H = hdoc ? parseHeader(hdoc) : { fonts: {}, char: new Map(), para: new Map(), bf: new Map(), style: new Map(), numbering: new Map(), bullet: new Map() };
    const secDocs = [];
    for (const s of sections) { const d = await parse(s); if (d) secDocs.push(d); }
    // 쓰인 그림만 불러옴
    const used = new Set();
    secDocs.forEach((d) => all(d, 'img').forEach((e) => { const v = at(e, 'binaryItemIDRef'); if (v) used.add(v); }));
    const images = new Map();
    for (const id of used) {
      let it = items.get(id);
      if (!it) { const f = Object.keys(zip.files).find((p) => p.startsWith('BinData/') && p.replace(/^BinData\//, '').replace(/\.[^.]+$/, '') === id); if (f) it = { href: f, type: '' }; }
      const f = it && zip.file(it.href);
      if (!f) continue;
      const ext = (/\.([^.]+)$/.exec(it.href) || [])[1];
      const mime = IMG_MIME[(ext || '').toLowerCase()] || (/^image\//.test(it.type) ? it.type : null);
      if (!mime || mime === 'image/tiff') continue; // 브라우저가 그릴 수 없는 형식(WMF·EMF·TIFF)
      const bytes = await f.async('uint8array');
      images.set(id, opt.registerImage ? opt.registerImage(bytes, mime) : URL.createObjectURL(new Blob([bytes], { type: mime })));
    }
    const R = new Reader(H, images);
    let html = '';
    secDocs.forEach((d, i) => {
      const root = d.documentElement;
      if (i > 0 && html) html += '<div class="ol-pagebreak" contenteditable="false"></div>';
      const before = R.blocks;
      html += R.paras(kids(root, 'p'), {});
      if (i > 0 && R.blocks === before) html = html.replace(/<div class="ol-pagebreak" contenteditable="false"><\/div>$/, '');
    });
    if (R.notes.length) {
      html += '<p style="margin-top:12pt;margin-bottom:0">──────────</p>';
      R.notes.forEach((n, i) => { html += n.replace(/^<p([^>]*)>/, (m, a) => `<p${a}><span>${i + 1}) </span>`); });
    }
    // 머리말·꼬리말: '첫 쪽 감추기'는 편집기의 '첫 페이지만 다르게'(첫 쪽 비움)로 옮김
    const hf = { header: '', footer: '', firstOnly: false, other: null, pageNum: R.pageNum };
    const hp = R.parts.header, fp = R.parts.footer;
    if (R.hide.header || R.hide.footer) {
      hf.firstOnly = true;
      hf.other = { header: hp ? hp.other : [], footer: fp ? fp.other : [] };
      if (hp && !R.hide.header) hf.header = hp.html;
      if (fp && !R.hide.footer) hf.footer = fp.html;
    } else { if (hp) hf.header = hp.html; if (fp) hf.footer = fp.html; }
    if (hf.pageNum && R.hide.pageNum) { hf.pageNum.where = ['default']; if (!hf.firstOnly) { hf.firstOnly = true; hf.other = { header: hp ? hp.other : [], footer: fp ? fp.other : [] }; } }
    const pp0 = R.basePP;
    return {
      html: html || '<p><br></p>',
      page: R.page,
      def: { font: R.defFont, size: R.base.size, lh: r2(pp0.lsType === 'PERCENT' ? pp0.ls / 100 : 1.6), after: 0 },
      hf,
      warn: Array.from(R.warn),
    };
  }

  /* ===================================================== 쓰기 ===================================================== */

  const BW = [0.1, 0.12, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6, 0.7, 1.0, 1.5, 2.0, 3.0, 4.0, 5.0];
  const bwOf = (pxw) => { const mm = pxw <= 1 ? Math.min(0.12, pxw * 25.4 / 96) : pxw * 25.4 / 96; let best = BW[0]; for (const v of BW) if (Math.abs(v - mm) < Math.abs(best - mm)) best = v; return (best % 1 === 0 ? best.toFixed(1) : String(best)) + ' mm'; };
  const BORDER_HWP = { solid: 'SOLID', dashed: 'DASH', dotted: 'DOT', double: 'DOUBLE_SLIM', groove: 'SOLID', ridge: 'SOLID', inset: 'SOLID', outset: 'SOLID' };
  const pxv = (v) => { const x = parseFloat(v); return isFinite(x) ? x : 0; };
  const hu = (pxval) => Math.round(pxval * HU);
  const toHex = (c) => { if (!c) return null; const m = /rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?/.exec(c); if (!m) return hex(c); if (m[4] != null && +m[4] === 0) return null; return '#' + [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join(''); };
  const BLOCK = /^(P|H[1-6]|DIV|BLOCKQUOTE|PRE|UL|OL|LI|TABLE|HR|SECTION|ARTICLE|HEADER|FOOTER|FIGURE)$/;
  const L7 = (v) => LANGS.map((k) => `${k}="${v}"`).join(' ');

  class Writer {
    constructor(ed) {
      this.ed = ed;
      this.fonts = ['함초롬돋움', '함초롬바탕'];
      this.cmap = new Map(); this.cxml = [];
      this.pmap = new Map(); this.pxml = [];
      this.bmap = new Map(); this.bxml = [];
      this.bins = []; this.binOf = new Map();
      this.pid = 1000000000; this.oid = 1900000000; this.z = 0;
      this.text = [];
    }
    fontId(name) {
      name = String(name || '').replace(/^['"]|['"]$/g, '').trim() || '함초롬바탕';
      let i = this.fonts.indexOf(name);
      if (i < 0) { this.fonts.push(name); i = this.fonts.length - 1; }
      return i;
    }
    charId(c) {
      const key = JSON.stringify(c);
      let id = this.cmap.get(key);
      if (id != null) return id;
      id = 7 + this.cxml.length;
      this.cmap.set(key, id);
      const fr = LANGS.map((k) => `${k}="${k === 'latin' ? c.lat : c.han}"`).join(' ');
      this.cxml.push(`<hh:charPr id="${id}" height="${c.h}" textColor="${c.color}" shadeColor="${c.shade || 'none'}" useFontSpace="0" useKerning="0" symMark="NONE" borderFillIDRef="2"><hh:fontRef ${fr}/><hh:ratio ${L7(100)}/><hh:spacing ${L7(c.sp)}/><hh:relSz ${L7(100)}/><hh:offset ${L7(0)}/>${c.italic ? '<hh:italic/>' : ''}${c.bold ? '<hh:bold/>' : ''}<hh:underline type="${c.under ? 'BOTTOM' : 'NONE'}" shape="SOLID" color="${c.color}"/><hh:strikeout shape="${c.strike ? 'SOLID' : 'NONE'}" color="${c.color}"/><hh:outline type="NONE"/><hh:shadow type="NONE" color="#C0C0C0" offsetX="10" offsetY="10"/>${c.sup ? '<hh:supscript/>' : c.sub ? '<hh:subscript/>' : ''}</hh:charPr>`);
      return id;
    }
    paraId(p) {
      const key = JSON.stringify(p);
      let id = this.pmap.get(key);
      if (id != null) return id;
      id = 20 + this.pxml.length;
      this.pmap.set(key, id);
      const mg = (k) => `<hh:margin><hc:intent value="${p.indent * k}" unit="HWPUNIT"/><hc:left value="${p.left * k}" unit="HWPUNIT"/><hc:right value="${p.right * k}" unit="HWPUNIT"/><hc:prev value="${p.prev * k}" unit="HWPUNIT"/><hc:next value="${p.next * k}" unit="HWPUNIT"/></hh:margin><hh:lineSpacing type="${p.lsType}" value="${p.lsType === 'PERCENT' ? p.ls : p.ls * k}" unit="HWPUNIT"/>`;
      this.pxml.push(`<hh:paraPr id="${id}" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="1" suppressLineNumbers="0" checked="0" textDir="LTR"><hh:align horizontal="${p.align}" vertical="BASELINE"/><hh:heading type="NONE" idRef="0" level="0"/><hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="BREAK_WORD" widowOrphan="0" keepWithNext="0" keepLines="0" pageBreakBefore="0" lineWrap="BREAK"/><hh:autoSpacing eAsianEng="0" eAsianNum="0"/><hp:switch><hp:case hp:required-namespace="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar">${mg(1)}</hp:case><hp:default>${mg(2)}</hp:default></hp:switch><hh:border borderFillIDRef="${p.bf || 2}" offsetLeft="0" offsetRight="0" offsetTop="0" offsetBottom="0" connect="0" ignoreMargin="0"/></hh:paraPr>`);
      return id;
    }
    bfId(b) {
      const key = JSON.stringify(b);
      let id = this.bmap.get(key);
      if (id != null) return id;
      id = 3 + this.bxml.length;
      this.bmap.set(key, id);
      const side = (s) => `<hh:${s}Border type="${b[s][0]}" width="${b[s][1]}" color="${b[s][2]}"/>`;
      this.bxml.push(`<hh:borderFill id="${id}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0"><hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>${side('left')}${side('right')}${side('top')}${side('bottom')}<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>${b.bg ? `<hc:fillBrush><hc:winBrush faceColor="${b.bg}" hatchColor="#999999" alpha="0"/></hc:fillBrush>` : ''}</hh:borderFill>`);
      return id;
    }
    bfFromCSS(cs, withBg, el) {
      const b = {};
      let any = false;
      for (const [s, S] of [['left', 'Left'], ['right', 'Right'], ['top', 'Top'], ['bottom', 'Bottom']]) {
        // 화면 값은 기기 픽셀로 반올림되므로, 직접 적힌 굵기가 있으면 그것을 씀
        const own = el && el.style ? el.style['border' + S + 'Width'] : '';
        const w = own && /px$/.test(own) && pxv(cs['border' + S + 'Width']) > 0 ? pxv(own) : own && /pt$/.test(own) && pxv(cs['border' + S + 'Width']) > 0 ? pxv(own) * 4 / 3 : pxv(cs['border' + S + 'Width']), sty = cs['border' + S + 'Style'];
        if (!w || sty === 'none' || sty === 'hidden') b[s] = ['NONE', '0.1 mm', '#000000'];
        else { b[s] = [BORDER_HWP[sty] || 'SOLID', bwOf(w), (toHex(cs['border' + S + 'Color']) || '#000000').toUpperCase()]; any = true; }
      }
      const bg = withBg ? toHex(cs.backgroundColor) : null;
      if (bg && bg !== '#ffffff') { b.bg = bg.toUpperCase(); any = true; }
      return any ? b : null;
    }
    /* ---- 글자 모양 ---- */
    charSpec(el, block) {
      const cs = getComputedStyle(el);
      const fams = cs.fontFamily.split(',').map((f) => f.trim().replace(/^['"]|['"]$/g, '')).filter(Boolean);
      const generic = /^(serif|sans-serif|monospace|cursive|fantasy|system-ui)$/i;
      let lat = fams.find((f) => !generic.test(f)) || '함초롬바탕';
      let han = lat;
      if (!KO_FONT.test(lat)) { const k = fams.find((f) => KO_FONT.test(f)); if (k) han = k; }
      let fpx = pxv(cs.fontSize) || 13.333;
      let sup = false, sub = false, under = false, strike = false, shade = null;
      for (let p = el; p && p !== block.parentElement; p = p.parentElement) {
        const c = p === el ? cs : getComputedStyle(p);
        const l = c.textDecorationLine || '';
        if (l.includes('underline')) under = true;
        if (l.includes('line-through')) strike = true;
        if (!sup && !sub && (c.verticalAlign === 'super' || c.verticalAlign === 'sub')) { if (c.verticalAlign === 'super') sup = true; else sub = true; if (p.parentElement) fpx = pxv(getComputedStyle(p.parentElement).fontSize) || fpx; }
        if (!shade && p !== block) { const bg = toHex(c.backgroundColor); if (bg) shade = bg.toUpperCase(); }
      }
      const ls = cs.letterSpacing === 'normal' ? 0 : pxv(cs.letterSpacing);
      return {
        h: Math.max(100, Math.round(fpx * 0.75 * 10) * 10),
        han: this.fontId(han), lat: this.fontId(lat),
        color: (toHex(cs.color) || '#000000').toUpperCase(), shade,
        bold: (parseInt(cs.fontWeight, 10) || 400) >= 600, italic: /italic|oblique/.test(cs.fontStyle),
        under, strike, sup, sub,
        sp: Math.max(-50, Math.min(50, Math.round((ls / fpx) * 100))) || 0,
      };
    }
    /* ---- 문단 모양 ---- */
    paraSpec(el, o = {}) {
      const cs = getComputedStyle(el);
      const ta = cs.textAlign;
      const align = o.align || (ta === 'center' ? 'CENTER' : ta === 'right' || ta === 'end' ? 'RIGHT' : ta === 'justify' ? 'JUSTIFY' : 'LEFT');
      const ml = o.left != null ? o.left : pxv(cs.marginLeft) + pxv(cs.paddingLeft);
      const ti = o.indent != null ? o.indent : pxv(cs.textIndent);
      const fpx = pxv(cs.fontSize) || 13.333;
      let ls = 160;
      if (cs.lineHeight && cs.lineHeight !== 'normal') ls = Math.round((pxv(cs.lineHeight) / fpx) * 100);
      else ls = 130;
      const bf = o.noBorder ? null : this.bfFromCSS(cs, true, el);
      return {
        align,
        left: hu(ml + Math.min(ti, 0)), indent: hu(ti), right: o.right != null ? hu(o.right) : hu(pxv(cs.marginRight) + pxv(cs.paddingRight)),
        prev: o.prev != null ? hu(o.prev) : o.inCell ? 0 : hu(pxv(cs.marginTop)), next: o.next != null ? hu(o.next) : o.inCell && o.last ? 0 : hu(pxv(cs.marginBottom)),
        lsType: 'PERCENT', ls: Math.max(50, Math.min(500, ls)),
        bf: bf ? this.bfId(bf) : 0,
      };
    }
    /* ---- 블록 ---- */
    blocks(container, ctx) {
      const out = [];
      let inl = [];
      const flushInline = () => {
        if (!inl.length) return;
        const nodes = inl; inl = [];
        if (!nodes.some((n) => (n.nodeType === 3 ? n.nodeValue.trim() : n.nodeType === 1))) return;
        out.push(this.paragraph(container, ctx, nodes, { left: 0, indent: 0, right: 0, prev: 0, next: 0, noBorder: true }));
      };
      const list = Array.from(container.childNodes);
      for (let i = 0; i < list.length; i++) {
        const n = list[i];
        if (n.nodeType === 3) { inl.push(n); continue; }
        if (n.nodeType !== 1) continue;
        const tag = n.tagName;
        if (n.classList.contains('ol-pagebreak')) { flushInline(); ctx.pageBreak = true; continue; }
        if (!BLOCK.test(tag)) { inl.push(n); continue; }
        flushInline();
        if (tag === 'TABLE') out.push(this.tablePara(n, ctx));
        else if (tag === 'UL' || tag === 'OL') this.list(n, ctx, out, 0);
        else if (tag === 'HR') out.push(this.paragraph(n, ctx, []));
        else if (tag === 'DIV' || tag === 'SECTION' || tag === 'ARTICLE' || tag === 'HEADER' || tag === 'FOOTER' || tag === 'FIGURE' || tag === 'BLOCKQUOTE') {
          if (Array.from(n.children).some((k) => BLOCK.test(k.tagName))) out.push(...this.blocks(n, ctx));
          else out.push(this.paragraph(n, ctx));
        } else out.push(this.paragraph(n, ctx, null, ctx.inCell ? { last: i === list.length - 1 } : null));
      }
      flushInline();
      return out;
    }
    list(listEl, ctx, out, depth) {
      const ordered = listEl.tagName === 'OL';
      const type = getComputedStyle(listEl).listStyleType;
      let k = ordered ? parseInt(listEl.getAttribute('start') || '1', 10) || 1 : 0;
      for (const li of Array.from(listEl.children)) {
        if (li.tagName !== 'LI') continue;
        const mark = ordered ? listMark(type, k++) : ['•', '◦', '▪'][depth % 3];
        const inline = [], nested = [];
        for (const c of Array.from(li.childNodes)) { if (c.nodeType === 1 && (c.tagName === 'UL' || c.tagName === 'OL' || c.tagName === 'TABLE' || c.tagName === 'P' || c.tagName === 'DIV')) nested.push(c); else inline.push(c); }
        const box = li.closest('td,th');
        const base = box ? box.getBoundingClientRect().left + pxv(getComputedStyle(box).paddingLeft) : this.hostLeft || 0;
        const left = Math.max(0, li.getBoundingClientRect().left - base);
        const fpx = pxv(getComputedStyle(li).fontSize) || 13.333;
        let first = true;
        const prefix = mark + ' ';
        const o = { left: left, indent: -fpx * 1.2 };
        if (inline.some((n) => (n.nodeType === 3 ? n.nodeValue.trim() : true)) || !nested.length) { out.push(this.paragraph(li, ctx, inline, o, prefix)); first = false; }
        for (const c of nested) {
          if (c.tagName === 'UL' || c.tagName === 'OL') this.list(c, ctx, out, depth + 1);
          else if (c.tagName === 'TABLE') out.push(this.tablePara(c, ctx));
          else { out.push(this.paragraph(c, ctx, null, o, first ? prefix : '')); first = false; }
        }
      }
    }
    pAttrs(pp) {
      const pb = this.ctx && this.ctx.pageBreak ? 1 : 0;
      if (this.ctx) this.ctx.pageBreak = false;
      return `<hp:p id="${++this.pid}" paraPrIDRef="${pp}" styleIDRef="0" pageBreak="${pb}" columnBreak="0" merged="0">`;
    }
    paragraph(el, ctx, nodes, o, prefix) {
      this.ctx = ctx;
      const spec = this.paraSpec(el, Object.assign({ inCell: ctx.inCell }, o || {}));
      if (el.tagName === 'HR') { spec.bf = this.bfId({ left: ['NONE', '0.1 mm', '#000000'], right: ['NONE', '0.1 mm', '#000000'], top: ['NONE', '0.1 mm', '#000000'], bottom: ['SOLID', '0.12 mm', '#000000'] }); }
      const pp = this.paraId(spec);
      const runs = [];
      let cur = null;
      const baseCP = this.charId(this.charSpec(el, el));
      const add = (cp, part) => { if (!cur || cur.cp !== cp || cur.obj) { cur = { cp, t: [], obj: null }; runs.push(cur); } cur.t.push(part); };
      if (prefix) add(baseCP, esc(prefix));
      let line = '';
      const walk = (list) => {
        for (const n of list) {
          if (n.nodeType === 3) {
            const pe = n.parentElement;
            const ws = getComputedStyle(pe).whiteSpace;
            let t = n.nodeValue;
            if (!/pre/.test(ws)) t = t.replace(/[\t\n\r ]+/g, ' ');
            else t = t.replace(/\r?\n/g, '\u2028');
            if (!t) continue;
            const cp = this.charId(this.charSpec(pe, el));
            line += t;
            add(cp, encodeText(t));
          } else if (n.nodeType === 1) {
            const tag = n.tagName;
            if (tag === 'BR') { add(cur ? cur.cp : baseCP, '<hp:lineBreak/>'); line += '\n'; }
            else if (tag === 'IMG') { const x = this.picXml(n); if (x) runs.push(cur = { cp: cur ? cur.cp : baseCP, t: [], obj: x }); }
            else if (n.classList && n.classList.contains('ol-pagebreak')) continue;
            else if (tag === 'STYLE' || tag === 'SCRIPT') continue;
            else walk(Array.from(n.childNodes));
          }
        }
      };
      walk(nodes || Array.from(el.childNodes));
      // 줄 앞뒤 공백 정리(화면에서도 보이지 않음)
      const firstT = runs.find((r) => !r.obj && r.t.length);
      if (firstT && !prefix) firstT.t[0] = firstT.t[0].replace(/^ +/, '');
      const lastT = [...runs].reverse().find((r) => !r.obj && r.t.length);
      if (lastT) lastT.t[lastT.t.length - 1] = lastT.t[lastT.t.length - 1].replace(/ +$/, '');
      this.text.push(line.trim());
      let x = this.pAttrs(pp) + (ctx.lead ? ctx.lead.splice(0).join('') : '');
      if (!runs.length) x += `<hp:run charPrIDRef="${baseCP}"><hp:t/></hp:run>`;
      for (const r of runs) {
        if (r.obj) x += `<hp:run charPrIDRef="${r.cp}">${r.obj}</hp:run>`;
        else { const s = r.t.join(''); x += `<hp:run charPrIDRef="${r.cp}">${s ? `<hp:t>${s}</hp:t>` : '<hp:t/>'}</hp:run>`; }
      }
      return x + '</hp:p>';
    }
    /* ---- 그림 ---- */
    picXml(img) {
      const b = this.binOf.get(img);
      if (!b) return '';
      const r = img.getBoundingClientRect();
      const W = Math.max(75, hu(r.width || b.w)), Hh = Math.max(75, hu(r.height || b.h));
      const id = ++this.oid;
      return `<hp:pic id="${id}" zOrder="${this.z++}" numberingType="PICTURE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" href="" groupLevel="0" instid="${id}" reverse="0"><hp:offset x="0" y="0"/><hp:orgSz width="${W}" height="${Hh}"/><hp:curSz width="${W}" height="${Hh}"/><hp:flip horizontal="0" vertical="0"/><hp:rotationInfo angle="0" centerX="${Math.round(W / 2)}" centerY="${Math.round(Hh / 2)}" rotateimage="1"/><hp:renderingInfo><hc:transMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:scaMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/><hc:rotMatrix e1="1" e2="0" e3="0" e4="0" e5="1" e6="0"/></hp:renderingInfo><hp:imgRect><hc:pt0 x="0" y="0"/><hc:pt1 x="${W}" y="0"/><hc:pt2 x="${W}" y="${Hh}"/><hc:pt3 x="0" y="${Hh}"/></hp:imgRect><hp:imgClip left="0" right="${W}" top="0" bottom="${Hh}"/><hp:inMargin left="0" right="0" top="0" bottom="0"/><hp:imgDim dimwidth="${W}" dimheight="${Hh}"/><hc:img binaryItemIDRef="${b.id}" bright="0" contrast="0" effect="REAL_PIC" alpha="0"/><hp:effects/><hp:sz width="${W}" widthRelTo="ABSOLUTE" height="${Hh}" heightRelTo="ABSOLUTE" protect="0"/><hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/><hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:shapeComment/></hp:pic>`;
    }
    async loadImages(roots) {
      const imgs = [];
      roots.forEach((r) => r && imgs.push(...r.querySelectorAll('img')));
      const bySrc = new Map();
      for (const img of imgs) {
        const src = img.getAttribute('src') || '';
        if (!src) continue;
        if (!bySrc.has(src)) bySrc.set(src, null);
      }
      for (const src of bySrc.keys()) {
        try {
          const blob = await (await fetch(src)).blob();
          let bytes = new Uint8Array(await blob.arrayBuffer());
          let ext = sniff(bytes) || (/png/.test(blob.type) ? 'png' : /jpe?g/.test(blob.type) ? 'jpg' : /gif/.test(blob.type) ? 'gif' : /bmp/.test(blob.type) ? 'bmp' : '');
          if (!ext) { bytes = await toPNG(blob); ext = 'png'; }
          if (!bytes) continue;
          const k = this.bins.length + 1;
          const b = { id: 'image' + k, path: `BinData/image${k}.${ext}`, ext, bytes, mime: ext === 'jpg' ? 'image/jpeg' : 'image/' + ext };
          this.bins.push(b);
          bySrc.set(src, b);
        } catch (e) { console.warn('hwpx image', e); }
      }
      for (const img of imgs) { const b = bySrc.get(img.getAttribute('src') || ''); if (b) this.binOf.set(img, Object.assign({}, b, { w: img.naturalWidth, h: img.naturalHeight })); }
    }
    /* ---- 표 ---- */
    tablePara(t, ctx) {
      this.ctx = ctx;
      const cs = getComputedStyle(t);
      const tr = t.getBoundingClientRect();
      const host = t.parentElement ? t.parentElement.getBoundingClientRect() : tr;
      const center = Math.abs((tr.left - host.left) - (host.right - tr.right)) < 2 && tr.width < host.width - 4 && (cs.marginLeft !== '0px' || cs.marginRight !== '0px');
      const right = !center && Math.abs(host.right - tr.right) < 2 && tr.left - host.left > 4;
      const pp = this.paraId({ align: center ? 'CENTER' : right ? 'RIGHT' : 'LEFT', left: 0, indent: 0, right: 0, prev: 0, next: 0, lsType: 'PERCENT', ls: 100, bf: 0 });
      const cp = this.charId(this.charSpec(t, t));
      const lead = ctx.lead ? ctx.lead.splice(0).join('') : '';
      ctx.tAlign = center ? 'CENTER' : right ? 'RIGHT' : 'LEFT';
      return this.pAttrs(pp) + lead + `<hp:run charPrIDRef="${cp}">${this.tableXml(t, ctx)}</hp:run><hp:run charPrIDRef="${cp}"><hp:t/></hp:run></hp:p>`;
    }
    tableXml(t, ctx) {
      const rows = Array.from(t.rows);
      const grid = [];
      const cells = [];
      rows.forEach((tr, r) => {
        grid[r] = grid[r] || [];
        let c = 0;
        for (const td of Array.from(tr.cells)) {
          while (grid[r][c]) c++;
          const cs = Math.max(1, td.colSpan || 1), rs = Math.max(1, Math.min(td.rowSpan || 1, rows.length - r));
          for (let i = 0; i < rs; i++) { grid[r + i] = grid[r + i] || []; for (let j = 0; j < cs; j++) grid[r + i][c + j] = true; }
          cells.push({ td, r, c, cs, rs });
          c += cs;
        }
      });
      const colCnt = Math.max(1, ...grid.map((g) => (g ? g.length : 0)));
      const tr0 = t.getBoundingClientRect();
      const xs = new Array(colCnt + 1).fill(null);
      xs[0] = tr0.left; xs[colCnt] = tr0.right;
      for (const x of cells) { const b = x.td.getBoundingClientRect(); if (xs[x.c] == null || x.c === 0) xs[x.c] = x.c === 0 ? tr0.left : b.left; if (xs[x.c + x.cs] == null) xs[x.c + x.cs] = b.right; }
      for (let k = 1; k < colCnt; k++) if (xs[k] == null) { let j = k + 1; while (xs[j] == null) j++; xs[k] = xs[k - 1] + (xs[j] - xs[k - 1]) / (j - k + 1); }
      const colW = []; for (let k = 0; k < colCnt; k++) colW.push(Math.max(300, hu(xs[k + 1] - xs[k])));
      const rowH = rows.map((tr) => Math.max(300, hu(tr.getBoundingClientRect().height)));
      const W = colW.reduce((a, b) => a + b, 0), Hh = rowH.reduce((a, b) => a + b, 0);
      const noneBf = this.bfId({ left: ['NONE', '0.1 mm', '#000000'], right: ['NONE', '0.1 mm', '#000000'], top: ['NONE', '0.1 mm', '#000000'], bottom: ['NONE', '0.1 mm', '#000000'] });
      const id = ++this.oid;
      // 한글은 '글자처럼 취급'한 표를 쪽 사이에서 나누지 못함 → 본문 높이의 70%를 넘는 표는 본문을 따라 흐르게 함
      const pg = this.ed.page, eff = this.ed.eff || { mt: pg.mt, mb: pg.mb };
      const flow = Hh > hu(pg.h - eff.mt - eff.mb) * 0.7;
      let x = `<hp:tbl id="${id}" zOrder="${this.z++}" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" pageBreak="CELL" repeatHeader="${t.tHead ? 1 : 0}" rowCnt="${rows.length}" colCnt="${colCnt}" cellSpacing="0" borderFillIDRef="${noneBf}" noAdjust="0"><hp:sz width="${W}" widthRelTo="ABSOLUTE" height="${Hh}" heightRelTo="ABSOLUTE" protect="0"/><hp:pos treatAsChar="${flow ? 0 : 1}" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="${flow ? (ctx.tAlign || 'LEFT') : 'LEFT'}" vertOffset="0" horzOffset="0"/><hp:outMargin left="0" right="0" top="0" bottom="0"/><hp:inMargin left="510" right="510" top="141" bottom="141"/>`;
      rows.forEach((tr, r) => {
        x += '<hp:tr>';
        for (const cell of cells.filter((c) => c.r === r)) {
          const td = cell.td, ccs = getComputedStyle(td);
          const b = this.bfFromCSS(ccs, true, td);
          const bf = b ? this.bfId(b) : noneBf;
          const va = ccs.verticalAlign === 'top' ? 'TOP' : ccs.verticalAlign === 'bottom' ? 'BOTTOM' : 'CENTER';
          const sub = Object.assign({}, ctx, { inCell: true, pageBreak: false, lead: null });
          let ps = this.blocks(td, sub);
          if (!ps.length) { const sp = this.paraId(this.paraSpec(td, { inCell: true, last: true, noBorder: true })); ps = [`<hp:p id="${++this.pid}" paraPrIDRef="${sp}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="${this.charId(this.charSpec(td, td))}"><hp:t/></hp:run></hp:p>`]; }
          this.ctx = ctx;
          const w = colW.slice(cell.c, cell.c + cell.cs).reduce((a, v) => a + v, 0);
          const h = rowH.slice(r, r + cell.rs).reduce((a, v) => a + v, 0);
          x += `<hp:tc name="" header="${td.tagName === 'TH' ? 1 : 0}" hasMargin="1" protect="0" editable="0" dirty="0" borderFillIDRef="${bf}"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="${va}" linkListIDRef="0" linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">${ps.join('')}</hp:subList><hp:cellAddr colAddr="${cell.c}" rowAddr="${r}"/><hp:cellSpan colSpan="${cell.cs}" rowSpan="${cell.rs}"/><hp:cellSz width="${w}" height="${h}"/><hp:cellMargin left="${hu(pxv(ccs.paddingLeft))}" right="${hu(pxv(ccs.paddingRight))}" top="${hu(pxv(ccs.paddingTop))}" bottom="${hu(pxv(ccs.paddingBottom))}"/></hp:tc>`;
        }
        x += '</hp:tr>';
      });
      return x + '</hp:tbl>';
    }
    /* ---- 머리말·꼬리말 ---- */
    hfCtrl(kind, paras, page) {
      const bodyW = hu(page.w - page.ml - page.mr);
      const hH = kind === 'header' ? Math.max(0, hu(page.mt - page.hd)) : Math.max(0, hu(page.mb - page.fd));
      return `<hp:run charPrIDRef="0"><hp:ctrl><hp:${kind} id="${kind === 'header' ? 1 : 2}" applyPageType="BOTH"><hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="${kind === 'header' ? 'TOP' : 'BOTTOM'}" linkListIDRef="0" linkListNextIDRef="0" textWidth="${bodyW}" textHeight="${hH}" hasTextRef="0" hasNumRef="0">${paras.join('')}</hp:subList></hp:${kind}></hp:ctrl></hp:run>`;
    }
    textParas(list) {
      return list.map((o) => {
        const pp = this.paraId({ align: o.jc === 'center' ? 'CENTER' : o.jc === 'right' ? 'RIGHT' : 'LEFT', left: 0, indent: 0, right: 0, prev: 0, next: 0, lsType: 'PERCENT', ls: 130, bf: 0 });
        return `<hp:p id="${++this.pid}" paraPrIDRef="${pp}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="${this.charId(this.defChar)}">${o.t ? `<hp:t>${encodeText(o.t)}</hp:t>` : '<hp:t/>'}</hp:run></hp:p>`;
      });
    }
    header() {
      const T = OL.HWPX_TPL;
      let s = T.header;
      const fontfaces = ['HANGUL', 'LATIN', 'HANJA', 'JAPANESE', 'OTHER', 'SYMBOL', 'USER'].map((lang) => `<hh:fontface lang="${lang}" fontCnt="${this.fonts.length}">${this.fonts.map((f, i) => `<hh:font id="${i}" face="${esc(f)}" type="TTF" isEmbedded="0"><hh:typeInfo familyType="${/바탕|명조|Batang|Myeong|serif|Times|Georgia/i.test(f) ? 'FCAT_MYUNGJO' : 'FCAT_GOTHIC'}" weight="6" proportion="4" contrast="0" strokeVariation="1" armStyle="1" letterform="1" midline="1" xHeight="1"/></hh:font>`).join('')}</hh:fontface>`).join('');
      s = s.replace(/<hh:fontfaces itemCnt="\d+">[\s\S]*?<\/hh:fontfaces>/, `<hh:fontfaces itemCnt="7">${fontfaces}</hh:fontfaces>`);
      const append = (tag, extra) => {
        const re = new RegExp(`<hh:${tag} itemCnt="(\\d+)">([\\s\\S]*?)<\\/hh:${tag}>`);
        s = s.replace(re, (m, n, body) => `<hh:${tag} itemCnt="${+n + extra.length}">${body}${extra.join('')}</hh:${tag}>`);
      };
      // 바탕글(글자 모양 0·문단 모양 0)을 이 문서의 기본 글꼴·크기·줄 간격으로
      if (this.base) {
        const fid = this.fontId(this.base.font);
        s = s.replace(/<hh:charPr id="0" height="\d+"([^>]*)><hh:fontRef [^>]*\/>/, (m, rest) => `<hh:charPr id="0" height="${this.base.h}"${rest}><hh:fontRef ${LANGS.map((k) => `${k}="${fid}"`).join(' ')}/>`);
        s = s.replace(/(<hh:paraPr id="0" [\s\S]*?<\/hh:paraPr>)/, (m) => m.replace(/<hh:lineSpacing type="PERCENT" value="\d+"/g, `<hh:lineSpacing type="PERCENT" value="${this.base.ls}"`));
      }
      append('borderFills', this.bxml);
      append('charProperties', this.cxml);
      append('paraProperties', this.pxml);
      return s;
    }
  }

  function encodeText(t) {
    let o = '';
    for (const ch of t) {
      if (ch === '\t') o += '<hp:tab width="4000" leader="0" type="1"/>';
      else if (ch === '\u2028') o += '<hp:lineBreak/>';
      else if (ch === '\u00a0') o += ' ';
      else if (ch === '\u2007') o += '<hp:fwSpace/>';
      else if (ch === '&') o += '&amp;';
      else if (ch === '<') o += '&lt;';
      else if (ch === '>') o += '&gt;';
      else if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(ch)) continue;
      else o += ch;
    }
    return o;
  }
  function listMark(type, k) {
    switch (type) {
      case 'lower-alpha': case 'lower-latin': return alpha(k).toLowerCase() + '.';
      case 'upper-alpha': case 'upper-latin': return alpha(k) + '.';
      case 'lower-roman': return roman(k).toLowerCase() + '.';
      case 'upper-roman': return roman(k) + '.';
      case 'hangul': case 'korean-hangul-formal': return cyc('가나다라마바사아자차카타파하', k) + '.';
      case 'hangul-consonant': return cyc('ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ', k) + '.';
      default: return k + '.';
    }
  }
  function sniff(b) {
    if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'png';
    if (b[0] === 0xff && b[1] === 0xd8) return 'jpg';
    if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return 'gif';
    if (b[0] === 0x42 && b[1] === 0x4d) return 'bmp';
    return null;
  }
  async function toPNG(blob) {
    try {
      const bmp = await createImageBitmap(blob);
      const c = document.createElement('canvas');
      c.width = bmp.width; c.height = bmp.height;
      c.getContext('2d').drawImage(bmp, 0, 0);
      const out = await new Promise((r) => c.toBlob(r, 'image/png'));
      return out ? new Uint8Array(await out.arrayBuffer()) : null;
    } catch (e) { return null; }
  }

  /** 문서 편집기 → .hwpx Blob */
  async function write(ed, o = {}) {
    if (!OL.HWPX_TPL) throw new Error('한글 문서 템플릿을 불러오지 못했습니다.');
    const T = OL.HWPX_TPL;
    const page = Object.assign({}, ed.page);
    const mk = (src) => {
      const host = document.createElement('div');
      host.className = 'wv-body ol-doc';
      Object.assign(host.style, { position: 'absolute', left: '-40000px', top: '0', width: ed.contentWidth() + 'px', visibility: 'hidden', pointerEvents: 'none' });
      ['--doc-font', '--doc-size', '--doc-lh', '--doc-after'].forEach((v) => host.style.setProperty(v, ed.body.style.getPropertyValue(v)));
      host.innerHTML = src.innerHTML;
      host.querySelectorAll('[contenteditable]').forEach((e) => { if (!e.classList.contains('ol-pagebreak')) e.removeAttribute('contenteditable'); });
      document.body.appendChild(host);
      return host;
    };
    const hf = ed.hf || {};
    const body = mk(ed.body);
    const head = hf.header ? mk(ed.headerEl) : null;
    const foot = hf.footer ? mk(ed.footerEl) : null;
    const W = new Writer(ed);
    try {
      W.hostLeft = body.getBoundingClientRect().left;
      await W.loadImages([body, head, foot]);
      W.defChar = W.charSpec(body, body);
      const d = ed.def || {};
      W.base = { font: d.font || '함초롬바탕', h: Math.max(100, Math.round((+d.size || 10) * 10) * 10), ls: Math.max(50, Math.min(500, Math.round((+d.lh || 1.6) * 100))) };
      W.fontId(W.base.font);
      const ctx = { lead: [] };
      // 머리말·꼬리말·쪽 번호 (첫 문단에 붙임)
      const fo = !!hf.firstOnly;
      const lead = [];
      let hideH = 0, hideF = 0, hideP = 0;
      const otherH = fo && hf.other && hf.other.header && hf.other.header.some((x) => x.t.trim()) ? hf.other.header : null;
      const otherF = fo && hf.other && hf.other.footer && hf.other.footer.some((x) => x.t.trim()) ? hf.other.footer : null;
      let firstHeadParas = null;
      if (fo) {
        // 한글은 '첫 쪽만 다른 머리말'이 없어, 둘째 쪽부터의 것을 머리말로 쓰고 첫 쪽은 감춤. 첫 쪽 머리말 내용은 본문 맨 앞으로 옮김
        if (otherH) lead.push(W.hfCtrl('header', W.textParas(otherH), page));
        if (otherF) lead.push(W.hfCtrl('footer', W.textParas(otherF), page));
        hideH = 1; hideF = 1;
        if (head) firstHeadParas = W.blocks(head, { inCell: false });
      } else {
        if (head) lead.push(W.hfCtrl('header', W.blocks(head, { inHF: true }), page));
        if (foot) lead.push(W.hfCtrl('footer', W.blocks(foot, { inHF: true }), page));
      }
      const pn = hf.pageNum;
      if (pn) {
        const pos = (pn.pos === 'top' ? 'TOP_' : 'BOTTOM_') + (pn.align === 'left' ? 'LEFT' : pn.align === 'right' ? 'RIGHT' : 'CENTER');
        lead.push(`<hp:run charPrIDRef="0"><hp:ctrl><hp:pageNum pos="${pos}" formatType="DIGIT" sideChar="${pn.fmt === '-n-' ? '-' : ''}"/></hp:ctrl></hp:run>`);
        if (fo && pn.where && !pn.where.includes('first')) hideP = 1;
      }
      ctx.lead = lead;
      let paras = W.blocks(body, ctx);
      if (firstHeadParas && firstHeadParas.length) paras = firstHeadParas.concat(paras);
      if (!paras.length) paras = [`<hp:p id="${++W.pid}" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t/></hp:run></hp:p>`];
      // 구역 정의(secPr)는 첫 문단의 첫 글자 묶음에
      const portrait = page.w <= page.h;
      const pw = Math.round(Math.min(page.w, page.h) * HU), ph = Math.round(Math.max(page.w, page.h) * HU);
      const top = hu(page.hd || 0), bottom = hu(page.fd || 0);
      const secPr = T.secPr
        .replace('{LANDSCAPE}', portrait ? 'WIDELY' : 'NARROWLY').replace('{W}', pw).replace('{H}', ph)
        .replace('{MH}', Math.max(0, hu(page.mt) - top)).replace('{MF}', Math.max(0, hu(page.mb) - bottom))
        .replace('{ML}', hu(page.ml)).replace('{MR}', hu(page.mr)).replace('{MT}', top).replace('{MB}', bottom)
        .replace('{HFH}', hideH).replace('{HFF}', hideF).replace('{HFP}', hideP);
      const secRun = `<hp:run charPrIDRef="0">${secPr}<hp:ctrl><hp:colPr id="" type="NEWSPAPER" layout="LEFT" colCount="1" sameSz="1" sameGap="0"/></hp:ctrl></hp:run>`;
      paras[0] = paras[0].replace(/^(<hp:p [^>]*>)/, `$1${secRun}${lead.join('')}`);
      const section = `<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>${T.secOpen}${paras.join('')}</hs:sec>`;
      const header = '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>' + W.header().replace(/^<\?xml[^>]*\?>/, '');
      // 패키지
      const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
      let hpf = T.hpf.replace(/<opf:title\/>/, `<opf:title>${esc(o.title || '')}</opf:title>`)
        .replace('<opf:meta name="creator" content="text"/>', '<opf:meta name="creator" content="text">오피스 라이트</opf:meta>')
        .replace('<opf:meta name="CreatedDate" content="text"/>', `<opf:meta name="CreatedDate" content="text">${now}</opf:meta>`)
        .replace('<opf:meta name="ModifiedDate" content="text"/>', `<opf:meta name="ModifiedDate" content="text">${now}</opf:meta>`);
      const binItems = W.bins.map((b) => `<opf:item id="${b.id}" href="${b.path}" media-type="${b.mime}" isEmbeded="1"/>`).join('');
      hpf = hpf.replace('</opf:manifest>', binItems + '</opf:manifest>');
      const zip = new window.JSZip();
      zip.file('mimetype', 'application/hwp+zip', { compression: 'STORE' });
      zip.file('version.xml', T.versionXml);
      zip.file('Contents/header.xml', header);
      zip.file('Contents/section0.xml', section);
      zip.file('Preview/PrvText.txt', W.text.filter(Boolean).join('\r\n').slice(0, 1000));
      zip.file('settings.xml', T.settingsXml);
      zip.file('META-INF/container.rdf', T.containerRdf);
      zip.file('Contents/content.hpf', hpf);
      zip.file('META-INF/container.xml', T.containerXml);
      zip.file('META-INF/manifest.xml', T.manifestXml);
      zip.file('Preview/PrvImage.png', T.prvImage, { base64: true });
      W.bins.forEach((b) => zip.file(b.path, b.bytes));
      return await zip.generateAsync({ type: 'blob', mimeType: 'application/hwp+zip', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    } finally {
      body.remove(); if (head) head.remove(); if (foot) foot.remove();
    }
  }

  OL.hwpx = { read, write };
})();
