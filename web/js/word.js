/* 오피스 라이트 — 문서(Word) 편집기 */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;
  const LH_FACTOR = 1.25; // CSS line-height ≈ Word line multiple × 1.25 (Word "single" ≈ 1.25em)
  const PT = 96 / 72;
  const MM = 96 / 25.4;
  const THUMB_W = 128; // 쪽 미리보기 창의 쪽 너비(px)
  const px2pt = (px) => Math.round((px / PT) * 2) / 2;
  /** 너비 값을 CSS로: 비율(%)은 그대로, 나머지는 px로 */
  const cssLen = (s, fb) => { if (/%\s*$/.test(s || '')) return String(s).trim(); const v = pxv(s) || fb || 0; return v ? Math.round(v) + 'px' : ''; };
  /** CSS 길이를 px로: docx-preview는 표·행 크기를 pt로 적으므로 단위를 반드시 환산 */
  const UNIT_PX = { px: 1, pt: 96 / 72, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, q: 96 / 101.6, em: 16, rem: 16 };
  const pxv = (s) => {
    if (s == null || s === '') return 0;
    const m = /^\s*(-?\d*\.?\d+(?:e[-+]?\d+)?)\s*([a-z%]*)\s*$/i.exec(String(s));
    if (!m) return parseFloat(s) || 0;
    if (m[2] === '%') return 0; // 비율은 따로 처리 (cssLen)
    const f = UNIT_PX[(m[2] || 'px').toLowerCase()];
    return f ? parseFloat(m[1]) * f : parseFloat(m[1]) || 0;
  };
  const firstFamily = (ff) => (ff || '').split(',')[0].trim().replace(/^['"]|['"]$/g, '');
  const KO_FONT = /맑은|고딕|굴림|돋움|바탕|궁서|명조|나눔|함초롬|한컴|HY|휴먼|Malgun|Gulim|Dotum|Batang|Gungsuh|Nanum|Noto Sans KR|Noto Serif KR|Noto Sans CJK|Apple SD|Pretendard|Spoqa|본고딕|본명조|KoPub|Source Han|D2Coding|Gothic|Mincho|Meiryo|SimSun|SimHei|YaHei|Yu Gothic|MS PGothic/i;
  const HANGUL = /[ᄀ-ᇿ㄰-㆏가-힯]/;
  // Latin-only fonts (Calibri, Cambria…) can't draw Hangul: keep the document's East-Asian font for those runs
  const fontOK = (ff, text) => !ff || KO_FONT.test(ff) || !HANGUL.test(text || '');
  const isBold = (w) => (parseInt(w, 10) || (w === 'bold' ? 700 : 400)) >= 600;

  const PAGE_SIZES = {
    A4: { w: 210, h: 297, label: 'A4 (210×297mm)' },
    A3: { w: 297, h: 420, label: 'A3 (297×420mm)' },
    B5: { w: 182, h: 257, label: 'B5 (182×257mm)' },
    Letter: { w: 215.9, h: 279.4, label: 'Letter (216×279mm)' },
    Legal: { w: 215.9, h: 355.6, label: 'Legal (216×356mm)' },
  };
  const MARGINS = {
    normal: { label: '보통 (위아래 25.4 · 좌우 25.4mm)', t: 25.4, b: 25.4, l: 25.4, r: 25.4 },
    narrow: { label: '좁게 (12.7mm)', t: 12.7, b: 12.7, l: 12.7, r: 12.7 },
    moderate: { label: '조금 좁게 (25.4 · 19.1mm)', t: 25.4, b: 25.4, l: 19.1, r: 19.1 },
    wide: { label: '넓게 (25.4 · 50.8mm)', t: 25.4, b: 25.4, l: 50.8, r: 50.8 },
    korean: { label: '공문서 (위 30 · 아래 15 · 좌우 20mm)', t: 30, b: 15, l: 20, r: 20 },
  };
  const SYMBOLS = '※ ○ ● ◎ □ ■ △ ▲ ▽ ▼ ◇ ◆ ☆ ★ ♤ ♠ ♡ ♥ ♧ ♣ → ← ↑ ↓ ↔ ⇒ ⇔ ① ② ③ ④ ⑤ ⑥ ⑦ ⑧ ⑨ ⑩ ㉮ ㉯ ㉰ ㈜ ℃ ℉ ㎜ ㎝ ㎞ ㎡ ㎏ ₩ $ € ¥ £ © ® ™ ± × ÷ ≠ ≤ ≥ ∞ ∴ ∵ · … 「 」 『 』 《 》 〈 〉 【 】 ㉠ ㉡ ㉢ ✓ ✔ ✗ ☎ ☞'.split(' ');

  /* ---------- export / print stylesheet ---------- */
  function docCSS(def, forPrint) {
    const f = OL.fontStack(def.font);
    return `
${forPrint ? `body{margin:0;font-family:${f};font-size:${def.size}pt;line-height:${def.lh};color:#000;-webkit-print-color-adjust:exact;print-color-adjust:exact}` : ''}
${forPrint ? '.doc' : ''} p{margin:0 0 ${def.after}pt}
${forPrint ? '.doc ' : ''}h1{font-size:16pt;font-weight:bold;margin:12pt 0 6pt}
${forPrint ? '.doc ' : ''}h2{font-size:14pt;font-weight:bold;margin:10pt 0 5pt}
${forPrint ? '.doc ' : ''}h3{font-size:12pt;font-weight:bold;margin:8pt 0 4pt}
${forPrint ? '.doc ' : ''}h4,h5,h6{font-size:${def.size}pt;font-weight:bold;margin:6pt 0 3pt}
${forPrint ? '.doc ' : ''}table{border-collapse:collapse}
${forPrint ? '.doc ' : ''}td,${forPrint ? '.doc ' : ''}th{padding:2pt 5pt;vertical-align:top}
${forPrint ? '.doc ' : ''}td p,${forPrint ? '.doc ' : ''}th p{margin:0}
${forPrint ? '.doc ' : ''}ul,${forPrint ? '.doc ' : ''}ol{margin:0 0 ${def.after}pt;padding-left:24pt}
${forPrint ? '.doc ' : ''}blockquote{margin:6pt 0 6pt 24pt;padding-left:8pt;border-left:3pt solid #bbb;color:#444}
${forPrint ? '.doc ' : ''}img{max-width:100%}
${forPrint ? '.doc ' : ''}a{color:#0563c1;text-decoration:underline}
`;
  }

  /* ---------- docx meta (styles / numbering / defaults) ---------- */
  async function readDocxMeta(zip) {
    const meta = { headings: {}, styleClass: {}, num: {}, defaults: null, pageNum: null };
    const parse = async (path) => { const f = zip.file(path); if (!f) return null; return new DOMParser().parseFromString(await f.async('string'), 'application/xml'); };
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const A = (el, n) => el && (el.getAttributeNS(W, n) || el.getAttribute('w:' + n));
    const kids = (el, n) => el ? Array.from(el.getElementsByTagNameNS(W, n)) : [];
    const kid = (el, n) => kids(el, n)[0] || null;
    // theme fonts
    let themeMinor = null;
    const theme = await parse('word/theme/theme1.xml');
    if (theme) {
      const minor = theme.getElementsByTagName('a:minorFont')[0];
      if (minor) {
        const hang = Array.from(minor.getElementsByTagName('a:font')).find((x) => x.getAttribute('script') === 'Hang');
        themeMinor = (hang && hang.getAttribute('typeface')) || (minor.getElementsByTagName('a:ea')[0] || {}).getAttribute?.('typeface') || (minor.getElementsByTagName('a:latin')[0] || {}).getAttribute?.('typeface') || null;
      }
    }
    const styles = await parse('word/styles.xml');
    if (styles) {
      const byId = {};
      kids(styles, 'style').forEach((s) => {
        const id = A(s, 'styleId');
        if (!id) return;
        const name = A(kid(s, 'name'), 'val') || '';
        const based = A(kid(s, 'basedOn'), 'val');
        const ol = A(kid(kid(s, 'pPr'), 'outlineLvl'), 'val');
        byId[id] = { id, name, based, ol: ol != null ? +ol : null, type: A(s, 'type'), isDefault: A(s, 'default') === '1', el: s };
        meta.styleClass[escapeClass(id)] = id;
      });
      const level = (id, d = 0) => {
        const s = byId[id];
        if (!s || d > 6) return 0;
        let m = /^heading\s*(\d)$/i.exec(s.name) || /^제목\s*(\d)$/.exec(s.name);
        if (m) return Math.min(6, +m[1]);
        if (/^title$/i.test(s.name)) return 1;
        if (s.ol != null && s.ol < 6 && s.type === 'paragraph' && !/toc|목차/i.test(s.name)) return s.ol + 1;
        return s.based ? level(s.based, d + 1) : 0;
      };
      for (const id in byId) if (byId[id].type === 'paragraph') { const l = level(id); if (l) meta.headings[id] = l; }
      // defaults
      const dd = kid(styles, 'docDefaults');
      const rpr = dd && kid(kid(dd, 'rPrDefault'), 'rPr');
      let font = null, size = null;
      const fontFrom = (rf) => { if (!rf) return null; return A(rf, 'eastAsia') || A(rf, 'ascii') || A(rf, 'hAnsi') || ((A(rf, 'eastAsiaTheme') || A(rf, 'asciiTheme')) ? themeMinor : null); };
      if (rpr) { font = fontFrom(kid(rpr, 'rFonts')); const sz = A(kid(rpr, 'sz'), 'val'); if (sz) size = +sz / 2; }
      const normal = Object.values(byId).find((s) => s.type === 'paragraph' && s.isDefault);
      if (normal) {
        const nr = kid(normal.el, 'rPr');
        if (nr) { const f2 = fontFrom(kid(nr, 'rFonts')); if (f2) font = f2; const sz = A(kid(nr, 'sz'), 'val'); if (sz) size = +sz / 2; }
      }
      meta.defaults = { font: font || themeMinor || '맑은 고딕', size: size || 10 };
    }
    const numbering = await parse('word/numbering.xml');
    if (numbering) {
      const abs = {};
      kids(numbering, 'abstractNum').forEach((an) => {
        const id = A(an, 'abstractNumId');
        const lv = {};
        Array.from(an.children).filter((c) => c.localName === 'lvl').forEach((l) => {
          lv[A(l, 'ilvl')] = { fmt: A(kid(l, 'numFmt'), 'val') || 'decimal', text: A(kid(l, 'lvlText'), 'val') || '', start: +(A(kid(l, 'start'), 'val') || 1) };
        });
        abs[id] = lv;
      });
      kids(numbering, 'num').forEach((n) => {
        const id = A(n, 'numId');
        const aid = A(kid(n, 'abstractNumId'), 'val');
        if (id != null && abs[aid]) meta.num[id] = abs[aid];
      });
    }
    // 첫 구역의 머리글·바닥글 종류(첫 페이지만 다르게 = titlePg)
    const hfType = {}; // 'word/header2.xml' -> 'first' | 'default' | 'even'
    let firstSect = '';
    try {
      const docXml = await zip.file('word/document.xml').async('string');
      firstSect = (/<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(docXml) || [''])[0];
      const relsXml = zip.file('word/_rels/document.xml.rels') ? await zip.file('word/_rels/document.xml.rels').async('string') : '';
      const rel = {};
      relsXml.replace(/<Relationship\b[^>]*>/g, (t) => { const id = /\bId="([^"]+)"/.exec(t), tg = /\bTarget="([^"]+)"/.exec(t); if (id && tg) rel[id[1]] = 'word/' + tg[1].replace(/^\/?word\//, '').replace(/^\//, ''); return t; });
      firstSect.replace(/<w:(header|footer)Reference\b[^>]*>/g, (t) => { const ty = /w:type="(\w+)"/.exec(t), id = /r:id="([^"]+)"/.exec(t); if (ty && id && rel[id[1]]) hfType[rel[id[1]]] = ty[1]; return t; });
    } catch (e) { /* 구역 정보 없음 */ }
    { const pm = /<w:pgMar\b[^>]*>/.exec(firstSect); if (pm) { const hv = /w:header="(\d+)"/.exec(pm[0]), fv = /w:footer="(\d+)"/.exec(pm[0]); if (hv) meta.hd = (+hv[1] / 1440) * 96; if (fv) meta.fd = (+fv[1] / 1440) * 96; } }
    meta.titlePg = /<w:titlePg\s*\/>|<w:titlePg\s+w:val="(1|true|on)"\s*\/>/.test(firstSect);
    const hasPage = (x) => /instrText[^>]*>\s*PAGE\b|w:instr="\s*PAGE\b/.test(x);
    // 일반 쪽(둘째 쪽부터)의 머리글·바닥글 문단: 첫 페이지만 다른 문서를 저장할 때 그대로 되살리기 위해 보관
    const parasOf = (x) => (x.match(/<w:p\b[\s\S]*?<\/w:p>/g) || []).filter((pp) => !hasPage(pp)).map((pp) => ({ t: (pp.match(/<w:t(?:\s[^>]*)?>[^<]*<\/w:t>/g) || []).map((t) => t.replace(/<[^>]+>/g, '')).join('').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&'), jc: ((/<w:jc w:val="(\w+)"/.exec(pp) || [])[1]) || '' }));
    meta.other = { header: [], footer: [], rich: false };
    meta.hasFirst = { header: Object.keys(hfType).some((k) => /header/.test(k) && hfType[k] === 'first'), footer: Object.keys(hfType).some((k) => /footer/.test(k) && hfType[k] === 'first') };
    meta.pageNumWhere = new Set();
    // page number fields in headers / footers
    for (const name of Object.keys(zip.files)) {
      const m = /^word\/(header|footer)\d*\.xml$/.exec(name);
      if (!m) continue;
      const x = await zip.file(name).async('string');
      if (meta.titlePg && hfType[name] === 'default') {
        meta.other[m[1]] = parasOf(x).filter((pp) => pp.t.trim());
        if (/<w:drawing\b|<w:pict\b|<w:tbl\b/.test(x)) meta.other.rich = true;
      }
      if (hasPage(x)) {
        const total = /NUMPAGES/.test(x);
        const jc = /<w:jc w:val="(right|end)"/.test(x) ? 'right' : /<w:jc w:val="(left|start)"/.test(x) ? 'left' : 'center';
        meta.pageNum = { pos: m[1] === 'header' ? 'top' : 'bottom', align: jc, fmt: total ? 'n/N' : /[-–]\s*<\/w:t>/.test(x) ? '-n-' : 'n' };
        meta.pageNumWhere.add(hfType[name] || 'default');
      }
    }
    return meta;
  }
  function escapeClass(c) { return c.replace(/[ .]+/g, '-').replace(/[&]+/g, 'and').toLowerCase(); }
  function listInfo(fmt, text) {
    const map = { decimal: 'decimal', decimalZero: 'decimal-leading-zero', lowerLetter: 'lower-alpha', upperLetter: 'upper-alpha', lowerRoman: 'lower-roman', upperRoman: 'upper-roman', ganada: 'hangul', chosung: 'hangul-consonant', koreanDigital: 'decimal', koreanCounting: 'korean-hangul-formal', decimalEnclosedCircle: 'decimal', decimalEnclosedParen: 'decimal', decimalFullWidth: 'decimal' };
    if (fmt === 'none') return null;
    if (fmt === 'bullet') {
      const ch = text || '';
      let type = 'disc';
      if (/^[o○◦]$/.test(ch) || ch === '') type = 'circle';
      else if (/^[■▪□§]$/.test(ch) || ch === '' || ch === '') type = 'square';
      return { tag: 'ul', type };
    }
    return { tag: 'ol', type: map[fmt] || 'decimal' };
  }

  /* ---------- normalizer: docx-preview DOM → clean editor HTML ---------- */
  class Normalizer {
    constructor(meta, tagDef, registerImage) {
      this.meta = meta; this.tagDef = tagDef; this.reg = registerImage;
      this.csCache = new Map();
    }
    cs(el) { let c = this.csCache.get(el); if (!c) { c = getComputedStyle(el); this.csCache.set(el, c); } return c; }
    headingTag(el) {
      for (const c of el.classList) {
        if (c.startsWith('olx_')) { const id = this.meta.styleClass[c.slice(4)]; const lv = id && this.meta.headings[id]; if (lv) return 'h' + lv; }
      }
      return null;
    }
    numOf(el) {
      for (const c of el.classList) {
        const m = /^olx-num-(.+)-(\d+)$/.exec(c);
        if (m) {
          const lv = this.meta.num[m[1]];
          const info = lv && lv[m[2]] ? listInfo(lv[m[2]].fmt, lv[m[2]].text) : { tag: 'ul', type: 'disc' };
          if (!info) return null;
          return { numId: m[1], lvl: +m[2], info, start: lv && lv[m[2]] ? lv[m[2]].start : 1 };
        }
      }
      return null;
    }
    baseOf(el) {
      const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      while (w.nextNode()) { const n = w.currentNode; if (n.nodeValue.trim() && n.parentElement && !n.parentElement.closest('.olx-tab-stop')) return this.cs(n.parentElement); }
      return this.cs(el);
    }
    blockStyle(el, tag, fcs) {
      const cs = this.cs(el), d = this.tagDef[tag] || this.tagDef.p;
      fcs = fcs || cs;
      const st = [];
      const ta = cs.textAlign;
      if (ta === 'center' || ta === 'right' || ta === 'justify' || ta === 'end') st.push('text-align:' + (ta === 'end' ? 'right' : ta));
      if (tag !== 'li') {
        const mt = pxv(cs.marginTop), mb = pxv(cs.marginBottom);
        if (Math.abs(mt - d.mt) > 0.7) st.push(`margin-top:${px2pt(mt)}pt`);
        if (Math.abs(mb - d.mb) > 0.7) st.push(`margin-bottom:${px2pt(mb)}pt`);
        const ml = pxv(cs.marginLeft) + pxv(cs.paddingLeft);
        if (ml > 0.7) st.push(`margin-left:${px2pt(ml)}pt`);
      }
      const ti = pxv(cs.textIndent);
      if (Math.abs(ti) > 0.7 && tag !== 'li') st.push(`text-indent:${px2pt(ti)}pt`);
      const lhRaw = el.style.lineHeight;
      if (lhRaw) {
        if (/^[\d.]+$/.test(lhRaw)) { const k = Math.round(parseFloat(lhRaw) * LH_FACTOR * 100) / 100; if (Math.abs(k - d.lh) > 0.03) st.push('line-height:' + k); }
        else if (/pt$/.test(lhRaw)) st.push('line-height:' + lhRaw);
      }
      const ff = firstFamily(fcs.fontFamily);
      if (ff && ff.toLowerCase() !== d.ff.toLowerCase() && fontOK(ff, el.textContent)) st.push(`font-family:'${ff}'`);
      const fs = px2pt(pxv(fcs.fontSize));
      if (Math.abs(fs - d.fs) >= 0.5) st.push(`font-size:${fs}pt`);
      const col = OL.rgbToHex(fcs.color);
      if (col && col !== d.color) st.push('color:' + col);
      if (isBold(fcs.fontWeight) !== d.bold) st.push('font-weight:' + (isBold(fcs.fontWeight) ? 'bold' : 'normal'));
      if ((fcs.fontStyle === 'italic') !== d.italic) st.push('font-style:' + fcs.fontStyle);
      const bg = OL.rgbToHex(cs.backgroundColor);
      if (bg && bg !== '#ffffff') st.push('background-color:' + bg);
      return st;
    }
    runStyle(el, base, text) {
      const cs = this.cs(el);
      const st = [];
      const ff = firstFamily(cs.fontFamily), bf = firstFamily(base.fontFamily);
      if (ff && ff.toLowerCase() !== bf.toLowerCase() && fontOK(ff, text)) st.push(`font-family:'${ff}'`);
      const fs = px2pt(pxv(cs.fontSize)), bfs = px2pt(pxv(base.fontSize));
      const va = cs.verticalAlign;
      if (va === 'super' || va === 'sub') st.push('vertical-align:' + va);
      else if (Math.abs(fs - bfs) >= 0.5) st.push(`font-size:${fs}pt`);
      if (isBold(cs.fontWeight) !== isBold(base.fontWeight)) st.push('font-weight:' + (isBold(cs.fontWeight) ? 'bold' : 'normal'));
      if ((cs.fontStyle === 'italic') !== (base.fontStyle === 'italic')) st.push('font-style:' + (cs.fontStyle === 'italic' ? 'italic' : 'normal'));
      const td = [];
      // text-decoration isn't inherited in computed style; walk ancestors up to the block
      let u = false, s = false;
      for (let p = el; p && p !== this.curBlock; p = p.parentElement) {
        const l = this.cs(p).textDecorationLine || '';
        if (l.includes('underline')) u = true;
        if (l.includes('line-through')) s = true;
      }
      if (u) td.push('underline');
      if (s) td.push('line-through');
      if (td.length) st.push('text-decoration:' + td.join(' '));
      const c = OL.rgbToHex(cs.color), bc = OL.rgbToHex(base.color);
      if (c && c !== bc) st.push('color:' + c);
      let bg = null;
      for (let p = el; p && p !== this.curBlock; p = p.parentElement) { const b = OL.rgbToHex(this.cs(p).backgroundColor); if (b) { bg = b; break; } }
      if (bg) st.push('background-color:' + bg);
      return st.join(';');
    }
    inline(node, base) {
      let out = '', buf = '', bufSt = '';
      const flush = () => { if (buf) out += bufSt ? `<span style="${bufSt}">${OL.esc(buf)}</span>` : OL.esc(buf); buf = ''; bufSt = ''; };
      const walk = (n) => {
        for (const c of n.childNodes) {
          if (c.nodeType === 3) {
            const t = c.nodeValue.replace(/[\r\n]+/g, '');
            if (!t) continue;
            const st = this.runStyle(c.parentElement, base, t);
            if (st !== bufSt) flush();
            bufSt = st; buf += t;
          } else if (c.nodeType === 1) {
            const tag = c.tagName;
            if (tag === 'BR') { flush(); out += '<br>'; }
            else if (tag === 'IMG') { flush(); out += this.img(c); }
            else if (tag === 'STYLE' || tag === 'SCRIPT') continue;
            else if (tag === 'A') {
              flush();
              const href = c.getAttribute('href') || '';
              const inner = this.inline(c, base);
              out += /^(https?:|mailto:)/i.test(href) ? `<a href="${OL.esc(href)}">${inner}</a>` : inner;
            } else if (c.classList && c.classList.contains('olx-tab-stop')) { buf += '    '; }
            else if (tag === 'svg' || tag === 'SVG') continue;
            else if (tag === 'DIV' && (c.style.display === 'inline-block' || !c.textContent.trim())) walk(c);
            else if (/^(P|DIV|TABLE|UL|OL|LI|H\d)$/.test(tag)) { flush(); const t = c.textContent.trim() ? this.inline(c, base) : ''; if (t) out += (out ? '<br>' : '') + t; }
            else walk(c);
          }
        }
      };
      walk(node);
      flush();
      return out;
    }
    img(c) {
      const src = c.getAttribute('src') || '';
      if (!src.startsWith('data:')) return '';
      const url = this.reg(src);
      const w = Math.round(c.width || pxv(c.style.width) || c.naturalWidth || 0);
      const hh = Math.round(c.height || pxv(c.style.height) || c.naturalHeight || 0);
      return `<img src="${url}"${w ? ` style="width:${w}px;height:${hh}px"` : ''}>`;
    }
    block(el) {
      const tag = this.headingTag(el) || 'p';
      this.curBlock = el;
      const base = this.baseOf(el);
      const st = this.blockStyle(el, tag, base);
      const inner = this.inline(el, base);
      return `<${tag}${st.length ? ` style="${st.join(';')}"` : ''}>${inner || '<br>'}</${tag}>`;
    }
    list(items) {
      let html = '';
      const stack = [];
      for (const it of items) {
        const { lvl, info } = it.num;
        while (stack.length && stack[stack.length - 1].lvl > lvl) html += '</li></' + stack.pop().tag + '>';
        let top = stack[stack.length - 1];
        if (top && top.lvl === lvl) {
          if (top.tag === info.tag && top.type === info.type) html += '</li>';
          else { html += '</li></' + stack.pop().tag + '>'; }
        }
        top = stack[stack.length - 1];
        if (!top || top.lvl < lvl) {
          const startAttr = info.tag === 'ol' && it.num.start > 1 ? ` start="${it.num.start}"` : '';
          const lst = info.type && info.type !== (info.tag === 'ul' ? 'disc' : 'decimal') ? ` style="list-style-type:${info.type}"` : '';
          html += `<${info.tag}${startAttr}${lst}>`;
          stack.push({ tag: info.tag, type: info.type, lvl });
        }
        this.curBlock = it.el;
        const base = this.baseOf(it.el);
        const st = this.blockStyle(it.el, 'li', base);
        html += `<li${st.length ? ` style="${st.join(';')}"` : ''}>` + (this.inline(it.el, base) || '<br>');
      }
      while (stack.length) html += '</li></' + stack.pop().tag + '>';
      return html;
    }
    table(t) {
      const cs = this.cs(t);
      const st = ['border-collapse:collapse'];
      const tw = cssLen(t.style.width, t.offsetWidth);
      if (tw) st.push(`width:${tw}`);
      if (cs.marginLeft && pxv(cs.marginLeft) > 1) st.push(`margin-left:${Math.round(pxv(cs.marginLeft))}px`);
      if (cs.marginLeft === 'auto' && cs.marginRight === 'auto') st.push('margin-left:auto;margin-right:auto');
      let html = `<table style="${st.join(';')}">`;
      const cols = t.querySelectorAll(':scope > colgroup > col');
      if (cols.length) { html += '<colgroup>' + Array.from(cols).map((c) => `<col style="width:${cssLen(c.style.width, c.offsetWidth) || 'auto'}">`).join('') + '</colgroup>'; }
      html += '<tbody>';
      for (const tr of t.rows) {
        const rh = pxv(tr.style.height);
        html += `<tr${rh ? ` style="height:${Math.round(rh)}px"` : ''}>`;
        for (const td of tr.cells) {
          if (td.style.display === 'none') continue; // 세로 병합(vMerge)으로 가려진 칸
          const c = this.cs(td);
          const s = [];
          ['Top', 'Right', 'Bottom', 'Left'].forEach((side) => {
            const w = pxv(c['border' + side + 'Width']), sty = c['border' + side + 'Style'], col = OL.rgbToHex(c['border' + side + 'Color']) || '#000000';
            if (!w || sty === 'none' || sty === 'hidden') s.push(`border-${side.toLowerCase()}:none`);
            else s.push(`border-${side.toLowerCase()}:${Math.max(1, Math.round(w))}px ${sty} ${col}`);
          });
          const bg = OL.rgbToHex(c.backgroundColor);
          if (bg) s.push('background-color:' + bg);
          if (c.verticalAlign === 'middle' || c.verticalAlign === 'bottom') s.push('vertical-align:' + c.verticalAlign);
          const w = cssLen(td.style.width);
          if (w) s.push(`width:${w}`);
          const attrs = (td.colSpan > 1 ? ` colspan="${td.colSpan}"` : '') + (td.rowSpan > 1 ? ` rowspan="${td.rowSpan}"` : '');
          const inner = this.blocks(td.children);
          html += `<td${attrs} style="${s.join(';')}">${inner || '<p><br></p>'}</td>`;
        }
        html += '</tr>';
      }
      return html + '</tbody></table>';
    }
    blocks(list) {
      let out = '';
      let lb = [];
      const flush = () => { if (lb.length) { out += this.list(lb); lb = []; } };
      for (const el of Array.from(list)) {
        const tag = el.tagName;
        if (tag === 'P' || /^H\d$/.test(tag)) {
          const num = this.numOf(el);
          if (num) { lb.push({ el, num }); continue; }
          flush(); out += this.block(el);
        } else if (tag === 'TABLE') { flush(); out += this.table(el); }
        else if (tag === 'STYLE' || tag === 'SCRIPT' || tag === 'HEADER' || tag === 'FOOTER') continue;
        else if (tag === 'OL' && el.className && /footnote|endnote/.test(el.className)) continue;
        else if (tag === 'DIV' || tag === 'ARTICLE' || tag === 'SECTION' || tag === 'TBODY') { flush(); out += this.blocks(el.children); }
        else { flush(); this.curBlock = el; const inner = this.inline(el, this.baseOf(el)); if (inner.replace(/<br>/g, '').trim()) out += `<p>${inner}</p>`; }
      }
      flush();
      return out;
    }
  }

  /* ---------- clipboard sanitizer ---------- */
  const ALLOWED = new Set(['P', 'BR', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'DEL', 'INS', 'SUB', 'SUP', 'SPAN', 'A', 'UL', 'OL', 'LI', 'TABLE', 'THEAD', 'TBODY', 'TFOOT', 'TR', 'TD', 'TH', 'COLGROUP', 'COL', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'IMG', 'BLOCKQUOTE', 'HR', 'CAPTION', 'PRE', 'CODE']);
  const STYLE_OK = ['font-family', 'font-size', 'font-weight', 'font-style', 'text-decoration', 'text-decoration-line', 'color', 'background-color', 'text-align', 'margin-left', 'text-indent', 'line-height', 'vertical-align', 'width', 'height', 'border', 'border-top', 'border-right', 'border-bottom', 'border-left', 'border-collapse', 'list-style-type'];
  function sanitize(html, reg) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const out = doc.body;
    const walk = (el) => {
      for (const c of Array.from(el.childNodes)) {
        if (c.nodeType === 8) { c.remove(); continue; }
        if (c.nodeType !== 1) continue;
        let tag = c.tagName;
        if (tag === 'STYLE' || tag === 'SCRIPT' || tag === 'META' || tag === 'LINK' || tag === 'TITLE' || tag === 'IFRAME' || tag === 'OBJECT' || tag === 'svg') { c.remove(); continue; }
        if (tag === 'DIV' || tag === 'SECTION' || tag === 'ARTICLE') {
          if (Array.from(c.children).some((k) => /^(P|DIV|TABLE|UL|OL|H\d|BLOCKQUOTE)$/.test(k.tagName))) { walk(c); c.replaceWith(...c.childNodes); continue; }
          const p = doc.createElement('p'); p.setAttribute('style', c.getAttribute('style') || ''); p.append(...c.childNodes); c.replaceWith(p); walk(p); cleanAttrs(p); continue;
        }
        if (tag === 'FONT') { const s = doc.createElement('span'); if (c.color) s.style.color = c.color; if (c.face) s.style.fontFamily = c.face; s.append(...c.childNodes); c.replaceWith(s); walk(s); cleanAttrs(s); continue; }
        if (!ALLOWED.has(tag)) { walk(c); c.replaceWith(...c.childNodes); continue; }
        if (tag === 'IMG') {
          const src = c.getAttribute('src') || '';
          if (src.startsWith('data:image/')) c.setAttribute('src', reg(src));
          else if (!src.startsWith('blob:')) { c.remove(); continue; }
        }
        cleanAttrs(c);
        walk(c);
      }
    };
    function cleanAttrs(c) {
      const keep = {};
      if (c.tagName === 'A') keep.href = /^(https?:|mailto:)/i.test(c.getAttribute('href') || '') ? c.getAttribute('href') : null;
      if (c.tagName === 'IMG') keep.src = c.getAttribute('src');
      if (c.tagName === 'TD' || c.tagName === 'TH') { keep.colspan = c.getAttribute('colspan'); keep.rowspan = c.getAttribute('rowspan'); }
      if (c.tagName === 'OL') keep.start = c.getAttribute('start');
      const st = [];
      const s = c.style;
      STYLE_OK.forEach((p) => { const v = s.getPropertyValue(p); if (v && !/mso|var\(/i.test(v)) st.push(p + ':' + v); });
      for (const a of Array.from(c.attributes)) c.removeAttribute(a.name);
      for (const k in keep) if (keep[k]) c.setAttribute(k, keep[k]);
      if (st.length) c.setAttribute('style', st.join(';'));
    }
    walk(out);
    return out.innerHTML;
  }

  /* ---------- selection bookmark helpers ---------- */
  function nodePath(root, node) {
    const path = [];
    while (node && node !== root) { const p = node.parentNode; if (!p) return null; path.unshift(Array.prototype.indexOf.call(p.childNodes, node)); node = p; }
    return node === root ? path : null;
  }
  function nodeAt(root, path) {
    let n = root;
    for (const i of path) { if (!n.childNodes[i]) return null; n = n.childNodes[i]; }
    return n;
  }

  /* ================= Word editor ================= */
  class WordEditor {
    constructor(tab) {
      this.type = 'word';
      this.tab = tab;
      this.images = new Map();
      const pageSize = OL.settings.get('wordPage', 'A4');
      const ps = PAGE_SIZES[pageSize] || PAGE_SIZES.A4;
      this.page = { size: pageSize, w: ps.w * MM, h: ps.h * MM, mt: 25.4 * MM, mb: 25.4 * MM, ml: 25.4 * MM, mr: 25.4 * MM, hd: 12.7 * MM, fd: 12.7 * MM, landscape: false };
      this.def = { font: OL.settings.get('wordFont', '맑은 고딕'), size: +OL.settings.get('wordSize', 10), lh: 1.6, after: 6 };
      this.hf = { header: false, footer: false, pageNum: null };
      this.zoom = 1;
      this.build();
      this.undoStack = []; this.redoStack = []; this.cur = null;
      this.recordSoon = OL.debounce(() => this.record(), 450);
    }

    /* ----- DOM ----- */
    build() {
      this.el = h('div', { class: 'doc-view word-view' });
      this.thumbPane = h('aside', { class: 'wv-thumbs', hidden: true, 'aria-label': '쪽 미리보기' });
      this.outlinePane = h('aside', { class: 'wv-outline', hidden: true });
      this.scroll = h('div', { class: 'wv-scroll' });
      this.pagesEl = h('div', { class: 'wv-pages' });
      this.pageEl = h('div', { class: 'wv-page' });
      this.headerEl = h('div', { class: 'wv-hf wv-header ol-doc', contenteditable: 'true', 'data-ph': '머리글 입력', spellcheck: 'false', hidden: true });
      this.body = h('div', { class: 'wv-body ol-doc', contenteditable: 'true', spellcheck: 'false', 'data-ph': '내용을 입력하세요' });
      this.footerEl = h('div', { class: 'wv-hf wv-footer ol-doc', contenteditable: 'true', 'data-ph': '바닥글 입력', spellcheck: 'false', hidden: true });
      this.pnEl = h('div', { class: 'wv-pn', hidden: true });
      this.guides = h('div', { class: 'wv-guides' });
      this.imgBox = h('div', { class: 'wv-imgbox', hidden: true }, h('i', { class: 'nw' }), h('i', { class: 'ne' }), h('i', { class: 'sw' }), h('i', { class: 'se' }));
      this.hfNote = h('div', { class: 'wv-hfnote', hidden: true, title: 'Word의 "첫 페이지를 다르게" 설정입니다. [삽입] → 머리글/바닥글 → [첫 페이지만]으로 바꿀 수 있습니다.' });
      this.pageEl.append(this.headerEl, this.hfNote, this.body, this.footerEl, this.pnEl, this.guides, this.imgBox);
      this.pagesEl.appendChild(this.pageEl);
      this.scroll.appendChild(this.pagesEl);
      this.el.append(this.thumbPane, this.outlinePane, this.scroll);
      this.body.innerHTML = '<p><br></p>';
      this.active = this.body;
      this.initThumbs();
      this.applyPage();
      this.bind();
    }
    applyPage() {
      const p = this.page, s = this.pageEl.style;
      s.width = p.w + 'px';
      s.minHeight = p.h + 'px';
      s.padding = `${p.mt}px ${p.mr}px ${p.mb}px ${p.ml}px`;
      [this.body, this.headerEl, this.footerEl].forEach((e) => {
        e.style.setProperty('--doc-font', OL.fontStack(this.def.font));
        e.style.setProperty('--doc-size', this.def.size + 'pt');
        e.style.setProperty('--doc-lh', this.def.lh);
        e.style.setProperty('--doc-after', this.def.after + 'pt');
      });
      this.headerEl.style.top = p.hd + 'px'; this.headerEl.style.left = p.ml + 'px'; this.headerEl.style.right = p.mr + 'px';
      this.footerEl.style.bottom = p.fd + 'px'; this.footerEl.style.left = p.ml + 'px'; this.footerEl.style.right = p.mr + 'px';
      this.updateHF();
      this.layoutSoon();
    }
    contentWidth() { return this.page.w - this.page.ml - this.page.mr; }
    otherText(kind) { const o = this.hf.other && this.hf.other[kind]; return o ? o.map((x) => x.t).filter((t) => t.trim()).join(' / ') : ''; }
    updateHF() {
      this.headerEl.hidden = !this.hf.header;
      this.footerEl.hidden = !this.hf.footer;
      const fo = !!this.hf.firstOnly && (this.hf.header || this.otherText('header'));
      this.hfNote.hidden = !fo;
      if (fo) {
        const rest = this.otherText('header');
        this.hfNote.textContent = (this.hf.header ? '첫 페이지 머리글' : '첫 페이지 머리글 없음') + ' · 둘째 쪽부터: ' + (rest ? (rest.length > 40 ? rest.slice(0, 40) + '…' : rest) : '없음');
        this.hfNote.style.left = this.page.ml + 'px';
        this.hfNote.style.top = Math.max(2, this.page.hd - 20) + 'px';
      }
      const pn = this.hf.pageNum;
      this.pnEl.hidden = !pn;
      if (pn) {
        const fmt = pn.fmt === '-n-' ? '- 1 -' : pn.fmt === 'n/N' ? '1 / N' : '1';
        this.pnEl.textContent = fmt;
        this.pnEl.title = '쪽 번호 (인쇄·저장 시 실제 번호로 표시)';
        this.pnEl.style.textAlign = pn.align;
        this.pnEl.style.left = this.page.ml + 'px'; this.pnEl.style.right = this.page.mr + 'px';
        if (pn.pos === 'top') { this.pnEl.style.top = Math.max(8, this.page.hd - 18) + 'px'; this.pnEl.style.bottom = ''; }
        else { this.pnEl.style.bottom = Math.max(8, this.page.fd - 18) + 'px'; this.pnEl.style.top = ''; }
      }
    }
    layoutSoon() { if (!this._lay) this._lay = OL.raf(() => this.layout()); this._lay(); }
    /** Word처럼 머리글/바닥글이 여백보다 크면 본문을 그만큼 밀어냄 */
    effMargins() {
      const p = this.page;
      const hh = this.hf.header && !this.headerEl.hidden ? this.headerEl.offsetHeight : 0;
      const fh = this.hf.footer && !this.footerEl.hidden ? this.footerEl.offsetHeight : 0;
      const mt = Math.max(p.mt, hh ? p.hd + hh + 6 : 0), mb = Math.max(p.mb, fh ? p.fd + fh + 6 : 0);
      if (!this.hf.firstOnly) return { mt, mb, mtRest: mt };
      // 둘째 쪽부터는 보관한 일반 머리글(대개 비어 있음) 기준
      const lines = this.hf.other && this.hf.other.header ? this.hf.other.header.length : 0;
      const lineH = this.def.size * (96 / 72) * this.def.lh;
      return { mt, mb, mtRest: Math.max(p.mt, lines ? p.hd + lines * lineH + 6 : 0) };
    }
    layout(sync) {
      const p = this.page;
      const { mt, mb } = (this.eff = this.effMargins());
      this.pageEl.style.paddingTop = mt + 'px';
      this.pageEl.style.paddingBottom = mb + 'px';
      const bh = this.body.offsetHeight;
      this.pageEl.style.minHeight = Math.max(p.h, mt + bh + mb) + 'px';
      // 쪽 구분선은 모든 줄 위치를 재므로, 입력 중에는 잠깐 멈췄을 때 계산
      clearTimeout(this._pgT);
      if (sync || !this._pgReady) { this._pgReady = this.paginate() !== false; } else this._pgT = setTimeout(() => this.paginate(), 180);
      this.positionImgBox();
      if (!this.outlinePane.hidden) this.renderOutline();
      OL.emit('status');
    }

    paginate() {
      if (!this.el.isConnected || !this.el.offsetParent) return false;
      const p = this.page, { mt, mb, mtRest } = this.eff || this.effMargins();
      const breaks = this.pageBreaks(p.h - mt - mb, p.h - mtRest - mb);
      this.pageCount = breaks.length + 1;
      this.breaks = breaks;
      this._pgVer = (this._pgVer || 0) + 1;
      if (!this.thumbPane.hidden) { if (this.thSlots.length) this.thumbsSoon(); else this.renderThumbs(); }
      this.guides.innerHTML = breaks.map((b, k) => `<div class="wv-guide" style="top:${(mt + b.line).toFixed(1)}px"><span>${k + 2}쪽</span></div>`).join('');
      OL.emit('status');
    }
    /**
     * 쪽 나눔 위치 계산 (Word처럼): 줄은 둘로 나뉘지 않으므로 쪽 경계에 걸친 줄은 다음 쪽으로 넘기고,
     * 직접 넣은 페이지 나누기도 반영. 반환값 y = 다음 쪽이 시작하는 본문 기준 위치, line = 구분선을 그릴 위치(줄 사이)
     */
    pageBreaks(H1, H) {
      // 기준점은 쪽의 본문 영역 맨 위(위 여백 끝). 본문 상자 위치를 쓰면 첫 문단 위 여백(예: 제목의
      // margin-top)이 본문 상자 밖으로 밀려 나간 만큼 구분선이 위로 어긋나 글자를 가로지름
      const z = this.zoom || 1, mt = (this.eff || this.effMargins()).mt;
      const top0 = this.guides.getBoundingClientRect().top + mt * z;
      const total = (this.body.getBoundingClientRect().bottom - top0) / z;
      const bands = [];
      const add = (r) => { if (r.height > 0.5 && r.width > 0) bands.push([(r.top - top0) / z, (r.bottom - top0) / z]); };
      const rg = document.createRange();
      // 글자 상자는 줄 상자보다 반행간만큼 작음 → 줄 상자로 넓혀 잼(인쇄는 줄 상자 단위로 쪽을 나눔)
      const lhs = new Map();
      const lead = (n, q) => { const el = n.parentElement; let lh = lhs.get(el); if (lh === undefined) { lh = el ? parseFloat(getComputedStyle(el).lineHeight) : NaN; lhs.set(el, lh); } return isFinite(lh) ? Math.max(0, (lh * z - q.height) / 2) : 0; };
      const tw = document.createTreeWalker(this.body, NodeFilter.SHOW_TEXT);
      for (let n = tw.nextNode(); n; n = tw.nextNode()) {
        if (!n.nodeValue.trim()) continue;
        rg.selectNodeContents(n);
        for (const r of rg.getClientRects()) { const d = lead(n, r); add({ top: r.top - d, bottom: r.bottom + d, height: r.height + 2 * d, width: r.width }); }
      }
      this.body.querySelectorAll('img,hr,p,h1,h2,h3,h4,h5,h6,li').forEach((el) => { if (el.tagName === 'IMG' || el.tagName === 'HR' || (!el.textContent.trim() && !el.querySelector('img,table'))) add(el.getBoundingClientRect()); });
      bands.sort((a, b) => a[0] - b[0]);
      const m = []; // 겹치는 줄(같은 줄의 여러 글자 조각, 표의 나란한 칸)을 하나로
      for (const b of bands) { const l = m[m.length - 1]; if (l && b[0] < l[1] - 1) l[1] = Math.max(l[1], b[1]); else m.push([b[0], b[1]]); }
      // 강제 쪽 나누기: 다음 쪽은 나누기 표시(위아래 여백 포함) 뒤 다음 문단의 여백 위치부터(인쇄에는 표시가 없음)
      const forced = Array.from(this.body.querySelectorAll('.ol-pagebreak')).map((el) => {
        const r = el.getBoundingClientRect();
        let end = (r.bottom - top0) / z;
        const nx = el.nextElementSibling;
        if (nx && !nx.classList.contains('ol-pagebreak')) end = Math.max(end, (nx.getBoundingClientRect().top - top0) / z - (parseFloat(getComputedStyle(nx).marginTop) || 0));
        return [(r.top - top0) / z, end];
      });
      // 문단(표 밖)마다 줄 위치: 첫 줄·끝 줄만 홀로 남지 않게(Word 기본값), 제목은 다음 문단과 함께
      const blocks = [];
      Array.from(this.body.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li')).forEach((el) => {
        if (el.closest('table') || el.querySelector('p,li')) return;
        const r = el.getBoundingClientRect();
        const lines = [];
        const w2 = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
        for (let n = w2.nextNode(); n; n = w2.nextNode()) { if (!n.nodeValue.trim()) continue; rg.selectNodeContents(n); for (const q of rg.getClientRects()) { const t = (q.top - lead(n, q) - top0) / z; if (q.height > 0.5 && !lines.some((x) => Math.abs(x - t) < 2)) lines.push(t); } }
        lines.sort((a, b) => a - b);
        blocks.push({ top: (r.top - top0) / z, bottom: (r.bottom - top0) / z, lines, head: /^H[1-6]$/.test(el.tagName) });
      });
      const blockAt = (y) => blocks.find((b) => b.lines.length && b.lines[0] < y && b.bottom > y);
      const adjust = (y, start) => {
        const b = blockAt(y);
        if (b) {
          const before = b.lines.filter((t) => t < y - 0.5).length, after = b.lines.length - before;
          if (before === 1 && b.lines[0] > start + 1) y = b.lines[0]; // 첫 줄만 남으면 문단째 넘김
          else if (after === 1 && before >= 3) y = b.lines[before - 1]; // 끝 줄만 넘어가면 한 줄 더 넘김
        }
        // 바로 앞이 제목이면 제목도 함께 넘김
        for (let k = blocks.length - 1; k >= 0; k--) {
          const c = blocks[k];
          if (c.bottom > y + 0.5) continue;
          if (c.head && c.lines.length && c.top > start + 1 && y - c.bottom < 40) y = Math.min(y, c.lines[0]);
          break;
        }
        return y;
      };
      const out = [];
      let start = 0, cap = H1, i = 0, f = 0;
      while (start < total - 1 && out.length < 3000 && cap > 20) {
        const limit = start + cap;
        while (f < forced.length && forced[f][1] <= start + 0.5) f++;
        if (f < forced.length && forced[f][0] < limit) { const y = forced[f][1]; out.push({ y, line: y }); start = y; cap = H; f++; continue; }
        if (limit >= total - 0.5) break;
        while (i < m.length && m[i][1] <= limit + 0.05) i++; // 인쇄(Chrome)처럼 줄이 쪽 아래를 조금이라도 넘으면 다음 쪽으로
        let y = limit;
        if (i < m.length && m[i][0] < limit && m[i][0] > start + 1) y = m[i][0]; // 걸친 줄은 통째로 다음 쪽으로
        else if (i < m.length && m[i][0] >= limit) y = m[i][0]; // 문단 사이 여백에서 나뉘면 다음 쪽은 다음 줄부터(여백은 버림, 인쇄와 같게)
        y = adjust(y, start);
        // 경계 뒤에 남은 것이 여백뿐이면(다음 내용이 없거나 강제 쪽 나누기 뒤에서 시작) 빈 쪽을 만들지 않음
        let k = i; while (k < m.length && m[k][1] <= y + 0.5) k++;
        if (k >= m.length && !(f < forced.length)) break;
        if (f < forced.length && (k >= m.length || forced[f][0] <= m[k][0] + 0.5)) { const fy = forced[f][1]; out.push({ y: fy, line: fy }); start = fy; cap = H; f++; continue; }
        let j = i; while (j > 0 && m[j - 1][0] >= y - 0.5) j--;
        const prev = j > 0 ? Math.min(m[j - 1][1], y) : y;
        out.push({ y, line: y > prev ? (prev + y) / 2 : y });
        start = y; cap = H;
      }
      return out;
    }

    /* ----- events ----- */
    bind() {
      const eds = [this.body, this.headerEl, this.footerEl];
      eds.forEach((ed) => {
        ed.addEventListener('focus', () => { this.active = ed; try { document.execCommand('styleWithCSS', false, true); document.execCommand('defaultParagraphSeparator', false, 'p'); } catch (e) {} });
        ed.addEventListener('input', (e) => this.onInput(e));
        ed.addEventListener('load', () => this.layoutSoon(), true); // 그림이 늦게 뜨면 높이 다시 계산
        ed.addEventListener('beforeinput', (e) => {
          if (e.inputType === 'historyUndo') { e.preventDefault(); this.undo(); }
          else if (e.inputType === 'historyRedo') { e.preventDefault(); this.redo(); }
        });
        ed.addEventListener('keydown', (e) => this.onKey(e));
        ed.addEventListener('paste', (e) => this.onPaste(e));
        ed.addEventListener('drop', (e) => this.onDrop(e));
      });
      this.body.addEventListener('click', (e) => {
        const img = e.target.closest('img');
        this.selectImage(img && this.body.contains(img) ? img : null);
        const a = e.target.closest('a[href]');
        if (a && (e.ctrlKey || e.metaKey)) { e.preventDefault(); OL.openExternal(a.href); }
      });
      this.body.addEventListener('contextmenu', (e) => this.onContext(e));
      document.addEventListener('selectionchange', () => { if (this.isActive()) this.selChangedSoon(); });
      this.selChangedSoon = OL.raf(() => OL.emit('ribbon-state'));
      new ResizeObserver(() => this.layoutSoon()).observe(this.body);
      this.scroll.addEventListener('wheel', (e) => {
        if (e.ctrlKey) { e.preventDefault(); this.setZoom(this.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1)); OL.emit('status'); }
      }, { passive: false });
      this.scroll.addEventListener('mousedown', (e) => {
        if (e.target === this.scroll || e.target === this.pagesEl) { e.preventDefault(); this.focusEnd(); }
      });
      // image resize handles
      this.imgBox.addEventListener('mousedown', (e) => {
        const hd = e.target.tagName === 'I' ? e.target.className : null;
        if (!hd || !this.selImg) return;
        e.preventDefault();
        const img = this.selImg, sx = e.clientX, w0 = img.offsetWidth, h0 = img.offsetHeight, ratio = h0 / w0;
        const dir = hd.includes('w') ? -1 : 1;
        this.record();
        const mv = (ev) => {
          const w = Math.max(20, Math.min(this.contentWidth(), w0 + (dir * (ev.clientX - sx)) / this.zoom));
          img.style.width = Math.round(w) + 'px';
          img.style.height = Math.round(w * ratio) + 'px';
          this.positionImgBox();
        };
        const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); this.changed(); };
        document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
      });
    }
    isActive() { return this.tab && OL.app && OL.app.activeTab() === this.tab; }
    focus() { (this.active || this.body).focus({ preventScroll: true }); }
    focusEnd() {
      this.body.focus();
      const r = document.createRange(); r.selectNodeContents(this.body); r.collapse(false);
      const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    }
    onInput(e) {
      if (this.pendingSize) this.fixSizeSpans();
      if (this.body.innerHTML === '' || this.body.innerHTML === '<br>') this.body.innerHTML = '<p><br></p>';
      this.recordSoon();
      this.markDirty();
      this.layoutSoon();
    }
    markDirty() { if (this.tab) OL.app.setDirty(this.tab, true); }
    changed() { this.record(); this.markDirty(); this.layoutSoon(); OL.emit('ribbon-state'); }

    /* ----- undo ----- */
    snapshot() {
      const sel = getSelection();
      let bm = null;
      if (sel.rangeCount) {
        const r = sel.getRangeAt(0);
        const ed = [this.body, this.headerEl, this.footerEl].find((x) => x.contains(r.startContainer));
        if (ed) bm = { ed: ed === this.body ? 0 : ed === this.headerEl ? 1 : 2, s: nodePath(ed, r.startContainer), so: r.startOffset, e: nodePath(ed, r.endContainer), eo: r.endOffset };
      }
      return { b: this.body.innerHTML, h: this.headerEl.innerHTML, f: this.footerEl.innerHTML, bm };
    }
    restore(s) {
      this.body.innerHTML = s.b; this.headerEl.innerHTML = s.h; this.footerEl.innerHTML = s.f;
      if (s.bm) {
        const ed = [this.body, this.headerEl, this.footerEl][s.bm.ed];
        const sn = s.bm.s && nodeAt(ed, s.bm.s), en = s.bm.e && nodeAt(ed, s.bm.e);
        if (sn && en) {
          try {
            ed.focus({ preventScroll: true });
            const r = document.createRange();
            r.setStart(sn, Math.min(s.bm.so, sn.nodeType === 3 ? sn.length : sn.childNodes.length));
            r.setEnd(en, Math.min(s.bm.eo, en.nodeType === 3 ? en.length : en.childNodes.length));
            const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
            const rect = r.getBoundingClientRect(), sr = this.scroll.getBoundingClientRect();
            if (rect.top < sr.top || rect.bottom > sr.bottom) this.scroll.scrollTop += rect.top - sr.top - sr.height / 3;
          } catch (e) {}
        }
      }
      this.selectImage(null);
      this.layoutSoon();
    }
    resetUndo() { this.undoStack = []; this.redoStack = []; this.cur = this.snapshot(); }
    record() {
      this.recordSoon.cancel();
      const s = this.snapshot();
      if (this.cur && s.b === this.cur.b && s.h === this.cur.h && s.f === this.cur.f) { this.cur.bm = s.bm; return; }
      if (this.cur) this.undoStack.push(this.cur);
      if (this.undoStack.length > 300) this.undoStack.shift();
      this.cur = s; this.redoStack = [];
    }
    undo() {
      this.record();
      if (!this.undoStack.length) return;
      this.redoStack.push(this.cur);
      this.cur = this.undoStack.pop();
      this.restore(this.cur);
      this.markDirty(); OL.emit('ribbon-state');
    }
    redo() {
      this.record();
      if (!this.redoStack.length) return;
      this.undoStack.push(this.cur);
      this.cur = this.redoStack.pop();
      this.restore(this.cur);
      this.markDirty(); OL.emit('ribbon-state');
    }

    /* ----- selection helpers ----- */
    range() {
      const s = getSelection();
      if (!s.rangeCount) return null;
      const r = s.getRangeAt(0);
      const ed = [this.body, this.headerEl, this.footerEl].find((x) => x.contains(r.commonAncestorContainer));
      return ed ? r : null;
    }
    saveSel() { const r = this.range(); return r ? r.cloneRange() : null; }
    restoreSel(r) {
      if (!r) return;
      const ed = [this.body, this.headerEl, this.footerEl].find((x) => x.contains(r.commonAncestorContainer)) || this.body;
      ed.focus({ preventScroll: true });
      const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    }
    ensureSel() {
      if (!this.range()) {
        if (this._lastRange) this.restoreSel(this._lastRange); else this.focusEnd();
      }
    }
    blockOf(node) {
      const ed = this.active || this.body;
      for (let n = node && (node.nodeType === 3 ? node.parentNode : node); n && n !== ed; n = n.parentNode) {
        if (/^(P|H[1-6]|LI|BLOCKQUOTE|PRE|DIV|TD|TH)$/.test(n.tagName) && !n.classList.contains('ol-pagebreak')) return n;
      }
      return null;
    }
    selectedBlocks() {
      const r = this.range();
      if (!r) return [];
      const ed = [this.body, this.headerEl, this.footerEl].find((x) => x.contains(r.commonAncestorContainer));
      let blocks = OL.$$('p,h1,h2,h3,h4,h5,h6,li,blockquote,pre', ed).filter((b) => r.intersectsNode(b));
      blocks = blocks.filter((b) => !blocks.some((o) => o !== b && b.contains(o)));
      if (!blocks.length) {
        document.execCommand('formatBlock', false, 'p');
        const b = this.blockOf(this.range().startContainer);
        return b ? [b] : [];
      }
      return blocks;
    }
    exec(cmd, val) {
      this.ensureSel();
      this.record();
      try { document.execCommand('styleWithCSS', false, true); } catch (e) {}
      document.execCommand(cmd, false, val);
      this.changed();
    }

    /* ----- formatting commands ----- */
    setFont(name) { if (!name) return; this.exec('fontName', name); }
    setSize(pt) {
      pt = parseFloat(pt);
      if (!pt || pt < 1 || pt > 400) return;
      this.ensureSel();
      this.record();
      this.pendingSize = pt;
      document.execCommand('styleWithCSS', false, true);
      document.execCommand('fontSize', false, '7');
      this.fixSizeSpans();
      this.changed();
    }
    fixSizeSpans() {
      const pt = this.pendingSize;
      if (!pt) return;
      [this.body, this.headerEl, this.footerEl].forEach((ed) => {
        ed.querySelectorAll('span[style*="xxx-large"], font[size="7"]').forEach((s) => {
          if (s.tagName === 'FONT') { const sp = document.createElement('span'); sp.append(...s.childNodes); s.replaceWith(sp); sp.style.fontSize = pt + 'pt'; }
          else s.style.fontSize = pt + 'pt';
        });
      });
    }
    growFont(d) {
      const cur = parseFloat(this.state().size) || this.def.size;
      const list = OL.SIZES;
      let next = d > 0 ? list.find((x) => x > cur) : [...list].reverse().find((x) => x < cur);
      if (next) this.setSize(next);
    }
    setColor(c) { this.exec('foreColor', c === 'auto' ? '#000000' : c); }
    setHighlight(c) {
      if (c === 'none') { this.ensureSel(); this.record(); document.execCommand('hiliteColor', false, 'transparent'); this.cleanTransparent(); this.changed(); return; }
      this.exec('hiliteColor', c);
    }
    cleanTransparent() { this.body.querySelectorAll('span[style*="background-color: transparent"]').forEach((s) => { s.style.backgroundColor = ''; if (!s.getAttribute('style')) s.replaceWith(...s.childNodes); }); }
    align(a) { this.exec({ left: 'justifyLeft', center: 'justifyCenter', right: 'justifyRight', justify: 'justifyFull' }[a]); }
    setBlockStyle(prop, val) {
      this.ensureSel(); this.record();
      this.selectedBlocks().forEach((b) => { b.style[prop] = val; });
      this.changed();
    }
    setLineHeight(v) { this.setBlockStyle('lineHeight', v); }
    setSpacing(kind, pt) { this.setBlockStyle(kind === 'before' ? 'marginTop' : 'marginBottom', pt == null ? '' : pt + 'pt'); }
    formatBlock(tag) {
      this.ensureSel();
      this.record();
      document.execCommand('formatBlock', false, tag);
      this.changed();
    }
    list(kind, type) {
      this.ensureSel();
      this.record();
      const r = this.range();
      const inList = r && r.startContainer.parentElement && r.startContainer.parentElement.closest('ol,ul');
      const wantTag = kind === 'ol' ? 'OL' : 'UL';
      if (!(inList && inList.tagName === wantTag && type)) document.execCommand(kind === 'ol' ? 'insertOrderedList' : 'insertUnorderedList');
      if (type) {
        const r2 = this.range();
        const l = r2 && r2.startContainer.parentElement && r2.startContainer.parentElement.closest('ol,ul');
        if (l) l.style.listStyleType = type;
      }
      this.changed();
    }
    clearFormat() {
      this.ensureSel(); this.record();
      document.execCommand('removeFormat');
      this.selectedBlocks().forEach((b) => { if (b.tagName !== 'LI') b.removeAttribute('style'); });
      this.changed();
    }
    changeCase(mode) {
      const r = this.range();
      if (!r || r.collapsed) return;
      this.record();
      const walker = document.createTreeWalker(r.commonAncestorContainer.nodeType === 3 ? r.commonAncestorContainer.parentNode : r.commonAncestorContainer, NodeFilter.SHOW_TEXT);
      const nodes = [];
      while (walker.nextNode()) if (r.intersectsNode(walker.currentNode)) nodes.push(walker.currentNode);
      nodes.forEach((n) => {
        const s = n === r.startContainer ? r.startOffset : 0, e = n === r.endContainer ? r.endOffset : n.length;
        const part = n.nodeValue.slice(s, e);
        const t = mode === 'upper' ? part.toUpperCase() : mode === 'lower' ? part.toLowerCase() : part.replace(/\b\w/g, (c) => c.toUpperCase());
        n.nodeValue = n.nodeValue.slice(0, s) + t + n.nodeValue.slice(e);
      });
      this.changed();
    }
    insertHTML(html) {
      this.ensureSel(); this.record();
      document.execCommand('insertHTML', false, html);
      this.changed();
    }
    insertText(t) { this.ensureSel(); this.record(); document.execCommand('insertText', false, t); this.changed(); }

    /* ----- tables ----- */
    tableHTML(rows, cols, o = {}) {
      const bd = 'border:1px solid #000000';
      let html = '<table style="border-collapse:collapse;width:100%"><tbody>';
      for (let r = 0; r < rows; r++) {
        html += '<tr>';
        for (let c = 0; c < cols; c++) {
          const hd = o.header && r === 0;
          html += `<td style="${bd}${hd ? ';background-color:#dbe5f1' : ''}">${hd ? '<p style="text-align:center"><b>' + (o.headers && o.headers[c] ? OL.esc(o.headers[c]) : '<br>') + '</b></p>' : '<p><br></p>'}</td>`;
        }
        html += '</tr>';
      }
      return html + '</tbody></table><p><br></p>';
    }
    insertTable(rows, cols, o) {
      this.ensureSel(); this.record();
      document.execCommand('insertHTML', false, this.tableHTML(rows, cols, o).replace('<table ', '<table data-olnew="1" '));
      const t = this.body.querySelector('table[data-olnew]');
      if (t) {
        t.removeAttribute('data-olnew');
        if (!t.style.borderCollapse) t.style.borderCollapse = 'collapse';
        const first = t.querySelector('td p, th p') || t.querySelector('td, th');
        if (first) { const r = document.createRange(); r.selectNodeContents(first); r.collapse(true); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r); }
      }
      this.changed();
    }
    tableGridMenu() {
      const wrap = h('div', { class: 'tgrid' });
      const lab = h('div', { class: 'tgrid-l', text: '표 삽입' });
      const grid = h('div', { class: 'tgrid-g' });
      const R = 8, C = 10;
      for (let r = 0; r < R; r++) for (let c = 0; c < C; c++) {
        const cell = h('i', { dataset: { r, c } });
        grid.appendChild(cell);
      }
      grid.addEventListener('mouseover', (e) => {
        const t = e.target; if (t.tagName !== 'I') return;
        const rr = +t.dataset.r, cc = +t.dataset.c;
        grid.querySelectorAll('i').forEach((x) => x.classList.toggle('on', +x.dataset.r <= rr && +x.dataset.c <= cc));
        lab.textContent = `${cc + 1} × ${rr + 1} 표`;
      });
      grid.addEventListener('click', (e) => {
        const t = e.target; if (t.tagName !== 'I') return;
        OL.closeMenus();
        this.restoreSel(this._menuSel);
        this.insertTable(+t.dataset.r + 1, +t.dataset.c + 1, { header: false });
      });
      wrap.append(lab, grid);
      return wrap;
    }
    cellAtSel() { const r = this.range(); if (!r) return null; const n = r.startContainer; const el = n.nodeType === 3 ? n.parentElement : n; const td = el && el.closest('td,th'); return td && this.body.contains(td) ? td : null; }
    gridOf(table) {
      const grid = [];
      Array.from(table.rows).forEach((tr, r) => {
        grid[r] = grid[r] || [];
        let c = 0;
        Array.from(tr.cells).forEach((td) => {
          while (grid[r][c]) c++;
          for (let i = 0; i < td.rowSpan; i++) for (let j = 0; j < td.colSpan; j++) { grid[r + i] = grid[r + i] || []; grid[r + i][c + j] = td; }
          c += td.colSpan;
        });
      });
      return grid;
    }
    posOf(grid, td) { for (let r = 0; r < grid.length; r++) for (let c = 0; c < (grid[r] || []).length; c++) if (grid[r][c] === td) return { r, c }; return null; }
    tableOp(op, arg) {
      const td = this.cellAtSel();
      if (!td) { OL.toast('표 안에 커서를 두세요.'); return; }
      const table = td.closest('table');
      this.record();
      const grid = this.gridOf(table);
      const pos = this.posOf(grid, td);
      const cloneCell = (src) => { const n = document.createElement('td'); n.setAttribute('style', src.getAttribute('style') || ''); n.innerHTML = '<p><br></p>'; return n; };
      if (op === 'rowAbove' || op === 'rowBelow') {
        const tr = td.parentElement;
        const ref = op === 'rowAbove' ? tr : (table.rows[pos.r + td.rowSpan - 1] || tr);
        const ntr = document.createElement('tr');
        const cols = grid[pos.r].length;
        for (let c = 0; c < cols; c++) { const src = grid[pos.r][c]; if (c > 0 && grid[pos.r][c] === grid[pos.r][c - 1]) continue; const n = cloneCell(src); if (src.colSpan > 1) n.colSpan = src.colSpan; ntr.appendChild(n); }
        if (op === 'rowAbove') ref.before(ntr); else ref.after(ntr);
      } else if (op === 'colLeft' || op === 'colRight') {
        const col = op === 'colLeft' ? pos.c : pos.c + td.colSpan - 1;
        const done = new Set();
        grid.forEach((row) => {
          const cell = row[col];
          if (!cell || done.has(cell)) return;
          done.add(cell);
          const n = cloneCell(cell); n.style.backgroundColor = '';
          if (cell.colSpan > 1 && op === 'colRight' && row.indexOf(cell) + cell.colSpan - 1 !== col) { cell.colSpan += 1; return; }
          if (op === 'colLeft') cell.before(n); else cell.after(n);
        });
      } else if (op === 'delRow') {
        const tr = td.parentElement;
        Array.from(tr.cells).forEach((c) => { if (c.rowSpan > 1) { const below = table.rows[tr.rowIndex + 1]; if (below) { const n = cloneCell(c); n.innerHTML = c.innerHTML; n.rowSpan = c.rowSpan - 1; n.colSpan = c.colSpan; below.insertBefore(n, below.cells[0] || null); } } });
        grid[pos.r].forEach((c) => { if (c.parentElement !== tr && c.rowSpan > 1) c.rowSpan -= 1; });
        tr.remove();
        if (!table.rows.length) table.remove();
      } else if (op === 'delCol') {
        const done = new Set();
        grid.forEach((row) => { const cell = row[pos.c]; if (!cell || done.has(cell)) return; done.add(cell); if (cell.colSpan > 1) cell.colSpan -= 1; else cell.remove(); });
        Array.from(table.rows).forEach((tr) => { if (!tr.cells.length) tr.remove(); });
        if (!table.rows.length) table.remove();
      } else if (op === 'delTable') {
        table.remove();
      } else if (op === 'mergeRight') {
        const right = grid[pos.r][pos.c + td.colSpan];
        if (right && right.rowSpan === td.rowSpan) { if (right.innerText.trim()) td.insertAdjacentHTML('beforeend', right.innerHTML); td.colSpan += right.colSpan; right.remove(); }
        else OL.toast('오른쪽에 병합할 수 있는 셀이 없습니다.');
      } else if (op === 'mergeDown') {
        const below = (grid[pos.r + td.rowSpan] || [])[pos.c];
        if (below && below.colSpan === td.colSpan) { if (below.innerText.trim()) td.insertAdjacentHTML('beforeend', below.innerHTML); td.rowSpan += below.rowSpan; below.remove(); }
        else OL.toast('아래에 병합할 수 있는 셀이 없습니다.');
      } else if (op === 'split') {
        if (td.colSpan > 1) { const n = td.colSpan - 1; td.colSpan = 1; for (let i = 0; i < n; i++) td.after(cloneCell(td)); }
        else if (td.rowSpan > 1) {
          const n = td.rowSpan; td.rowSpan = 1;
          for (let i = 1; i < n; i++) {
            const tr = table.rows[pos.r + i]; if (!tr) break;
            const after = Array.from(tr.cells).filter((c) => this.posOf(grid, c).c < pos.c).pop();
            const nc = cloneCell(td);
            if (after) after.after(nc); else tr.insertBefore(nc, tr.cells[0] || null);
          }
        } else OL.toast('병합된 셀이 아닙니다.');
      } else if (op === 'shade') {
        const cells = this.selectedCells(table) || [td];
        cells.forEach((c) => { c.style.backgroundColor = arg === 'none' ? '' : arg; });
      } else if (op === 'borders') {
        const all = OL.$$('td,th', table);
        all.forEach((c) => { const b = arg === 'none' ? 'none' : '1px solid #000000'; ['Top', 'Right', 'Bottom', 'Left'].forEach((s) => (c.style['border' + s] = b)); });
        if (arg === 'outer') {
          const g = this.gridOf(table), R = g.length, C = g[0].length;
          all.forEach((c) => { const p = this.posOf(g, c); c.style.borderTop = p.r === 0 ? '1px solid #000000' : 'none'; c.style.borderLeft = p.c === 0 ? '1px solid #000000' : 'none'; c.style.borderBottom = p.r + c.rowSpan >= R ? '1px solid #000000' : 'none'; c.style.borderRight = p.c + c.colSpan >= C ? '1px solid #000000' : 'none'; });
        }
      } else if (op === 'headerRow') {
        const tr = table.rows[0];
        Array.from(tr.cells).forEach((c) => { const on = !c.style.backgroundColor; c.style.backgroundColor = on ? '#dbe5f1' : ''; c.style.fontWeight = on ? 'bold' : ''; });
      } else if (op === 'valign') {
        (this.selectedCells(table) || [td]).forEach((c) => (c.style.verticalAlign = arg));
      } else if (op === 'fitWidth') {
        table.style.width = '100%'; OL.$$('col', table).forEach((c) => c.remove()); OL.$$('td,th', table).forEach((c) => (c.style.width = ''));
      } else if (op === 'equalCols') {
        const n = this.gridOf(table)[0].length; OL.$$('col', table).forEach((c) => c.remove());
        OL.$$('td,th', table).forEach((c) => (c.style.width = ((100 / n) * c.colSpan).toFixed(2) + '%'));
      }
      this.changed();
    }
    selectedCells(table) {
      const r = this.range();
      if (!r || r.collapsed) return null;
      const cells = OL.$$('td,th', table).filter((c) => r.intersectsNode(c));
      return cells.length > 1 ? cells : null;
    }

    /* ----- images ----- */
    registerImage(bytes, mime) {
      const url = URL.createObjectURL(new Blob([bytes], { type: mime }));
      this.images.set(url, { bytes, mime });
      return url;
    }
    registerDataURL(dataURL) { const { bytes, mime } = OL.dataURLToBytes(dataURL); return this.registerImage(bytes, mime); }
    async insertImageFile(blob) {
      const im = blob ? await OL.normalizeImage(blob) : await OL.readImageFile();
      if (!im) return;
      const url = this.registerImage(im.bytes, im.mime);
      const maxW = this.contentWidth();
      let w = im.w, hh = im.h;
      if (w > maxW) { hh = Math.round((hh * maxW) / w); w = Math.round(maxW); }
      this.insertHTML(`<img src="${url}" style="width:${w}px;height:${hh}px">`);
    }
    insertImageBytes(bytes, mime, w, hh) {
      const url = this.registerImage(bytes, mime);
      const maxW = this.contentWidth();
      if (w > maxW) { hh = Math.round((hh * maxW) / w); w = Math.round(maxW); }
      this.insertHTML(`<p style="text-align:center"><img src="${url}" style="width:${Math.round(w)}px;height:${Math.round(hh)}px"></p>`);
    }
    selectImage(img) {
      this.selImg = img;
      this.imgBox.hidden = !img;
      this.positionImgBox();
    }
    positionImgBox() {
      const img = this.selImg;
      if (!img || !img.isConnected) { this.imgBox.hidden = true; return; }
      const pr = this.pageEl.getBoundingClientRect(), r = img.getBoundingClientRect();
      Object.assign(this.imgBox.style, { left: (r.left - pr.left) / this.zoom + 'px', top: (r.top - pr.top) / this.zoom + 'px', width: r.width / this.zoom + 'px', height: r.height / this.zoom + 'px' });
    }
    imageOp(op) {
      const img = this.selImg;
      if (!img) return;
      this.record();
      if (op === 'reset') { const i = new Image(); i.src = img.src; const w = Math.min(i.naturalWidth || img.offsetWidth, this.contentWidth()); img.style.width = w + 'px'; img.style.height = Math.round((w * (i.naturalHeight || img.offsetHeight)) / (i.naturalWidth || img.offsetWidth)) + 'px'; }
      else if (op === 'full' || op === 'half') { const ratio = img.offsetHeight / img.offsetWidth; const w = this.contentWidth() * (op === 'half' ? 0.5 : 1); img.style.width = Math.round(w) + 'px'; img.style.height = Math.round(w * ratio) + 'px'; }
      else if (op === 'left' || op === 'center' || op === 'right') { const b = this.blockOf(img); if (b) b.style.textAlign = op; }
      else if (op === 'delete') { img.remove(); this.selectImage(null); }
      this.changed();
    }

    /* ----- misc inserts ----- */
    insertPageBreak() { this.insertHTML('<div class="ol-pagebreak" contenteditable="false"></div><p><br></p>'); }
    insertLink() {
      const saved = this.saveSel();
      const cur = saved && saved.startContainer.parentElement && saved.startContainer.parentElement.closest('a');
      OL.prompt('링크', '주소(URL)', cur ? cur.getAttribute('href') : 'https://').then((url) => {
        this.restoreSel(saved);
        if (url == null) return;
        if (!url || url === 'https://') { this.exec('unlink'); return; }
        if (!/^(https?:|mailto:)/i.test(url)) url = 'https://' + url;
        if (saved && saved.collapsed) this.insertHTML(`<a href="${OL.esc(url)}">${OL.esc(url)}</a>`);
        else this.exec('createLink', url);
      });
    }
    insertDate(fmt) {
      const d = new Date(), p = (n) => String(n).padStart(2, '0');
      const days = '일월화수목금토';
      const map = { iso: OL.today(), dot: `${d.getFullYear()}. ${d.getMonth() + 1}. ${d.getDate()}.`, long: OL.today('long'), longday: `${OL.today('long')} (${days[d.getDay()]})`, time: `${p(d.getHours())}:${p(d.getMinutes())}` };
      this.insertText(map[fmt] || map.iso);
    }
    symbolMenu() {
      const wrap = h('div', { class: 'symgrid' });
      SYMBOLS.forEach((s) => wrap.appendChild(h('button', { text: s, onclick: () => { OL.closeMenus(); this.restoreSel(this._menuSel); this.insertText(s); } })));
      const more = h('div', { class: 'symmore' }, h('button', { class: 'btn', text: '특수 문자 더 보기… (Ctrl+F10)', onclick: () => { OL.closeMenus(); this.restoreSel(this._menuSel); this.openCharmap(); } }));
      return h('div', {}, wrap, more);
    }
    /** 특수 문자 창 (KS X 1001 분류) — 창을 연 채로 여러 글자를 넣을 수 있다 */
    async openCharmap() {
      await OL.need('charmap');
      let sel = this.saveSel();
      OL.charmap.open((c) => { this.restoreSel(sel); this.insertText(c); sel = this.saveSel(); });
    }

    /* ----- keyboard / paste ----- */
    onKey(e) {
      const k = OL.shortcut(e);
      if (k === 'Ctrl+Z') { e.preventDefault(); this.undo(); return; }
      if (k === 'Ctrl+Y' || k === 'Ctrl+Shift+Z') { e.preventDefault(); this.redo(); return; }
      if (k === 'Ctrl+B') { e.preventDefault(); this.exec('bold'); return; }
      if (k === 'Ctrl+I') { e.preventDefault(); this.exec('italic'); return; }
      if (k === 'Ctrl+U') { e.preventDefault(); this.exec('underline'); return; }
      if (k === 'Ctrl+E') { e.preventDefault(); this.align('center'); return; }
      if (k === 'Ctrl+L') { e.preventDefault(); this.align('left'); return; }
      if (k === 'Ctrl+R') { e.preventDefault(); this.align('right'); return; }
      if (k === 'Ctrl+J') { e.preventDefault(); this.align('justify'); return; }
      if (k === 'Ctrl+K') { e.preventDefault(); this.insertLink(); return; }
      if (k === 'Ctrl+Enter') { e.preventDefault(); this.insertPageBreak(); return; }
      if (k === 'Ctrl+Shift+=' || k === 'Ctrl+Shift++') { e.preventDefault(); this.exec('superscript'); return; }
      if (k === 'Ctrl+=' || k === 'Ctrl+,') { e.preventDefault(); this.exec('subscript'); return; }
      if (k === 'Ctrl+.') { e.preventDefault(); this.exec('superscript'); return; }
      if (k === 'F10' && e.ctrlKey || k === 'Ctrl+F10') { e.preventDefault(); this.openCharmap(); return; }
      if (k === 'Ctrl+Shift+>' || k === 'Ctrl+Shift+.' || k === 'Ctrl+]') { e.preventDefault(); this.growFont(1); return; }
      if (k === 'Ctrl+Shift+<' || k === 'Ctrl+Shift+,' || k === 'Ctrl+[') { e.preventDefault(); this.growFont(-1); return; }
      if (k === 'Ctrl+Alt+1' || k === 'Ctrl+Alt+2' || k === 'Ctrl+Alt+3') { e.preventDefault(); this.formatBlock('h' + k.slice(-1)); return; }
      if (e.key === 'Tab') {
        const td = this.cellAtSel();
        if (td) {
          e.preventDefault();
          const cells = OL.$$('td,th', td.closest('table'));
          let i = cells.indexOf(td) + (e.shiftKey ? -1 : 1);
          if (i >= cells.length) { this.tableOp('rowBelow'); const c2 = OL.$$('td,th', td.closest('table')); i = Math.min(i, c2.length - 1); this.placeIn(c2[c2.length - 1 - (c2.length - 1 - i)]); return; }
          if (i >= 0) this.placeIn(cells[i]);
          return;
        }
        const r = this.range();
        const li = r && r.startContainer.parentElement && r.startContainer.parentElement.closest('li');
        e.preventDefault();
        if (li) this.exec(e.shiftKey ? 'outdent' : 'indent');
        else if (!e.shiftKey) this.insertText('    ');
        return;
      }
      if ((e.key === 'Backspace' || e.key === 'Delete') && this.selImg) {
        e.preventDefault(); this.imageOp('delete'); return;
      }
      if (e.key === 'Enter' && !e.shiftKey) this.record();
    }
    placeIn(el) {
      if (!el) return;
      const r = document.createRange(); r.selectNodeContents(el); r.collapse(false);
      const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    }
    onPaste(e) {
      const cd = e.clipboardData;
      if (!cd) return;
      const files = Array.from(cd.files || []).filter((f) => f.type.startsWith('image/'));
      const html = cd.getData('text/html');
      if (files.length && !html) { e.preventDefault(); files.forEach((f) => this.insertImageFile(f)); return; }
      if (html) {
        e.preventDefault();
        const clean = sanitize(html, (d) => this.registerDataURL(d));
        this.insertHTML(clean);
        return;
      }
      const text = cd.getData('text/plain');
      if (text && /\n/.test(text)) {
        e.preventDefault();
        const parts = text.replace(/\r/g, '').split('\n');
        this.insertHTML(parts.map((p, i) => (i === 0 ? OL.esc(p) : '<p>' + (OL.esc(p) || '<br>') + '</p>')).join(''));
      }
    }
    onDrop(e) {
      const files = Array.from((e.dataTransfer && e.dataTransfer.files) || []).filter((f) => f.type.startsWith('image/'));
      if (files.length) {
        e.preventDefault(); e.stopPropagation();
        let r = null;
        if (document.caretRangeFromPoint) r = document.caretRangeFromPoint(e.clientX, e.clientY);
        if (r) { const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
        files.forEach((f) => this.insertImageFile(f));
      }
    }
    async onContext(e) {
      const td = e.target.closest('td,th');
      const img = e.target.closest('img');
      if (!td && !img) return;
      e.preventDefault();
      if (img) { this.selectImage(img); const v = await OL.menu([{ label: '원래 크기', value: 'reset' }, { label: '페이지 너비에 맞춤', value: 'full' }, { label: '절반 너비', value: 'half' }, { sep: true }, { label: '왼쪽 정렬', value: 'left', icon: 'alignleft' }, { label: '가운데 정렬', value: 'center', icon: 'aligncenter' }, { label: '오른쪽 정렬', value: 'right', icon: 'alignright' }, { sep: true }, { label: '삭제', value: 'delete', icon: 'trash' }], { x: e.clientX, y: e.clientY }); if (v) this.imageOp(v); return; }
      const sel = this.saveSel();
      const v = await OL.menu(this.tableMenuItems(), { x: e.clientX, y: e.clientY });
      this.restoreSel(sel);
      if (v) this.runTableMenu(v);
    }
    tableMenuItems() {
      return [
        { label: '위에 행 삽입', value: 'rowAbove', icon: 'insrow' }, { label: '아래에 행 삽입', value: 'rowBelow', icon: 'insrow' },
        { label: '왼쪽에 열 삽입', value: 'colLeft', icon: 'inscol' }, { label: '오른쪽에 열 삽입', value: 'colRight', icon: 'inscol' },
        { sep: true }, { label: '행 삭제', value: 'delRow', icon: 'delrow' }, { label: '열 삭제', value: 'delCol', icon: 'delcol' }, { label: '표 삭제', value: 'delTable', icon: 'trash' },
        { sep: true }, { label: '오른쪽 셀과 병합', value: 'mergeRight', icon: 'merge' }, { label: '아래 셀과 병합', value: 'mergeDown', icon: 'merge' }, { label: '셀 나누기', value: 'split' },
        { sep: true }, { label: '셀 음영…', value: 'shade', icon: 'fill' },
        { label: '테두리', submenu: [{ label: '모든 테두리', value: 'b:all' }, { label: '바깥쪽 테두리', value: 'b:outer' }, { label: '테두리 없음', value: 'b:none' }] },
        { label: '세로 맞춤', submenu: [{ label: '위', value: 'v:top' }, { label: '가운데', value: 'v:middle' }, { label: '아래', value: 'v:bottom' }] },
        { label: '첫 행 머리글 강조', value: 'headerRow' }, { label: '표 너비를 페이지에 맞춤', value: 'fitWidth' }, { label: '열 너비 같게', value: 'equalCols' },
      ];
    }
    async runTableMenu(v) {
      if (v === 'shade') { const td = this.cellAtSel(); const c = await OL.colorPicker(td || this.body, { allowNone: true }); if (c) this.tableOp('shade', c); return; }
      if (v.startsWith('b:')) return this.tableOp('borders', v.slice(2));
      if (v.startsWith('v:')) return this.tableOp('valign', v.slice(2));
      this.tableOp(v);
    }

    /* ----- page thumbnails (쪽 미리보기 창) ----- */
    initThumbs() {
      this.thCount = h('span', { class: 'wv-th-count' });
      this.thList = h('div', { class: 'wv-th-list' });
      this.thumbPane.append(h('div', { class: 'wv-th-title' }, h('span', { text: '쪽' }), this.thCount, h('button', { class: 'icon-btn', html: OL.icon('close'), title: '쪽 미리보기 닫기', onclick: () => this.toggleThumbs(false) })), this.thList);
      this.thSlots = [];
      this.thumbsSoon = OL.debounce(() => this.renderThumbs(), 300);
      // 보이는(또는 곧 보일) 칸만 그림 → 쪽이 많아도 가벼움
      this.thIO = new IntersectionObserver((ents) => {
        for (const e of ents) { const sl = e.target; sl._vis = e.isIntersecting; if (sl._vis && sl._v !== this._pgVer) this.drawThumb(sl); }
      }, { root: this.thList, rootMargin: '400px 0px' });
      this.scroll.addEventListener('scroll', OL.raf(() => this.trackPage()), { passive: true });
      this.thumbPane.hidden = !(OL.settings.get('wordThumbs', true) && window.innerWidth >= 900);
    }
    toggleThumbs(show) {
      const v = show == null ? this.thumbPane.hidden : !!show;
      this.thumbPane.hidden = !v;
      OL.settings.set('wordThumbs', v);
      if (v) { this._pgVer = (this._pgVer || 0) + 1; this.renderThumbs(); }
      OL.emit('ribbon-state');
    }
    renderThumbs() {
      if (this.thumbPane.hidden || !this.el.isConnected || !this.breaks) return;
      const n = this.pageCount || 1, p = this.page, k0 = THUMB_W / p.w;
      while (this.thSlots.length < n) {
        const k = this.thSlots.length;
        const box = h('div', { class: 'wv-th-page', inert: '' });
        const sl = h('button', { class: 'wv-th', title: `${k + 1}쪽으로 이동`, onclick: () => this.goPage(k) }, box, h('span', { class: 'wv-th-num', text: String(k + 1) }));
        sl._k = k; sl._box = box;
        this.thList.appendChild(sl); this.thSlots.push(sl); this.thIO.observe(sl);
      }
      while (this.thSlots.length > n) { const sl = this.thSlots.pop(); this.thIO.unobserve(sl); sl.remove(); }
      if (this._curPg >= n) this._curPg = -1;
      this.thCount.textContent = n + '쪽';
      for (const sl of this.thSlots) {
        sl._box.style.width = Math.round(p.w * k0) + 'px'; sl._box.style.height = Math.round(p.h * k0) + 'px';
        if (sl._vis) this.drawThumb(sl);
      }
      this.trackPage(true);
    }
    /** 편집 화면의 쪽 나눔 위치 그대로, 그 쪽에 걸친 문단만 복제해 작게 그림 */
    drawThumb(sl) {
      sl._v = this._pgVer;
      const k = sl._k, p = this.page, z = this.zoom || 1, ef = this.eff || this.effMargins(), br = this.breaks || [];
      const top0 = this.guides.getBoundingClientRect().top + ef.mt * z;
      const total = (this.body.getBoundingClientRect().bottom - top0) / z;
      const a = k && br[k - 1] ? br[k - 1].y : 0, b = k < br.length ? br[k].y : total;
      const mt = k ? ef.mtRest : ef.mt;
      const clipH = Math.max(0, Math.min(b - a, p.h - mt - ef.mb));
      const doc = h('div', { class: 'ol-doc wv-th-doc' });
      ['--doc-font', '--doc-size', '--doc-lh', '--doc-after'].forEach((v) => doc.style.setProperty(v, this.body.style.getPropertyValue(v)));
      let first = null;
      for (const el of this.body.children) {
        if (el.classList.contains('ol-pagebreak')) continue;
        const r = el.getBoundingClientRect();
        const t = (r.top - top0) / z;
        if ((r.bottom - top0) / z <= a + 0.5) continue;
        if (t >= b - 0.5) break;
        if (!first) first = { el, t };
        doc.appendChild(el.cloneNode(true));
      }
      doc.querySelectorAll('[id]').forEach((x) => x.removeAttribute('id'));
      if (first) doc.style.top = (first.t - (parseFloat(getComputedStyle(first.el).marginTop) || 0) - a) + 'px';
      const sheet = h('div', { class: 'wv-th-sheet', style: { width: p.w + 'px', height: p.h + 'px', transform: `scale(${THUMB_W / p.w})` } });
      sheet.appendChild(h('div', { class: 'wv-th-clip', style: { left: p.ml + 'px', top: mt + 'px', width: this.contentWidth() + 'px', height: clipH + 'px' } }, doc));
      // 머리글·바닥글·쪽 번호(인쇄와 같은 규칙: '첫 페이지만'이면 둘째 쪽부터는 일반 머리글·바닥글)
      const fo = !!this.hf.firstOnly;
      const hf = (src, text, pos) => {
        const d = h('div', { class: 'ol-doc wv-th-hf', style: { left: p.ml + 'px', width: this.contentWidth() + 'px', [pos]: (pos === 'top' ? p.hd : p.fd) + 'px' } });
        ['--doc-font', '--doc-size', '--doc-lh', '--doc-after'].forEach((v) => d.style.setProperty(v, this.body.style.getPropertyValue(v)));
        if (src) d.innerHTML = src.innerHTML; else d.textContent = text;
        sheet.appendChild(d);
      };
      if (this.hf.header && (!fo || k === 0)) hf(this.headerEl, '', 'top');
      else if (fo && k > 0 && this.otherText('header')) hf(null, this.otherText('header'), 'top');
      if (this.hf.footer && (!fo || k === 0)) hf(this.footerEl, '', 'bottom');
      else if (fo && k > 0 && this.otherText('footer')) hf(null, this.otherText('footer'), 'bottom');
      const pn = this.hf.pageNum;
      if (pn && (!fo || !pn.where || !pn.where.length || pn.where.includes(k ? 'default' : 'first'))) {
        const n = this.pageCount || 1, t = pn.fmt === '-n-' ? `- ${k + 1} -` : pn.fmt === 'n/N' ? `${k + 1} / ${n}` : String(k + 1);
        sheet.appendChild(h('div', { class: 'wv-th-pn', text: t, style: { left: p.ml + 'px', width: this.contentWidth() + 'px', textAlign: pn.align, [pn.pos === 'top' ? 'top' : 'bottom']: Math.max(8, (pn.pos === 'top' ? p.hd : p.fd) - 18) + 'px' } }));
      }
      sl._box.replaceChildren(sheet);
    }
    goPage(k) {
      const z = this.zoom || 1, ef = this.eff || this.effMargins(), br = this.breaks || [];
      if (k <= 0 || !br[k - 1]) this.scroll.scrollTop = 0;
      else {
        const top0 = this.guides.getBoundingClientRect().top + ef.mt * z;
        this.scroll.scrollTop += top0 + br[k - 1].line * z - this.scroll.getBoundingClientRect().top - 14;
      }
      this.setCurPage(k);
    }
    /** 편집 화면에서 지금 보고 있는 쪽을 미리보기 창에 표시 */
    trackPage(force) {
      if (this.thumbPane.hidden || !this.thSlots.length || !this.el.offsetParent) return;
      const sc = this.scroll, br = this.breaks || [];
      let k;
      if (sc.scrollTop + sc.clientHeight >= sc.scrollHeight - 2 && sc.scrollTop > 0) k = br.length;
      else {
        const z = this.zoom || 1, ef = this.eff || this.effMargins();
        const sr = sc.getBoundingClientRect(), top0 = this.guides.getBoundingClientRect().top + ef.mt * z;
        const y = (sr.top + Math.min(sr.height * 0.3, 220) - top0) / z;
        k = 0; while (k < br.length && br[k].line <= y) k++;
      }
      this.setCurPage(k, force);
    }
    setCurPage(k, force) {
      if (this._curPg === k && !force) return;
      const old = this.thSlots[this._curPg];
      if (old) old.classList.remove('cur');
      this._curPg = k;
      const sl = this.thSlots[k];
      if (!sl) return;
      sl.classList.add('cur');
      const lr = this.thList.getBoundingClientRect(), r = sl.getBoundingClientRect();
      if (r.top < lr.top) this.thList.scrollTop += r.top - lr.top - 8;
      else if (r.bottom > lr.bottom) this.thList.scrollTop += r.bottom - lr.bottom + 8;
    }

    /* ----- outline (navigation pane) ----- */
    toggleOutline() { this.outlinePane.hidden = !this.outlinePane.hidden; if (!this.outlinePane.hidden) this.renderOutline(); OL.emit('ribbon-state'); }
    renderOutline() {
      const hs = OL.$$('h1,h2,h3', this.body);
      this.outlinePane.innerHTML = '';
      this.outlinePane.appendChild(h('div', { class: 'wv-ol-title' }, '탐색 창', h('button', { class: 'icon-btn', html: OL.icon('close'), title: '닫기', onclick: () => this.toggleOutline() })));
      if (!hs.length) { this.outlinePane.appendChild(h('div', { class: 'wv-ol-empty', text: "'제목 1·2·3' 스타일을 쓰면 여기에 목차가 나타납니다." })); return; }
      hs.forEach((x) => this.outlinePane.appendChild(h('button', { class: 'wv-ol-item l' + x.tagName[1], text: x.innerText.trim() || '(빈 제목)', onclick: () => { x.scrollIntoView({ block: 'start', behavior: 'smooth' }); this.placeIn(x); } })));
    }

    /* ----- page setup ----- */
    async pageSetup() {
      const marginKey = Object.keys(MARGINS).find((k) => Math.abs(MARGINS[k].t * MM - this.page.mt) < 1 && Math.abs(MARGINS[k].l * MM - this.page.ml) < 1) || 'custom';
      const r = await OL.form('페이지 설정', [
        { id: 'size', label: '용지 크기', type: 'select', value: this.page.size, options: Object.keys(PAGE_SIZES).map((k) => ({ value: k, label: PAGE_SIZES[k].label })) },
        { id: 'orient', label: '방향', type: 'select', value: this.page.landscape ? 'l' : 'p', options: [{ value: 'p', label: '세로' }, { value: 'l', label: '가로' }] },
        { id: 'margin', label: '여백', type: 'select', value: marginKey, options: Object.keys(MARGINS).map((k) => ({ value: k, label: MARGINS[k].label })).concat(marginKey === 'custom' ? [{ value: 'custom', label: '현재 문서 여백 유지' }] : []) },
        { id: 'font', label: '기본 글꼴', type: 'select', value: this.def.font, options: OL.FONTS },
        { id: 'fsize', label: '기본 글자 크기(pt)', type: 'number', value: this.def.size, min: 6, max: 72, step: 0.5 },
        { id: 'lh', label: '기본 줄 간격', type: 'select', value: String(this.def.lh), options: ['1.2', '1.3', '1.4', '1.5', '1.6', '1.8', '2'].map((v) => ({ value: v, label: v + ' 배' })) },
      ]);
      if (!r) return;
      this.record();
      const ps = PAGE_SIZES[r.size] || PAGE_SIZES.A4;
      const land = r.orient === 'l';
      this.page.size = r.size;
      this.page.landscape = land;
      this.page.w = (land ? ps.h : ps.w) * MM; this.page.h = (land ? ps.w : ps.h) * MM;
      if (MARGINS[r.margin]) { const m = MARGINS[r.margin]; this.page.mt = m.t * MM; this.page.mb = m.b * MM; this.page.ml = m.l * MM; this.page.mr = m.r * MM; }
      this.def.font = r.font; this.def.size = r.fsize || this.def.size; this.def.lh = parseFloat(r.lh) || 1.6;
      this.applyPage();
      this.markDirty();
    }

    /* ----- import ----- */
    async load(data, name) {
      const ext = OL.extOf(name || '');
      if (!data) { this.body.innerHTML = '<p><br></p>'; this.resetUndo(); return; }
      if (ext === 'txt' || ext === 'md' || ext === 'htm' || ext === 'html') {
        const text = new TextDecoder(detectEncoding(data)).decode(data);
        if (ext === 'txt') this.body.innerHTML = text.replace(/\r/g, '').split('\n').map((l) => '<p>' + (OL.esc(l) || '<br>') + '</p>').join('');
        else if (ext === 'md') this.body.innerHTML = mdToHTML(text);
        else this.body.innerHTML = sanitize(text, (d) => this.registerDataURL(d)) || '<p><br></p>';
        this.resetUndo(); this.layoutSoon();
        return;
      }
      if (ext === 'hwpx') return this.loadHwpx(data);
      if (ext === 'hlt') return this.loadHlt(data);
      await OL.need('word');
      const zip = await JSZip.loadAsync(data);
      const meta = await readDocxMeta(zip);
      if (meta.defaults) { this.def.font = meta.defaults.font; this.def.size = meta.defaults.size; }
      const off = h('div', { class: 'wv-import', style: { position: 'absolute', left: '-40000px', top: '0', width: '1400px', visibility: 'hidden', pointerEvents: 'none' } });
      const styleHost = h('div');
      document.body.append(styleHost, off);
      try {
        await window.docxPreview.renderAsync(data, off, styleHost, { className: 'olx', inWrapper: false, ignoreWidth: false, ignoreHeight: false, ignoreFonts: false, breakPages: true, ignoreLastRenderedPageBreak: true, experimental: true, trimXmlDeclaration: true, useBase64URL: true, renderHeaders: true, renderFooters: true, renderFootnotes: false, renderEndnotes: false, renderComments: false, renderChanges: false, renderAltChunks: true, debug: false });
        await Promise.all(OL.$$('img', off).map((i) => (i.complete ? null : new Promise((r) => { i.onload = i.onerror = r; }))));
        // docx-preview applies document-default run fonts to every <span>; let runs of plain (Normal) paragraphs inherit the paragraph style instead, as Word does
        const css = styleHost.textContent;
        const dm = /\.olx span\s*\{([^}]*font-family[^}]*)\}/.exec(css);
        if (dm) { const pre = document.createElement('style'); pre.textContent = `.olx p{${dm[1]}}`; styleHost.insertBefore(pre, styleHost.firstChild); }
        const fix = document.createElement('style');
        fix.textContent = '.olx p:not([class*="olx_"]) span:not([class*="olx_"]){font-family:inherit;font-size:inherit;min-height:0}';
        styleHost.appendChild(fix);
        const sections = OL.$$(':scope > section.olx', off);
        const first = sections[0];
        if (first) {
          const cs = getComputedStyle(first);
          const w = pxv(first.style.width) ? pxv(cs.width) : 0;
          if (w > 200) {
            this.page.w = w; this.page.h = pxv(cs.minHeight) || this.page.h;
            this.page.mt = pxv(cs.paddingTop); this.page.mb = pxv(cs.paddingBottom); this.page.ml = pxv(cs.paddingLeft); this.page.mr = pxv(cs.paddingRight);
            this.page.landscape = this.page.w > this.page.h;
            const key = Object.keys(PAGE_SIZES).find((k) => { const s = PAGE_SIZES[k]; return Math.abs(Math.min(this.page.w, this.page.h) - Math.min(s.w, s.h) * MM) < 6 && Math.abs(Math.max(this.page.w, this.page.h) - Math.max(s.w, s.h) * MM) < 6; });
            this.page.size = key || 'A4';
          }
        }
        if (meta.hd) this.page.hd = meta.hd;
        if (meta.fd) this.page.fd = meta.fd;
        this.applyPage();
        const tagDef = this.tagDefaults();
        const norm = new Normalizer(meta, tagDef, (d) => this.registerDataURL(d));
        const parts = [];
        sections.forEach((sec, i) => {
          if (i > 0) parts.push('<div class="ol-pagebreak" contenteditable="false"></div>');
          OL.$$(':scope > article', sec).forEach((art) => parts.push(norm.blocks(art.children)));
        });
        this.body.innerHTML = parts.join('') || '<p><br></p>';
        if (first) {
          const hd = first.querySelector(':scope > header'), ft = first.querySelector(':scope > footer');
          const strip = (html) => (meta.pageNum ? html.replace(/(<p[^>]*>)(\s*[-–]?\s*\d+\s*[-–]?\s*(\/\s*\d+)?\s*)(<\/p>)/g, '$1$4') : html);
          if (hd && hd.textContent.trim()) { this.headerEl.innerHTML = strip(norm.blocks(hd.children)); this.hf.header = !!this.headerEl.textContent.trim(); }
          if (ft && ft.textContent.trim()) { this.footerEl.innerHTML = strip(norm.blocks(ft.children)); this.hf.footer = !!this.footerEl.textContent.trim(); }
          if (this.headerEl.innerHTML.replace(/<p><br><\/p>/g, '').trim() === '') { this.headerEl.innerHTML = ''; this.hf.header = false; }
          if (this.footerEl.innerHTML.replace(/<p><br><\/p>/g, '').trim() === '') { this.footerEl.innerHTML = ''; this.hf.footer = false; }
        }
        this.hf.pageNum = meta.pageNum ? { pos: meta.pageNum.pos, align: meta.pageNum.align, fmt: meta.pageNum.fmt, where: meta.titlePg ? Array.from(meta.pageNumWhere) : null } : null;
        // 첫 페이지만 다른 머리글/바닥글: 편집 화면의 머리글은 첫 쪽 것, 둘째 쪽부터의 것은 따로 보관
        this.hf.firstOnly = !!meta.titlePg;
        // '첫 페이지 다르게'인데 첫 쪽용이 정의되지 않았으면 Word는 첫 쪽을 비워 둠
        if (meta.titlePg && !meta.hasFirst.header) { this.headerEl.innerHTML = ''; this.hf.header = false; }
        if (meta.titlePg && !meta.hasFirst.footer) { this.footerEl.innerHTML = ''; this.hf.footer = false; }
        this.hf.other = meta.titlePg ? { header: meta.other.header, footer: meta.other.footer } : null;
        if (meta.titlePg && meta.other.rich) this.importWarnHF = '둘째 쪽부터의 머리글·바닥글에 있는 그림·표는 글자만 남습니다.';
        const warn = [];
        if (zip.file('word/comments.xml')) warn.push('메모');
        const docXml = await zip.file('word/document.xml').async('string');
        if (/<w:(ins|del) /.test(docXml)) warn.push('변경 내용 추적');
        if (/<wps:wsp|<v:shape |<w:txbxContent/.test(docXml)) warn.push('도형·텍스트 상자');
        if (/<c:chart /.test(docXml)) warn.push('차트');
        if (/<w:fldChar|<w:fldSimple/.test(docXml) && /TOC \\/.test(docXml)) warn.push('목차 필드');
        if (warn.length) this.importWarn = `이 문서의 ${warn.join('·')}은(는) 간단한 형태로 표시되거나 저장 시 빠질 수 있습니다.`;
        if (this.importWarnHF) this.importWarn = (this.importWarn ? this.importWarn + ' ' : '') + this.importWarnHF;
      } finally {
        off.remove(); styleHost.remove();
      }
      this.applyPage();
      this.resetUndo();
      this.layoutSoon();
    }
    /** 한글 문서(.hwpx) 열기 */
    async loadHwpx(data) {
      await OL.need('hwpx');
      const r = await OL.hwpx.read(data, { registerImage: (bytes, mime) => this.registerImage(bytes, mime) });
      Object.assign(this.def, r.def);
      if (r.page && r.page.w > 200) {
        Object.assign(this.page, r.page);
        this.page.landscape = this.page.w > this.page.h;
        const key = Object.keys(PAGE_SIZES).find((k) => { const z = PAGE_SIZES[k]; return Math.abs(Math.min(this.page.w, this.page.h) - Math.min(z.w, z.h) * MM) < 6 && Math.abs(Math.max(this.page.w, this.page.h) - Math.max(z.w, z.h) * MM) < 6; });
        this.page.size = key || 'A4';
      }
      this.body.innerHTML = r.html;
      const hf = r.hf;
      this.headerEl.innerHTML = hf.header || ''; this.hf.header = !!(hf.header && this.headerEl.textContent.trim() || this.headerEl.querySelector('img'));
      this.footerEl.innerHTML = hf.footer || ''; this.hf.footer = !!(hf.footer && this.footerEl.textContent.trim() || this.footerEl.querySelector('img'));
      if (!this.hf.header) this.headerEl.innerHTML = '';
      if (!this.hf.footer) this.footerEl.innerHTML = '';
      this.hf.pageNum = hf.pageNum || null;
      this.hf.firstOnly = !!hf.firstOnly;
      this.hf.other = hf.firstOnly ? hf.other || { header: [], footer: [] } : null;
      if (r.warn.length) this.importWarn = `이 문서의 ${r.warn.join('·')}은(는) 간단한 형태로 표시되거나 저장 시 빠질 수 있습니다.`;
      this.applyPage();
      this.resetUndo();
      this.layoutSoon();
    }
    /** 지식재산처 전자문서(.HLT) — 읽기 전용으로 불러와 다른 형식으로 저장 */
    async loadHlt(data) {
      await OL.need('hlt');
      const r = await OL.hlt.read(data, { registerImage: (bytes, mime) => this.registerImage(bytes, mime) });
      Object.assign(this.def, r.def);
      Object.assign(this.page, r.page);
      this.body.innerHTML = r.html;
      this.headerEl.innerHTML = ''; this.footerEl.innerHTML = '';
      this.hf.header = false; this.hf.footer = false;
      this.hf.pageNum = r.pageNum || null;
      this.hf.firstOnly = false; this.hf.other = null;
      this.hltMeta = r.meta;
      this.hltSrc = r.src;
      if (r.warn.length) this.importWarn = `이 HLT 파일의 ${r.warn.join('·')}은(는) 간단한 형태로 표시됩니다.`;
      this.applyPage();
      this.resetUndo();
      this.layoutSoon();
    }
    tagDefaults() {
      const host = h('div', { class: 'wv-body ol-doc', style: { position: 'absolute', left: '-40000px', top: '0', width: '600px' } });
      host.style.setProperty('--doc-font', OL.fontStack(this.def.font));
      host.style.setProperty('--doc-size', this.def.size + 'pt');
      host.style.setProperty('--doc-lh', this.def.lh);
      host.style.setProperty('--doc-after', this.def.after + 'pt');
      host.innerHTML = '<p>a</p><h1>a</h1><h2>a</h2><h3>a</h3><h4>a</h4><h5>a</h5><h6>a</h6><ul><li>a</li></ul>';
      document.body.appendChild(host);
      const out = {};
      Array.from(host.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li')).forEach((el) => {
        const cs = getComputedStyle(el);
        out[el.tagName.toLowerCase()] = { ff: firstFamily(cs.fontFamily), fs: px2pt(pxv(cs.fontSize)), color: OL.rgbToHex(cs.color) || '#000000', bold: isBold(cs.fontWeight), italic: cs.fontStyle === 'italic', mt: pxv(cs.marginTop), mb: pxv(cs.marginBottom), lh: this.def.lh };
      });
      host.remove();
      return out;
    }

    /* ----- export ----- */
    exportHTML(root) {
      const c = root.cloneNode(true);
      OL.$$('.ol-pagebreak', c).forEach((pb) => {
        let next = pb.nextElementSibling;
        if (!next) { next = document.createElement('p'); next.innerHTML = '<br>'; pb.after(next); }
        next.style.pageBreakBefore = 'always';
        pb.remove();
      });
      OL.$$('[style]', c).forEach((el) => {
        const lh = el.style.lineHeight;
        if (lh && /^[\d.]+$/.test(lh)) el.style.lineHeight = String(Math.round((parseFloat(lh) / LH_FACTOR) * 100) / 100);
      });
      OL.$$('[contenteditable],[data-ph]', c).forEach((el) => { el.removeAttribute('contenteditable'); el.removeAttribute('data-ph'); });
      return c.innerHTML;
    }
    async toBlob(fmt) {
      if (fmt === 'hwpx') { await OL.need('hwpx'); return OL.hwpx.write(this, { title: this.tab && this.tab.title }); }
      if (fmt === 'hlt') { await OL.need('hlt'); const r = await OL.hlt.write(this); this.lastSaveWarn = r.warn; return new Blob([r.bytes], { type: 'application/octet-stream' }); }
      if (fmt === 'txt') return new Blob(['﻿' + this.plainText()], { type: 'text/plain;charset=utf-8' });
      if (fmt === 'html') return new Blob([this.printHTML()], { type: 'text/html;charset=utf-8' });
      await OL.need('word');
      const D = window.docx, H = window.docxHtml;
      const twip = (px) => Math.round((px / 96) * 1440);
      const f = this.def.font;
      const fontObj = { ascii: f, eastAsia: f, hAnsi: f, cs: f };
      const css = docCSS(this.def, false).replace(/h[1-6][^{]*\{[^}]*\}/g, '').replace(/p\{margin:[^}]*\}/, '');
      const images = (src) => { const r = this.images.get(src); return r ? r.bytes : undefined; };
      const opts = { stylesheet: css, images, maxImageWidth: Math.round(this.contentWidth()), onWarning: (w) => console.debug('[docx]', w.message) };
      const children = H.htmlToContent(this.exportHTML(this.body), opts);
      const pn = this.hf.pageNum;
      const pnPara = () => {
        const runs = [];
        if (pn.fmt === '-n-') runs.push(new D.TextRun({ children: ['- ', D.PageNumber.CURRENT, ' -'] }));
        else if (pn.fmt === 'n/N') runs.push(new D.TextRun({ children: [D.PageNumber.CURRENT, ' / ', D.PageNumber.TOTAL_PAGES] }));
        else runs.push(new D.TextRun({ children: [D.PageNumber.CURRENT] }));
        return new D.Paragraph({ alignment: pn.align === 'right' ? D.AlignmentType.RIGHT : pn.align === 'left' ? D.AlignmentType.LEFT : D.AlignmentType.CENTER, children: runs });
      };
      const hdrKids = this.hf.header && this.headerEl.innerText.trim() ? Array.from(H.htmlToContent(this.exportHTML(this.headerEl), opts)) : [];
      const ftrKids = this.hf.footer && this.footerEl.innerText.trim() ? Array.from(H.htmlToContent(this.exportHTML(this.footerEl), opts)) : [];
      const fo = !!this.hf.firstOnly;
      // 첫 페이지만 다른 문서: 둘째 쪽부터 쓸 머리글·바닥글(보관해 둔 글자)
      const otherParas = (kind) => ((this.hf.other && this.hf.other[kind]) || []).map((x) => new D.Paragraph({ alignment: x.jc === 'center' ? D.AlignmentType.CENTER : x.jc === 'right' || x.jc === 'end' ? D.AlignmentType.RIGHT : undefined, children: [new D.TextRun(x.t)] }));
      const hdrRest = fo ? otherParas('header') : null, ftrRest = fo ? otherParas('footer') : null;
      if (pn) {
        const where = fo && pn.where && pn.where.length ? pn.where : ['first', 'default'];
        const onFirst = !fo || where.includes('first'), onRest = fo && where.includes('default');
        if (onFirst) (pn.pos === 'top' ? hdrKids : ftrKids).push(pnPara());
        if (onRest) (pn.pos === 'top' ? hdrRest : ftrRest).push(pnPara());
      }
      const sec = {
        properties: { page: { size: { width: twip(this.page.w), height: twip(this.page.h), orientation: this.page.landscape ? D.PageOrientation.LANDSCAPE : D.PageOrientation.PORTRAIT }, margin: { top: twip(this.page.mt), right: twip(this.page.mr), bottom: twip(this.page.mb), left: twip(this.page.ml), header: twip(this.page.hd), footer: twip(this.page.fd) } } },
        children: Array.from(children),
      };
      if (this.page.landscape) sec.properties.page.size = { width: twip(this.page.h), height: twip(this.page.w), orientation: D.PageOrientation.LANDSCAPE };
      if (fo) {
        const blank = () => [new D.Paragraph({})];
        sec.properties.titlePage = true;
        sec.headers = { first: new D.Header({ children: hdrKids.length ? hdrKids : blank() }), default: new D.Header({ children: hdrRest.length ? hdrRest : blank() }) };
        sec.footers = { first: new D.Footer({ children: ftrKids.length ? ftrKids : blank() }), default: new D.Footer({ children: ftrRest.length ? ftrRest : blank() }) };
      } else {
        if (hdrKids.length) sec.headers = { default: new D.Header({ children: hdrKids }) };
        if (ftrKids.length) sec.footers = { default: new D.Footer({ children: ftrKids }) };
      }
      const hs = (sz, before, after) => ({ run: { font: fontObj, size: sz * 2, bold: true, color: '000000' }, paragraph: { spacing: { before: before * 20, after: after * 20 }, keepNext: true } });
      const doc = new D.Document({
        creator: OL.settings.get('author', '') || OL.APP_NAME,
        title: this.tab ? this.tab.title : '',
        styles: {
          default: {
            document: { run: { font: fontObj, size: Math.round(this.def.size * 2) }, paragraph: { spacing: { after: Math.round(this.def.after * 20), line: Math.round((240 * this.def.lh) / LH_FACTOR), lineRule: D.LineRuleType ? D.LineRuleType.AUTO : 'auto' } } },
            heading1: hs(16, 12, 6), heading2: hs(14, 10, 5), heading3: hs(12, 8, 4),
            heading4: hs(this.def.size, 6, 3), heading5: hs(this.def.size, 6, 3), heading6: hs(this.def.size, 6, 3),
            listParagraph: { paragraph: { spacing: { after: 0 } } },
          },
        },
        sections: [sec],
      });
      return D.Packer.toBlob(doc);
    }
    plainText() {
      const c = this.body.cloneNode(true);
      OL.$$('br', c).forEach((b) => b.replaceWith('\n'));
      OL.$$('p,h1,h2,h3,h4,h5,h6,li,tr,blockquote', c).forEach((b) => b.append('\n'));
      OL.$$('td', c).forEach((b) => b.append('\t'));
      return c.textContent.replace(/ /g, ' ').replace(/\n{3,}/g, '\n\n').trim() + '\n';
    }
    inlineImages(html) {
      return html.replace(/src="(blob:[^"]+)"/g, (m, u) => { const r = this.images.get(u); return r ? `src="${OL.bytesToDataURL(r.bytes, r.mime)}"` : m; });
    }
    printHTML(o = {}) {
      const p = this.page;
      const pn = this.hf.pageNum;
      const mm = (px) => (px / MM).toFixed(1) + 'mm';
      const hdrText = this.hf.header ? this.headerEl.innerText.trim().replace(/\s*\n\s*/g, ' ') : '';
      const ftrText = this.hf.footer ? this.footerEl.innerText.trim().replace(/\s*\n\s*/g, ' ') : '';
      const pnContent = pn ? (pn.fmt === '-n-' ? '"- " counter(page) " -"' : pn.fmt === 'n/N' ? 'counter(page) " / " counter(pages)' : 'counter(page)') : null;
      const box = (pos, align) => (pos === 'top' ? '@top-' : '@bottom-') + (align === 'left' ? 'left' : align === 'right' ? 'right' : 'center');
      const q = (t) => '"' + t.replace(/\\/g, '\\\\').replace(/"/g, '\\"') + '"';
      const fo = !!this.hf.firstOnly;
      let margin = '', first = '', prefix = '';
      if (!fo) {
        if (hdrText) margin += `@top-center{content:${q(hdrText)};font-size:9pt;color:#444}`;
        if (ftrText) margin += `@bottom-left{content:${q(ftrText)};font-size:9pt;color:#444}`;
        if (pn) margin += `${box(pn.pos, pn.align)}{content:${pnContent};font-size:9pt}`;
      } else {
        // 첫 쪽: 머리글을 실제 모양(로고·표 포함)으로 본문 앞에 놓고, 둘째 쪽부터는 보관한 일반 머리글·바닥글
        const restH = this.otherText('header'), restF = this.otherText('footer');
        if (restH) margin += `@top-center{content:${q(restH)};font-size:9pt;color:#444}`;
        if (restF) margin += `@bottom-left{content:${q(restF)};font-size:9pt;color:#444}`;
        const where = pn && pn.where && pn.where.length ? pn.where : ['first', 'default'];
        if (pn && where.includes('default')) margin += `${box(pn.pos, pn.align)}{content:${pnContent};font-size:9pt}`;
        if (this.hf.header && this.headerEl.textContent.trim() + this.headerEl.querySelectorAll('img').length) {
          first += `margin-top:${mm(p.hd)};`;
          prefix = `<div class="ol-fphdr" style="min-height:${Math.max(0, p.mt - p.hd).toFixed(1)}px">${this.inlineImages(this.headerEl.innerHTML)}</div>`;
        }
        first += '@top-center{content:none}@bottom-left{content:none}';
        if (ftrText) first += `@bottom-left{content:${q(ftrText)};font-size:9pt;color:#444}`;
        if (pn && !where.includes('first')) first += `${box(pn.pos, pn.align)}{content:none}`;
        else if (pn && !where.includes('default')) first += `${box(pn.pos, pn.align)}{content:${pnContent};font-size:9pt}`;
      }
      const html = prefix + this.inlineImages(this.body.innerHTML).replace(/<div class="ol-pagebreak"[^>]*><\/div>/g, '<div style="break-after:page"></div>');
      const sizeCss = `${(p.w / MM).toFixed(1)}mm ${(p.h / MM).toFixed(1)}mm`;
      return `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${OL.esc(this.tab ? this.tab.title : '')}</title><style>
@page{size:${sizeCss};margin:${mm(fo && this.eff ? this.eff.mtRest : p.mt)} ${mm(p.mr)} ${mm(p.mb)} ${mm(p.ml)};${margin}}${first ? `@page:first{${first}}` : ''}
${docCSS(this.def, true)}
.doc td,.doc th{border-color:#000}
</style></head><body><div class="doc">${html}</div></body></html>`;
    }
    printJob() {
      return { kind: 'flow', html: this.printHTML(), page: { w: this.page.w, h: this.page.h, mt: this.hf.firstOnly && this.eff ? this.eff.mtRest : this.page.mt, mb: this.page.mb, ml: this.page.ml, mr: this.page.mr, hd: this.page.hd }, header: this.hf.firstOnly ? this.otherText('header') : this.hf.header ? this.headerEl.innerText.trim() : '', footer: this.hf.firstOnly ? this.otherText('footer') : this.hf.footer ? this.footerEl.innerText.trim() : '', footerFirst: this.hf.firstOnly && this.hf.footer ? this.footerEl.innerText.trim() : null, firstHeader: this.hf.firstOnly && this.hf.header ? this.inlineImages(this.headerEl.innerHTML) : null, firstOnly: !!this.hf.firstOnly, pageNum: this.hf.pageNum, title: this.tab.title, css: docCSS(this.def, true), body: this.inlineImages(this.body.innerHTML) };
    }

    /* ----- recovery ----- */
    serialize() {
      return { v: 1, body: this.body.innerHTML, header: this.headerEl.innerHTML, footer: this.footerEl.innerHTML, page: { ...this.page }, def: { ...this.def }, hf: JSON.parse(JSON.stringify(this.hf)), images: Array.from(this.images.entries()).map(([k, v]) => [k, v.bytes, v.mime]) };
    }
    async deserialize(s) {
      const map = {};
      (s.images || []).forEach(([k, bytes, mime]) => { map[k] = this.registerImage(bytes, mime); });
      const fix = (html) => html.replace(/blob:[^"')\s]+/g, (u) => map[u] || u);
      this.page = Object.assign(this.page, s.page || {});
      this.def = Object.assign(this.def, s.def || {});
      this.hf = Object.assign(this.hf, s.hf || {});
      this.body.innerHTML = fix(s.body || '<p><br></p>');
      this.headerEl.innerHTML = fix(s.header || '');
      this.footerEl.innerHTML = fix(s.footer || '');
      this.applyPage();
      this.resetUndo();
    }

    /* ----- zoom / status ----- */
    setZoom(z) {
      this.zoom = OL.clamp(Math.round(z * 100) / 100, 0.25, 4);
      this.pagesEl.style.zoom = this.zoom;
      this.positionImgBox();
    }
    fitWidth() { const w = this.scroll.clientWidth - 48; this.setZoom(w / this.page.w); OL.emit('status'); }
    stats() {
      const t = this.body.innerText || '';
      const words = (t.match(/\S+/g) || []).length;
      const chars = t.replace(/\n/g, '').length;
      const noSpace = t.replace(/\s/g, '').length;
      return { words, chars, noSpace, pages: this.pageCount || 1, paras: OL.$$('p,h1,h2,h3,h4,h5,h6,li', this.body).filter((p) => p.innerText.trim()).length };
    }
    status() {
      const s = this.stats();
      return [`${s.pages}쪽`, `단어 ${s.words.toLocaleString()}개`, `글자 ${s.noSpace.toLocaleString()}자`];
    }
    showStats() {
      const s = this.stats();
      const rows = [['쪽(예상)', s.pages], ['단어', s.words], ['글자 (공백 제외)', s.noSpace], ['글자 (공백 포함)', s.chars], ['단락', s.paras]];
      const tb = h('table', { class: 'kv' }, rows.map(([k, v]) => h('tr', null, h('th', { text: k }), h('td', { text: v.toLocaleString() }))));
      OL.modal({ title: '글자 수', body: tb, buttons: [{ label: '닫기', value: true, primary: true }] });
    }

    /* ----- find provider ----- */
    get finder() {
      const self = this;
      return {
        selectedText: () => { const r = self.range(); return r ? r.toString() : ''; },
        focus: () => { if (self._findRanges && self._findRanges[self._findIdx]) self.restoreSel(self._findRanges[self._findIdx]); else self.focus(); },
        search(q, o) {
          const re = OL.ui.findRegex(q, o);
          const nodes = [];
          let text = '';
          const w = document.createTreeWalker(self.body, NodeFilter.SHOW_TEXT);
          let lastBlock = null;
          while (w.nextNode()) {
            const n = w.currentNode;
            const b = self.blockOf(n);
            if (b !== lastBlock) { text += '\u0001'; lastBlock = b; }
            nodes.push({ n, s: text.length });
            text += n.nodeValue;
          }
          const ranges = [];
          let m;
          const locate = (pos, end) => {
            for (const x of nodes) {
              const L = x.n.length;
              if (!end && pos >= x.s && pos < x.s + L) return { n: x.n, o: pos - x.s };
              if (end && pos > x.s && pos <= x.s + L) return { n: x.n, o: pos - x.s };
            }
            return null;
          };
          while ((m = re.exec(text))) {
            if (!m[0].length) { re.lastIndex++; continue; }
            if (m[0].includes('\u0001')) continue;
            const a = locate(m.index, false), b = locate(m.index + m[0].length, true);
            if (!a || !b) continue;
            const r = document.createRange();
            try { r.setStart(a.n, a.o); r.setEnd(b.n, b.o); ranges.push(r); } catch (e) {}
          }
          self._findRanges = ranges; self._findIdx = 0;
          if (window.CSS && CSS.highlights) { CSS.highlights.set('ol-find', new Highlight(...ranges)); CSS.highlights.delete('ol-find-cur'); }
          return ranges.length;
        },
        go(i) {
          const r = self._findRanges && self._findRanges[i];
          if (!r) return;
          self._findIdx = i;
          if (window.CSS && CSS.highlights) CSS.highlights.set('ol-find-cur', new Highlight(r));
          const rect = r.getBoundingClientRect(), sr = self.scroll.getBoundingClientRect();
          if (rect.top < sr.top + 40 || rect.bottom > sr.bottom - 20) self.scroll.scrollTop += rect.top - sr.top - sr.height / 3;
        },
        replace(i, t) {
          const r = self._findRanges && self._findRanges[i];
          if (!r) return 0;
          self.record();
          r.deleteContents();
          if (t) r.insertNode(document.createTextNode(t));
          r.startContainer.parentNode && r.startContainer.parentNode.normalize && r.startContainer.parentNode.normalize();
          self.changed();
          return 1;
        },
        replaceAll(q, t, o) {
          const n = this.search(q, o);
          if (!n) return 0;
          self.record();
          for (let i = self._findRanges.length - 1; i >= 0; i--) { const r = self._findRanges[i]; r.deleteContents(); if (t) r.insertNode(document.createTextNode(t)); }
          self.body.normalize();
          self.changed();
          return n;
        },
        clear() { if (window.CSS && CSS.highlights) { CSS.highlights.delete('ol-find'); CSS.highlights.delete('ol-find-cur'); } },
      };
    }

    /* ----- ribbon ----- */
    state() {
      const st = {};
      const r = this.range();
      let el = r ? (r.startContainer.nodeType === 3 ? r.startContainer.parentElement : r.startContainer) : null;
      if (el && r && r.startContainer.nodeType === 1 && r.startContainer.childNodes[r.startOffset] && r.startContainer.childNodes[r.startOffset].nodeType === 1) el = r.startContainer.childNodes[r.startOffset];
      if (el) {
        const cs = getComputedStyle(el);
        st.font = firstFamily(cs.fontFamily).replace(/^Malgun Gothic$/i, '맑은 고딕');
        st.size = String(px2pt(pxv(cs.fontSize)));
        st.bold = isBold(cs.fontWeight);
        st.italic = cs.fontStyle === 'italic';
        let u = false, s = false;
        for (let p = el; p && p !== this.active && p !== document.body; p = p.parentElement) { const l = getComputedStyle(p).textDecorationLine; if (l.includes('underline')) u = true; if (l.includes('line-through')) s = true; }
        st.underline = u; st.strike = s;
        st.sup = cs.verticalAlign === 'super'; st.sub = cs.verticalAlign === 'sub';
        const b = this.blockOf(el);
        const ta = b ? getComputedStyle(b).textAlign : 'left';
        st.alignleft = ta === 'left' || ta === 'start'; st.aligncenter = ta === 'center'; st.alignright = ta === 'right' || ta === 'end'; st.alignjustify = ta === 'justify';
        st.ul = !!el.closest('ul'); st.ol = !!el.closest('ol');
        const blk = el.closest('h1,h2,h3,blockquote');
        st.blockstyle = blk ? { H1: '제목 1', H2: '제목 2', H3: '제목 3', BLOCKQUOTE: '인용' }[blk.tagName] : '본문';
      }
      st.undo = { disabled: !this.undoStack.length && !(this.cur && this.snapshot().b !== this.cur.b) };
      st.redo = { disabled: !this.redoStack.length };
      st.outline = !this.outlinePane.hidden;
      st.thumbs = !this.thumbPane.hidden;
      st.hdr = this.hf.header; st.ftr = this.hf.footer; st.firstPg = !!this.hf.firstOnly;
      st.tableops = { disabled: !this.cellAtSel() };
      return st;
    }
    ribbon() {
      const E = this;
      const fontOpts = () => OL.FONTS;
      return {
        tabs: [
          {
            id: 'home', label: '홈', groups: [
              { label: '클립보드', items: [
                { t: 'big', icon: 'paste', label: '붙여넣기', title: '붙여넣기 (Ctrl+V)', cmd: () => OL.app.pasteHint() },
                { t: 'col', items: [{ t: 'btn', icon: 'cut', title: '잘라내기 (Ctrl+X)', cmd: () => E.exec('cut') }, { t: 'btn', icon: 'copy', title: '복사 (Ctrl+C)', cmd: () => document.execCommand('copy') }, { t: 'btn', icon: 'clearformat', title: '서식 지우기', cmd: () => E.clearFormat() }] },
              ] },
              { label: '글꼴', items: [{ t: 'col', items: [
                { t: 'row', items: [
                  { t: 'select', id: 'font', title: '글꼴', width: 128, options: fontOpts, onChange: (v) => E.setFont(v) },
                  { t: 'select', id: 'size', title: '글꼴 크기', width: 54, options: OL.SIZES.map(String), onChange: (v) => E.setSize(v) },
                  { t: 'btn', icon: 'textsize', title: '글꼴 크게 (Ctrl+])', cmd: () => E.growFont(1) },
                  { t: 'btn', icon: 'case', title: '대/소문자 바꾸기', menu: [{ label: '모두 대문자', value: 'upper' }, { label: '모두 소문자', value: 'lower' }, { label: '단어 첫 글자 대문자', value: 'title' }], onMenu: (v) => E.changeCase(v) },
                ] },
                { t: 'row', items: [
                  { t: 'btn', id: 'bold', icon: 'bold', title: '굵게 (Ctrl+B)', cmd: () => E.exec('bold') },
                  { t: 'btn', id: 'italic', icon: 'italic', title: '기울임꼴 (Ctrl+I)', cmd: () => E.exec('italic') },
                  { t: 'btn', id: 'underline', icon: 'underline', title: '밑줄 (Ctrl+U)', cmd: () => E.exec('underline') },
                  { t: 'btn', id: 'strike', icon: 'strike', title: '취소선', cmd: () => E.exec('strikeThrough') },
                  { t: 'btn', id: 'sup', icon: 'sup', title: '위 첨자 (Ctrl+Shift+=)', cmd: () => E.exec('superscript') },
                  { t: 'btn', id: 'sub', icon: 'sub', title: '아래 첨자 (Ctrl+=)', cmd: () => E.exec('subscript') },
                  { t: 'color', id: 'hilite', icon: 'highlight', title: '형광펜', color: '#ffff00', allowNone: true, noneLabel: '형광펜 없음', onPick: (c) => E.setHighlight(c) },
                  { t: 'color', id: 'fore', icon: 'fontcolor', title: '글꼴 색', color: '#c00000', autoLabel: '자동(검정)', onPick: (c) => E.setColor(c) },
                ] },
              ] }] },
              { label: '단락', items: [{ t: 'col', items: [
                { t: 'row', items: [
                  { t: 'split', id: 'ul', icon: 'bullets', title: '글머리 기호', cmd: () => E.list('ul'), menu: [{ label: '● 채운 원', value: 'disc' }, { label: '○ 빈 원', value: 'circle' }, { label: '■ 사각형', value: 'square' }], onMenu: (v) => E.list('ul', v) },
                  { t: 'split', id: 'ol', icon: 'numbering', title: '번호 매기기', cmd: () => E.list('ol'), menu: [{ label: '1. 2. 3.', value: 'decimal' }, { label: '가. 나. 다.', value: 'hangul' }, { label: 'ㄱ. ㄴ. ㄷ.', value: 'hangul-consonant' }, { label: 'a. b. c.', value: 'lower-alpha' }, { label: 'A. B. C.', value: 'upper-alpha' }, { label: 'i. ii. iii.', value: 'lower-roman' }, { label: 'Ⅰ. Ⅱ. Ⅲ.', value: 'upper-roman' }], onMenu: (v) => E.list('ol', v) },
                  { t: 'btn', icon: 'outdent', title: '내어쓰기', cmd: () => E.exec('outdent') },
                  { t: 'btn', icon: 'indent', title: '들여쓰기', cmd: () => E.exec('indent') },
                ] },
                { t: 'row', items: [
                  { t: 'btn', id: 'alignleft', icon: 'alignleft', title: '왼쪽 맞춤 (Ctrl+L)', cmd: () => E.align('left') },
                  { t: 'btn', id: 'aligncenter', icon: 'aligncenter', title: '가운데 맞춤 (Ctrl+E)', cmd: () => E.align('center') },
                  { t: 'btn', id: 'alignright', icon: 'alignright', title: '오른쪽 맞춤 (Ctrl+R)', cmd: () => E.align('right') },
                  { t: 'btn', id: 'alignjustify', icon: 'alignjustify', title: '양쪽 맞춤 (Ctrl+J)', cmd: () => E.align('justify') },
                  { t: 'btn', icon: 'linespacing', title: '줄 및 단락 간격', menu: () => [{ header: '줄 간격' }, ...['1.0', '1.15', '1.3', '1.5', '1.6', '1.8', '2.0', '2.5', '3.0'].map((v) => ({ label: v, value: 'lh:' + v })), { sep: true }, { label: '단락 앞 간격 추가', value: 'sb:12' }, { label: '단락 앞 간격 없애기', value: 'sb:0' }, { label: '단락 뒤 간격 추가', value: 'sa:12' }, { label: '단락 뒤 간격 없애기', value: 'sa:0' }], onMenu: (v) => { const [k, x] = v.split(':'); if (k === 'lh') E.setLineHeight(String(Math.round(parseFloat(x) * LH_FACTOR * 100) / 100)); else E.setSpacing(k === 'sb' ? 'before' : 'after', +x); } },
                ] },
              ] }] },
              { label: '스타일', items: [
                { t: 'select', id: 'blockstyle', title: '스타일', width: 92, options: ['본문', '제목 1', '제목 2', '제목 3', '인용'], onChange: (v) => E.formatBlock({ '본문': 'p', '제목 1': 'h1', '제목 2': 'h2', '제목 3': 'h3', '인용': 'blockquote' }[v] || 'p') },
              ] },
              { label: '편집', items: [{ t: 'col', items: [
                { t: 'btn', icon: 'find', label: '찾기', title: '찾기 (Ctrl+F)', cmd: () => OL.app.openFind(false) },
                { t: 'btn', icon: 'replace', label: '바꾸기', title: '바꾸기 (Ctrl+H)', cmd: () => OL.app.openFind(true) },
              ] }] },
            ],
          },
          {
            id: 'insert', label: '삽입', groups: [
              { label: '페이지', items: [{ t: 'big', icon: 'pagebreak', label: '페이지 나누기', title: '페이지 나누기 (Ctrl+Enter)', cmd: () => E.insertPageBreak() }] },
              { label: '표', items: [{ t: 'big', icon: 'table', label: '표', menu: () => { E._menuSel = E.saveSel(); return [{ node: E.tableGridMenu() }, { sep: true }, { label: '표 삽입…', value: 'dialog' }, { label: '머리글 있는 표 (3×4)', value: 'quick' }]; }, onMenu: async (v) => {
                if (v === 'quick') E.insertTable(4, 3, { header: true });
                if (v === 'dialog') { const r = await OL.form('표 삽입', [{ id: 'c', label: '열 개수', type: 'number', value: 3, min: 1, max: 30 }, { id: 'r', label: '행 개수', type: 'number', value: 3, min: 1, max: 200 }, { id: 'h', label: '첫 행을 머리글로', type: 'checkbox', value: true }]); if (r) { E.restoreSel(E._menuSel); E.insertTable(r.r || 3, r.c || 3, { header: r.h }); } }
              } }] },
              { label: '그림', items: [{ t: 'big', icon: 'image', label: '그림', title: '그림 삽입', cmd: () => E.insertImageFile() }] },
              { label: '링크', items: [{ t: 'big', icon: 'link', label: '링크', title: '링크 (Ctrl+K)', cmd: () => E.insertLink() }] },
              { label: '머리글/바닥글', items: [
                { t: 'big', id: 'hdr', icon: 'header', label: '머리글', cmd: () => { E.record(); E.hf.header = !E.hf.header; E.updateHF(); if (E.hf.header) E.headerEl.focus(); E.markDirty(); } },
                { t: 'big', id: 'ftr', icon: 'footer', label: '바닥글', cmd: () => { E.record(); E.hf.footer = !E.hf.footer; E.updateHF(); if (E.hf.footer) E.footerEl.focus(); E.markDirty(); } },
                { t: 'big', id: 'firstPg', icon: 'header', label: '첫 페이지만', title: '머리글·바닥글을 첫 페이지에만 표시 (Word의 "첫 페이지를 다르게")', cmd: () => { E.hf.firstOnly = !E.hf.firstOnly; E.hf.other = E.hf.firstOnly ? { header: [], footer: [] } : null; E.updateHF(); E.layoutSoon(); E.markDirty(); OL.emit('ribbon-state'); } },
                { t: 'big', icon: 'pagenumber', label: '쪽 번호', menu: () => [{ label: '아래쪽 가운데', value: 'bottom:center' }, { label: '아래쪽 오른쪽', value: 'bottom:right' }, { label: '위쪽 오른쪽', value: 'top:right' }, { sep: true }, { header: '형식' }, { label: '1', value: 'fmt:n', checked: E.hf.pageNum && E.hf.pageNum.fmt === 'n' }, { label: '- 1 -', value: 'fmt:-n-', checked: E.hf.pageNum && E.hf.pageNum.fmt === '-n-' }, { label: '1 / 전체', value: 'fmt:n/N', checked: E.hf.pageNum && E.hf.pageNum.fmt === 'n/N' }, { sep: true }, { label: '쪽 번호 없애기', value: 'none' }], onMenu: (v) => {
                  if (v === 'none') E.hf.pageNum = null;
                  else if (v.startsWith('fmt:')) E.hf.pageNum = Object.assign({ pos: 'bottom', align: 'center' }, E.hf.pageNum || {}, { fmt: v.slice(4) });
                  else { const [pos, align] = v.split(':'); E.hf.pageNum = Object.assign({ fmt: 'n' }, E.hf.pageNum || {}, { pos, align }); }
                  E.updateHF(); E.markDirty();
                } },
              ] },
              { label: '기호', items: [
                { t: 'col', items: [
                  { t: 'btn', icon: 'date', label: '날짜', menu: () => [{ label: OL.today(), value: 'iso' }, { label: OL.today('long'), value: 'long' }, { label: 'YYYY. M. D.', value: 'dot' }, { label: '요일 포함', value: 'longday' }, { label: '현재 시각', value: 'time' }], onMenu: (v) => E.insertDate(v) },
                  { t: 'btn', icon: 'symbol', label: '기호', menu: () => { E._menuSel = E.saveSel(); return [{ node: E.symbolMenu() }]; } },
                  { t: 'btn', icon: 'symbol', label: '특수 문자', title: '특수 문자 창 (Ctrl+F10) — 단위·기호·그리스 문자 등', cmd: () => E.openCharmap() },
                  { t: 'btn', icon: 'hr', label: '가로줄', cmd: () => E.insertHTML('<hr><p><br></p>') },
                ] },
              ] },
            ],
          },
          {
            id: 'layout', label: '레이아웃', groups: [
              { label: '페이지 설정', items: [
                { t: 'big', icon: 'settings', label: '페이지 설정', cmd: () => E.pageSetup() },
                { t: 'big', icon: 'layout', label: '여백', menu: () => Object.keys(MARGINS).map((k) => ({ label: MARGINS[k].label, value: k })), onMenu: (k) => { const m = MARGINS[k]; E.page.mt = m.t * MM; E.page.mb = m.b * MM; E.page.ml = m.l * MM; E.page.mr = m.r * MM; E.applyPage(); E.markDirty(); } },
                { t: 'big', icon: 'autofit', label: '방향', menu: [{ label: '세로', value: 'p' }, { label: '가로', value: 'l' }], onMenu: (v) => { const land = v === 'l'; if (land !== E.page.landscape) { const w = E.page.w; E.page.w = E.page.h; E.page.h = w; E.page.landscape = land; E.applyPage(); E.markDirty(); } } },
              ] },
              { label: '표', items: [
                { t: 'col', items: [
                  { t: 'btn', id: 'tableops', icon: 'insrow', label: '행/열', menu: () => E.tableMenuItems().slice(0, 8), onMenu: (v) => E.runTableMenu(v) },
                  { t: 'btn', icon: 'merge', label: '병합/나누기', menu: [{ label: '오른쪽 셀과 병합', value: 'mergeRight' }, { label: '아래 셀과 병합', value: 'mergeDown' }, { label: '셀 나누기', value: 'split' }], onMenu: (v) => E.runTableMenu(v) },
                  { t: 'btn', icon: 'borders', label: '테두리·음영', menu: [{ label: '셀 음영…', value: 'shade' }, { label: '모든 테두리', value: 'b:all' }, { label: '바깥쪽 테두리', value: 'b:outer' }, { label: '테두리 없음', value: 'b:none' }, { label: '첫 행 머리글 강조', value: 'headerRow' }], onMenu: (v) => E.runTableMenu(v) },
                ] },
              ] },
            ],
          },
          {
            id: 'review', label: '검토', groups: [
              { label: '교정', items: [{ t: 'big', icon: 'count', label: '글자 수', cmd: () => E.showStats() }] },
              { label: '찾기', items: [{ t: 'big', icon: 'find', label: '찾기', cmd: () => OL.app.openFind(false) }, { t: 'big', icon: 'replace', label: '바꾸기', cmd: () => OL.app.openFind(true) }] },
              { label: '비교', items: [{ t: 'big', icon: 'compare', label: '문서 비교', title: '이 문서와 다른 문서를 비교해 달라진 곳을 표시합니다', cmd: () => OL.compare.start(E) }] },
            ],
          },
          {
            id: 'view', label: '보기', groups: [
              { label: '표시', items: [{ t: 'big', id: 'thumbs', icon: 'thumbs', label: '쪽 미리보기', title: '왼쪽에 쪽 미리보기 창을 보이거나 숨깁니다', cmd: () => E.toggleThumbs() }, { t: 'big', id: 'outline', icon: 'outline', label: '탐색 창', cmd: () => E.toggleOutline() }] },
              { label: '확대/축소', items: [
                { t: 'big', icon: 'zoomin', label: '100%', cmd: () => { E.setZoom(1); OL.emit('status'); } },
                { t: 'big', icon: 'autofit', label: '페이지 너비', cmd: () => E.fitWidth() },
              ] },
            ],
          },
          {
            id: 'link', label: '연계', cls: 'accent', groups: [
              { label: '프레젠테이션', items: [{ t: 'big', icon: 'sendppt', label: '슬라이드 만들기', title: '제목 1·2 구조로 프레젠테이션을 만듭니다', cmd: () => OL.bridge.wordToPpt(E) }] },
              { label: '스프레드시트', items: [{ t: 'big', icon: 'excel', label: '표를 시트로', title: '커서가 있는 표(또는 첫 표)를 새 스프레드시트로 보냅니다', cmd: () => OL.bridge.wordTableToExcel(E) }] },
            ],
          },
        ],
      };
    }
    destroy() { this.images.forEach((v, k) => URL.revokeObjectURL(k)); }
  }

  function detectEncoding(ab) {
    const b = new Uint8Array(ab.slice ? ab.slice(0, 4) : ab);
    if (b[0] === 0xff && b[1] === 0xfe) return 'utf-16le';
    if (b[0] === 0xfe && b[1] === 0xff) return 'utf-16be';
    try { new TextDecoder('utf-8', { fatal: true }).decode(ab); return 'utf-8'; } catch (e) { return 'euc-kr'; }
  }
  function mdToHTML(md) {
    const lines = md.replace(/\r/g, '').split('\n');
    let out = '', list = null;
    const inl = (s) => OL.esc(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/\*(.+?)\*/g, '<i>$1</i>').replace(/`(.+?)`/g, '<code>$1</code>').replace(/\[([^\]]+)\]\((https?:[^)]+)\)/g, '<a href="$2">$1</a>');
    const close = () => { if (list) { out += `</${list}>`; list = null; } };
    for (const l of lines) {
      let m;
      if ((m = /^(#{1,6})\s+(.*)$/.exec(l))) { close(); const n = Math.min(3, m[1].length); out += `<h${n}>${inl(m[2])}</h${n}>`; }
      else if ((m = /^\s*[-*+]\s+(.*)$/.exec(l))) { if (list !== 'ul') { close(); out += '<ul>'; list = 'ul'; } out += `<li>${inl(m[1])}</li>`; }
      else if ((m = /^\s*\d+[.)]\s+(.*)$/.exec(l))) { if (list !== 'ol') { close(); out += '<ol>'; list = 'ol'; } out += `<li>${inl(m[1])}</li>`; }
      else if (/^>\s?/.test(l)) { close(); out += `<blockquote>${inl(l.replace(/^>\s?/, ''))}</blockquote>`; }
      else if (/^(-{3,}|\*{3,})$/.test(l.trim())) { close(); out += '<hr>'; }
      else { close(); out += `<p>${inl(l) || '<br>'}</p>`; }
    }
    close();
    return out || '<p><br></p>';
  }

  OL.WordEditor = WordEditor;
  OL.word = { docCSS, sanitize, readDocxMeta, Normalizer, LH_FACTOR, MM };
})();
