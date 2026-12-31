/* 오피스 라이트 — 프레젠테이션 모델 · 도형 · pptx 읽기/쓰기 */
(function () {
  'use strict';
  const OL = window.OL;
  const EMU = 9525; // EMU per px (96dpi)
  const PT = 96 / 72;

  /* ---------- shape geometry (SVG path for w×h box) ---------- */
  const SHAPES = {
    rect: { label: '사각형', path: (w, h) => `M0 0H${w}V${h}H0Z` },
    roundRect: { label: '둥근 사각형', path: (w, h) => { const r = Math.min(w, h) * 0.16; return `M${r} 0H${w - r}Q${w} 0 ${w} ${r}V${h - r}Q${w} ${h} ${w - r} ${h}H${r}Q0 ${h} 0 ${h - r}V${r}Q0 0 ${r} 0Z`; } },
    ellipse: { label: '타원', path: (w, h) => `M${w / 2} 0A${w / 2} ${h / 2} 0 1 1 ${w / 2} ${h}A${w / 2} ${h / 2} 0 1 1 ${w / 2} 0Z` },
    triangle: { label: '삼각형', path: (w, h) => `M${w / 2} 0L${w} ${h}H0Z` },
    rtTriangle: { label: '직각 삼각형', path: (w, h) => `M0 0L${w} ${h}H0Z` },
    diamond: { label: '마름모', path: (w, h) => `M${w / 2} 0L${w} ${h / 2}L${w / 2} ${h}L0 ${h / 2}Z` },
    parallelogram: { label: '평행 사변형', path: (w, h) => { const d = w * 0.25; return `M${d} 0H${w}L${w - d} ${h}H0Z`; } },
    trapezoid: { label: '사다리꼴', path: (w, h) => { const d = w * 0.25; return `M${d} 0H${w - d}L${w} ${h}H0Z`; } },
    pentagon: { label: '오각형 화살표', path: (w, h) => { const d = Math.min(w * 0.35, h * 0.5); return `M0 0H${w - d}L${w} ${h / 2}L${w - d} ${h}H0Z`; } },
    homePlate: { label: '오각형 화살표', path: (w, h) => SHAPES.pentagon.path(w, h) },
    chevron: { label: '갈매기형', path: (w, h) => { const d = Math.min(w * 0.35, h * 0.5); return `M0 0H${w - d}L${w} ${h / 2}L${w - d} ${h}H0L${d} ${h / 2}Z`; } },
    hexagon: { label: '육각형', path: (w, h) => { const d = w * 0.25; return `M${d} 0H${w - d}L${w} ${h / 2}L${w - d} ${h}H${d}L0 ${h / 2}Z`; } },
    octagon: { label: '팔각형', path: (w, h) => { const d = Math.min(w, h) * 0.29; return `M${d} 0H${w - d}L${w} ${d}V${h - d}L${w - d} ${h}H${d}L0 ${h - d}V${d}Z`; } },
    rightArrow: { label: '오른쪽 화살표', path: (w, h) => { const hw = Math.min(w * 0.4, h * 0.5); return `M0 ${h * 0.25}H${w - hw}V0L${w} ${h / 2}L${w - hw} ${h}V${h * 0.75}H0Z`; } },
    leftArrow: { label: '왼쪽 화살표', path: (w, h) => { const hw = Math.min(w * 0.4, h * 0.5); return `M${w} ${h * 0.25}H${hw}V0L0 ${h / 2}L${hw} ${h}V${h * 0.75}H${w}Z`; } },
    upArrow: { label: '위쪽 화살표', path: (w, h) => { const hh = Math.min(h * 0.4, w * 0.5); return `M${w * 0.25} ${h}V${hh}H0L${w / 2} 0L${w} ${hh}H${w * 0.75}V${h}Z`; } },
    downArrow: { label: '아래쪽 화살표', path: (w, h) => { const hh = Math.min(h * 0.4, w * 0.5); return `M${w * 0.25} 0V${h - hh}H0L${w / 2} ${h}L${w} ${h - hh}H${w * 0.75}V0Z`; } },
    leftRightArrow: { label: '양쪽 화살표', path: (w, h) => { const hw = Math.min(w * 0.25, h * 0.5); return `M0 ${h / 2}L${hw} 0V${h * 0.25}H${w - hw}V0L${w} ${h / 2}L${w - hw} ${h}V${h * 0.75}H${hw}V${h}Z`; } },
    star5: { label: '별', path: (w, h) => { let d = ''; for (let i = 0; i < 10; i++) { const a = -Math.PI / 2 + (i * Math.PI) / 5; const r = i % 2 ? 0.4 : 1; d += (i ? 'L' : 'M') + (w / 2 + (Math.cos(a) * w * r) / 2).toFixed(1) + ' ' + (h / 2 + (Math.sin(a) * h * r) / 2 + h * 0.05).toFixed(1); } return d + 'Z'; } },
    wedgeRectCallout: { label: '말풍선', path: (w, h) => `M0 0H${w}V${h * 0.75}H${w * 0.42}L${w * 0.2} ${h}L${w * 0.25} ${h * 0.75}H0Z` },
    wedgeRoundRectCallout: { label: '둥근 말풍선', path: (w, h) => { const r = Math.min(w, h) * 0.12, b = h * 0.75; return `M${r} 0H${w - r}Q${w} 0 ${w} ${r}V${b - r}Q${w} ${b} ${w - r} ${b}H${w * 0.42}L${w * 0.2} ${h}L${w * 0.25} ${b}H${r}Q0 ${b} 0 ${b - r}V${r}Q0 0 ${r} 0Z`; } },
    flowChartProcess: { label: '순서도: 처리', path: (w, h) => SHAPES.rect.path(w, h) },
    flowChartDecision: { label: '순서도: 판단', path: (w, h) => SHAPES.diamond.path(w, h) },
    flowChartTerminator: { label: '순서도: 단말', path: (w, h) => { const r = Math.min(h / 2, w / 2); return `M${r} 0H${w - r}A${r} ${h / 2} 0 0 1 ${w - r} ${h}H${r}A${r} ${h / 2} 0 0 1 ${r} 0Z`; } },
    plus: { label: '더하기', path: (w, h) => { const a = w * 0.33, b = h * 0.33; return `M${a} 0H${w - a}V${b}H${w}V${h - b}H${w - a}V${h}H${a}V${h - b}H0V${b}H${a}Z`; } },
    heart: { label: '하트', path: (w, h) => `M${w / 2} ${h * 0.25}C${w / 2} 0 0 0 0 ${h * 0.3}C0 ${h * 0.6} ${w / 2} ${h * 0.8} ${w / 2} ${h}C${w / 2} ${h * 0.8} ${w} ${h * 0.6} ${w} ${h * 0.3}C${w} 0 ${w / 2} 0 ${w / 2} ${h * 0.25}Z` },
    donut: { label: '도넛', path: (w, h) => { const t = Math.min(w, h) * 0.25; return SHAPES.ellipse.path(w, h) + `M${w / 2} ${t}A${w / 2 - t} ${h / 2 - t} 0 1 0 ${w / 2} ${h - t}A${w / 2 - t} ${h / 2 - t} 0 1 0 ${w / 2} ${t}Z`; } },
    snip1Rect: { label: '모서리 잘린 사각형', path: (w, h) => { const d = Math.min(w, h) * 0.17; return `M0 0H${w - d}L${w} ${d}V${h}H0Z`; } },
  };
  const SHAPE_MENU = ['rect', 'roundRect', 'ellipse', 'triangle', 'rtTriangle', 'diamond', 'parallelogram', 'trapezoid', 'pentagon', 'chevron', 'hexagon', 'octagon', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'leftRightArrow', 'star5', 'wedgeRectCallout', 'wedgeRoundRectCallout', 'flowChartTerminator', 'plus', 'heart', 'snip1Rect'];
  const PPTX_SHAPE = { rect: 'rect', roundRect: 'roundRect', ellipse: 'ellipse', triangle: 'triangle', rtTriangle: 'rtTriangle', diamond: 'diamond', parallelogram: 'parallelogram', trapezoid: 'trapezoid', pentagon: 'homePlate', homePlate: 'homePlate', chevron: 'chevron', hexagon: 'hexagon', octagon: 'octagon', rightArrow: 'rightArrow', leftArrow: 'leftArrow', upArrow: 'upArrow', downArrow: 'downArrow', leftRightArrow: 'leftRightArrow', star5: 'star5', wedgeRectCallout: 'wedgeRectCallout', wedgeRoundRectCallout: 'wedgeRoundRectCallout', flowChartProcess: 'flowChartProcess', flowChartDecision: 'flowChartDecision', flowChartTerminator: 'flowChartTerminator', plus: 'mathPlus', heart: 'heart', donut: 'donut', snip1Rect: 'snip1Rect' };

  /* ---------- colour helpers ---------- */
  function hexToRgb(h) { h = h.replace('#', ''); return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)]; }
  function rgbToHex(r, g, b) { return '#' + [r, g, b].map((x) => Math.round(Math.max(0, Math.min(255, x))).toString(16).padStart(2, '0')).join(''); }
  function rgb2hsl(r, g, b) { r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let hh = 0, s = 0; const l = (mx + mn) / 2; if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); hh = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; hh /= 6; } return [hh, s, l]; }
  function hsl2rgb(hh, s, l) { if (!s) return [l * 255, l * 255, l * 255]; const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q; const f = (t) => { if (t < 0) t += 1; if (t > 1) t -= 1; if (t < 1 / 6) return p + (q - p) * 6 * t; if (t < 1 / 2) return q; if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6; return p; }; return [f(hh + 1 / 3) * 255, f(hh) * 255, f(hh - 1 / 3) * 255]; }
  // Office applies tint/shade in linear light (sRGB → linear → mix → sRGB)
  function toL(x) { x /= 255; return x <= 0.04045 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4); }
  function toS(x) { x = Math.max(0, Math.min(1, x)); return 255 * (x <= 0.0031308 ? x * 12.92 : 1.055 * Math.pow(x, 1 / 2.4) - 0.055); }
  function tintHex(hex, v) { const [r, g, b] = hexToRgb(hex); return rgbToHex(...[r, g, b].map((x) => toS(toL(x) * v + (1 - v)))); }
  function applyMods(hex, el) {
    let [r, g, b] = hexToRgb(hex);
    let alpha = 1;
    for (const m of Array.from(el.children)) {
      const v = +(m.getAttribute('val') || 0) / 100000;
      switch (m.localName) {
        case 'lumMod': { const [hh, s, l] = rgb2hsl(r, g, b); [r, g, b] = hsl2rgb(hh, s, Math.min(1, l * v)); break; }
        case 'lumOff': { const [hh, s, l] = rgb2hsl(r, g, b); [r, g, b] = hsl2rgb(hh, s, Math.min(1, l + v)); break; }
        case 'tint': [r, g, b] = [r, g, b].map((x) => toS(toL(x) * v + (1 - v))); break;
        case 'shade': [r, g, b] = [r, g, b].map((x) => toS(toL(x) * v)); break;
        case 'satMod': { const [hh, s, l] = rgb2hsl(r, g, b); [r, g, b] = hsl2rgb(hh, Math.min(1, s * v), l); break; }
        case 'alpha': alpha = v; break;
      }
    }
    return { hex: rgbToHex(r, g, b), alpha };
  }
  const PRESET = { black: '000000', white: 'ffffff', red: 'ff0000', green: '008000', blue: '0000ff', yellow: 'ffff00', gray: '808080', grey: '808080', orange: 'ffa500', darkBlue: '00008b', lightGray: 'd3d3d3' };

  /* ---------- presentation model helpers ---------- */
  function newPres(w, h) { return { w: w || 1280, h: h || 720, slides: [], theme: { font: '맑은 고딕', head: '맑은 고딕', accent: ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'], dk: '#000000', lt: '#ffffff' } }; }
  function run(t, o) { return Object.assign({ t }, o || {}); }
  function para(text, o, ro) { return Object.assign({ align: 'left', runs: text == null ? [] : [run(text, ro)] }, o || {}); }
  function paraText(p) { return p.runs.map((r) => r.t).join(''); }
  function elText(el) { return (el.paras || []).map(paraText).join('\n'); }
  function clone(o) {
    if (o instanceof Uint8Array) return o;
    if (Array.isArray(o)) return o.map(clone);
    if (o && typeof o === 'object') { const r = {}; for (const k in o) r[k] = clone(o[k]); return r; }
    return o;
  }

  /* ---------- pptx import ---------- */
  async function importPptx(ab) {
    await OL.need('zip');
    const zip = await JSZip.loadAsync(ab);
    const P = new DOMParser();
    const cache = {};
    const xml = async (p) => { if (p in cache) return cache[p]; const f = zip.file(p); cache[p] = f ? P.parseFromString(await f.async('string'), 'application/xml') : null; return cache[p]; };
    const resolve = (base, target) => {
      if (/^[a-z]+:/i.test(target)) return target;
      const parts = (target.startsWith('/') ? [] : base.split('/').slice(0, -1)).concat(target.replace(/^\//, '').split('/'));
      const out = [];
      parts.forEach((p) => { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); });
      return out.join('/');
    };
    const relsOf = async (p) => {
      const dir = p.replace(/[^/]+$/, ''), name = p.split('/').pop();
      const d = await xml(dir + '_rels/' + name + '.rels');
      const m = {};
      if (d) Array.from(d.getElementsByTagName('Relationship')).forEach((r) => { m[r.getAttribute('Id')] = { target: r.getAttribute('TargetMode') === 'External' ? r.getAttribute('Target') : resolve(p, r.getAttribute('Target')), type: (r.getAttribute('Type') || '').split('/').pop(), external: r.getAttribute('TargetMode') === 'External' }; });
      return m;
    };
    const ch = (el, name) => (el ? Array.from(el.children).find((c) => c.localName === name) || null : null);
    const chs = (el, name) => (el ? Array.from(el.children).filter((c) => c.localName === name) : []);
    const path = (el, ...names) => { let e = el; for (const n of names) { e = ch(e, n); if (!e) return null; } return e; };
    const attr = (el, n) => (el ? el.getAttribute(n) : null);
    const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const rAttr = (el, n) => (el ? el.getAttributeNS(RNS, n) || el.getAttribute('r:' + n) : null);

    const presPath = 'ppt/presentation.xml';
    const pres = await xml(presPath);
    if (!pres) throw new Error('pptx 파일 구조를 읽을 수 없습니다.');
    const presRels = await relsOf(presPath);
    const sz = pres.getElementsByTagNameNS('*', 'sldSz')[0];
    const W = sz ? Math.round(+sz.getAttribute('cx') / EMU) : 1280, H = sz ? Math.round(+sz.getAttribute('cy') / EMU) : 720;
    const out = newPres(W, H);
    const sldIds = Array.from(pres.getElementsByTagNameNS('*', 'sldId'));
    const warnings = new Set();
    const tsRel = Object.values(presRels).find((r) => r.type === 'tableStyles');
    const tblStyles = tsRel ? await xml(tsRel.target) : null;

    // theme (from first master)
    let theme = { colors: {}, major: {}, minor: {} };
    const masterIds = Array.from(pres.getElementsByTagNameNS('*', 'sldMasterId'));
    const themeCache = {};
    const loadTheme = async (masterPath) => {
      if (themeCache[masterPath]) return themeCache[masterPath];
      const mr = await relsOf(masterPath);
      const tRel = Object.values(mr).find((r) => r.type === 'theme');
      const t = { colors: {}, major: {}, minor: {} };
      if (tRel) {
        const td = await xml(tRel.target);
        if (td) {
          const cs = td.getElementsByTagNameNS('*', 'clrScheme')[0];
          if (cs) Array.from(cs.children).forEach((c) => { const s = ch(c, 'srgbClr'), y = ch(c, 'sysClr'); t.colors[c.localName] = '#' + ((s && s.getAttribute('val')) || (y && (y.getAttribute('lastClr') || (y.getAttribute('val') === 'window' ? 'FFFFFF' : '000000'))) || '000000').toLowerCase(); });
          const fs = td.getElementsByTagNameNS('*', 'fontScheme')[0];
          if (fs) ['majorFont', 'minorFont'].forEach((k) => {
            const f = ch(fs, k);
            if (!f) return;
            const hang = chs(f, 'font').find((x) => x.getAttribute('script') === 'Hang');
            t[k === 'majorFont' ? 'major' : 'minor'] = { latin: attr(ch(f, 'latin'), 'typeface') || '', ea: (hang && hang.getAttribute('typeface')) || attr(ch(f, 'ea'), 'typeface') || '' };
          });
        }
      }
      themeCache[masterPath] = t;
      return t;
    };
    if (masterIds[0]) { const rel = presRels[rAttr(masterIds[0], 'id')]; if (rel) theme = await loadTheme(rel.target); }
    out.theme.font = theme.minor.ea || theme.minor.latin || '맑은 고딕';
    out.theme.head = theme.major.ea || theme.major.latin || out.theme.font;
    out.theme.accent = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'].map((k) => theme.colors[k] || '#4472c4');

    for (const sid of sldIds) {
      const rel = presRels[rAttr(sid, 'id')];
      if (!rel) continue;
      const sPath = rel.target;
      const sDoc = await xml(sPath);
      if (!sDoc) continue;
      const sRels = await relsOf(sPath);
      const layRel = Object.values(sRels).find((r) => r.type === 'slideLayout');
      const lPath = layRel && layRel.target;
      const lDoc = lPath ? await xml(lPath) : null;
      const lRels = lPath ? await relsOf(lPath) : {};
      const mRel = Object.values(lRels).find((r) => r.type === 'slideMaster');
      const mPath = mRel && mRel.target;
      const mDoc = mPath ? await xml(mPath) : null;
      const mRels = mPath ? await relsOf(mPath) : {};
      const th = mPath ? await loadTheme(mPath) : theme;
      // colour map
      const clrMapEl = mDoc && mDoc.getElementsByTagNameNS('*', 'clrMap')[0];
      const clrMap = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
      if (clrMapEl) Array.from(clrMapEl.attributes).forEach((a) => { clrMap[a.name] = a.value; });
      const ctxBase = { th, clrMap };
      const colorOf = (el, ctx) => {
        if (!el) return null;
        const c = el.localName === 'solidFill' ? el.firstElementChild : el;
        if (!c) return null;
        let hex = null;
        switch (c.localName) {
          case 'srgbClr': hex = '#' + c.getAttribute('val').toLowerCase(); break;
          case 'sysClr': hex = '#' + (c.getAttribute('lastClr') || '000000').toLowerCase(); break;
          case 'prstClr': hex = '#' + (PRESET[c.getAttribute('val')] || '000000'); break;
          case 'scrgbClr': hex = rgbToHex((+c.getAttribute('r') / 100000) * 255, (+c.getAttribute('g') / 100000) * 255, (+c.getAttribute('b') / 100000) * 255); break;
          case 'schemeClr': {
            let v = c.getAttribute('val');
            if (v === 'phClr') { hex = (ctx && ctx.phClr) || '#000000'; break; }
            if (clrMap[v]) v = clrMap[v];
            hex = th.colors[v] || (v === 'dk1' ? '#000000' : v === 'lt1' ? '#ffffff' : '#4472c4');
            break;
          }
          default: return null;
        }
        const r = applyMods(hex, c);
        return r.alpha < 0.05 ? null : r.hex;
      };
      const fillAlpha = (spPr, styleEl) => {
        let c = null;
        if (spPr) {
          if (ch(spPr, 'noFill') || ch(spPr, 'gradFill') || ch(spPr, 'pattFill') || ch(spPr, 'blipFill') || ch(spPr, 'grpFill')) return 1;
          const sf = ch(spPr, 'solidFill'); if (sf) c = sf.firstElementChild;
        }
        if (!c && !(spPr && ch(spPr, 'solidFill'))) { const fr = styleEl && ch(styleEl, 'fillRef'); if (fr && +fr.getAttribute('idx') > 0) c = fr.firstElementChild; }
        const a = c && ch(c, 'alpha');
        return a ? Math.max(0, Math.min(1, +a.getAttribute('val') / 100000)) : 1;
      };
      const fillOf = (spPr, styleEl, ctx) => {
        if (spPr) {
          if (ch(spPr, 'noFill')) return null;
          const sf = ch(spPr, 'solidFill'); if (sf) return colorOf(sf, ctx);
          const gf = ch(spPr, 'gradFill'); if (gf) { const gs = gf.getElementsByTagNameNS('*', 'gs'); if (gs.length) return colorOf(gs[Math.floor(gs.length / 2)].firstElementChild, ctx); }
          const pf = ch(spPr, 'pattFill'); if (pf) return colorOf(ch(ch(pf, 'fgClr'), 'srgbClr') || (ch(pf, 'fgClr') || {}).firstElementChild, ctx);
          if (ch(spPr, 'grpFill') && ctx && ctx.grpFill !== undefined) return ctx.grpFill;
        }
        const fr = styleEl && ch(styleEl, 'fillRef');
        if (fr && +fr.getAttribute('idx') > 0 && fr.firstElementChild) return colorOf(fr.firstElementChild, ctx);
        return undefined;
      };
      const lineOf = (spPr, styleEl, ctx) => {
        const ln = spPr && ch(spPr, 'ln');
        let color, w = 1, dash = 'solid';
        const lr = styleEl && ch(styleEl, 'lnRef');
        if (ln) {
          if (ch(ln, 'noFill')) return null;
          const sf = ch(ln, 'solidFill');
          if (sf) color = colorOf(sf, ctx);
          if (ln.getAttribute('w')) w = Math.max(0.5, +ln.getAttribute('w') / EMU);
          const pd = ch(ln, 'prstDash'); if (pd) { const v = pd.getAttribute('val'); dash = /dot/i.test(v) && !/dash/i.test(v) ? 'dot' : v === 'solid' ? 'solid' : 'dash'; }
          const head = ch(ln, 'headEnd'), tail = ch(ln, 'tailEnd');
          const arrows = { head: head && head.getAttribute('type') && head.getAttribute('type') !== 'none', tail: tail && tail.getAttribute('type') && tail.getAttribute('type') !== 'none' };
          if (!color && lr && +lr.getAttribute('idx') > 0 && lr.firstElementChild) color = colorOf(lr.firstElementChild, ctx);
          if (!color) return null;
          return { color, w, dash, head: arrows.head, tail: arrows.tail };
        }
        if (lr && +lr.getAttribute('idx') > 0 && lr.firstElementChild) { color = colorOf(lr.firstElementChild, ctx); if (color) return { color, w: 1, dash }; }
        return undefined;
      };
      const bgOf = async (doc, rels) => {
        const bg = doc && doc.getElementsByTagNameNS('*', 'bg')[0];
        if (!bg) return null;
        const pr = ch(bg, 'bgPr');
        if (pr) {
          const sf = ch(pr, 'solidFill'); if (sf) return { color: colorOf(sf) };
          const gf = ch(pr, 'gradFill'); if (gf) { const gs = gf.getElementsByTagNameNS('*', 'gs'); const cols = Array.from(gs).map((g) => colorOf(g.firstElementChild)).filter(Boolean); if (cols.length) return { color: cols[0], grad: cols.length > 1 ? cols : null }; }
          const bf = ch(pr, 'blipFill');
          if (bf) { const blip = ch(bf, 'blip'); const r = rels[rAttr(blip, 'embed')]; if (r) { const f = zip.file(r.target); if (f) return { img: { bytes: await f.async('uint8array'), mime: mimeOf(r.target) } }; } }
        }
        const ref = ch(bg, 'bgRef');
        if (ref && ref.firstElementChild) return { color: colorOf(ref.firstElementChild) };
        return null;
      };
      const showMasterSp = (doc) => { const c = doc && doc.getElementsByTagNameNS('*', 'cSld')[0]; const root = doc && doc.documentElement; return !(root && root.getAttribute('showMasterSp') === '0'); };
      // placeholder lookup
      const phList = (doc) => {
        const tree = doc && doc.getElementsByTagNameNS('*', 'spTree')[0];
        if (!tree) return [];
        return Array.from(tree.getElementsByTagNameNS('*', 'sp')).map((sp) => { const ph = sp.getElementsByTagNameNS('*', 'ph')[0]; return ph ? { sp, type: ph.getAttribute('type') || 'obj', idx: ph.getAttribute('idx') } : null; }).filter(Boolean);
      };
      const layPh = phList(lDoc), masPh = phList(mDoc);
      const normType = (t) => (t === 'ctrTitle' ? 'title' : t === 'subTitle' || t === 'obj' || !t ? 'body' : t);
      const findPh = (list, type, idx) => list.find((p) => idx != null && p.idx === idx && (normType(p.type) === normType(type) || type === 'obj' || p.type === 'obj')) || list.find((p) => normType(p.type) === normType(type)) || (idx != null ? list.find((p) => p.idx === idx) : null);
      // text style levels
      const txStyles = mDoc && mDoc.getElementsByTagNameNS('*', 'txStyles')[0];
      const lvlProps = (lst) => {
        const out2 = {};
        if (!lst) return out2;
        for (let i = 1; i <= 9; i++) { const l = ch(lst, `lvl${i}pPr`); if (l) out2[i - 1] = l; }
        const def = ch(lst, 'defPPr'); if (def) out2.def = def;
        return out2;
      };
      const readPPr = (pPr, base, ctx) => {
        const o = Object.assign({}, base);
        if (!pPr) return o;
        if (pPr.getAttribute('algn')) o.align = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[pPr.getAttribute('algn')] || 'left';
        if (pPr.getAttribute('marL') != null) o.marL = +pPr.getAttribute('marL') / EMU;
        if (pPr.getAttribute('indent') != null) o.indent = +pPr.getAttribute('indent') / EMU;
        const ls = path(pPr, 'lnSpc', 'spcPct'); if (ls) o.lh = +ls.getAttribute('val') / 100000;
        const lsp = path(pPr, 'lnSpc', 'spcPts'); if (lsp) o.lhPt = +lsp.getAttribute('val') / 100;
        const sb = path(pPr, 'spcBef', 'spcPts'); if (sb) o.sb = +sb.getAttribute('val') / 100;
        const sbp = path(pPr, 'spcBef', 'spcPct'); if (sbp) o.sbPct = +sbp.getAttribute('val') / 100000;
        const sa = path(pPr, 'spcAft', 'spcPts'); if (sa) o.sa = +sa.getAttribute('val') / 100;
        if (ch(pPr, 'buNone')) o.bullet = null;
        const bc = ch(pPr, 'buChar'); if (bc) o.bullet = { char: bc.getAttribute('char') || '•' };
        const ba = ch(pPr, 'buAutoNum'); if (ba) o.bullet = { num: ba.getAttribute('type') || 'arabicPeriod', start: +(ba.getAttribute('startAt') || 1) };
        const bcl = ch(pPr, 'buClr'); if (bcl) o.buColor = colorOf(bcl.firstElementChild, ctx);
        const d = ch(pPr, 'defRPr'); if (d) o.rpr = readRPr(d, o.rpr || {}, ctx);
        return o;
      };
      const fontName = (tf) => {
        if (!tf) return null;
        if (tf === '+mj-lt') return th.major.latin || null;
        if (tf === '+mn-lt') return th.minor.latin || null;
        if (tf === '+mj-ea') return th.major.ea || null;
        if (tf === '+mn-ea') return th.minor.ea || null;
        if (tf.startsWith('+')) return null;
        return tf;
      };
      const readRPr = (r, base, ctx, rels) => {
        const o = Object.assign({}, base);
        if (!r) return o;
        if (r.getAttribute('sz')) o.size = +r.getAttribute('sz') / 100;
        if (r.getAttribute('b') != null) o.b = r.getAttribute('b') === '1' || r.getAttribute('b') === 'true';
        if (r.getAttribute('i') != null) o.i = r.getAttribute('i') === '1' || r.getAttribute('i') === 'true';
        if (r.getAttribute('u') != null) o.u = r.getAttribute('u') !== 'none';
        if (r.getAttribute('strike') != null) o.s = r.getAttribute('strike') !== 'noStrike';
        if (r.getAttribute('baseline')) { const b = +r.getAttribute('baseline'); o.va = b > 0 ? 'super' : b < 0 ? 'sub' : null; }
        const sf = ch(r, 'solidFill'); if (sf) o.color = colorOf(sf, ctx);
        const gf = ch(r, 'gradFill'); if (gf) { const g = gf.getElementsByTagNameNS('*', 'gs')[0]; if (g) o.color = colorOf(g.firstElementChild, ctx); }
        const hl = ch(r, 'highlight'); if (hl) o.hl = colorOf(hl.firstElementChild, ctx);
        const lat = ch(r, 'latin'); if (lat) { const f = fontName(lat.getAttribute('typeface')); if (f) o.font = f; }
        const ea = ch(r, 'ea'); if (ea) { const f = fontName(ea.getAttribute('typeface')); if (f) o.fontEA = f; }
        const hc = ch(r, 'hlinkClick'); if (hc && rels) { const rl = rels[rAttr(hc, 'id')]; if (rl && rl.external) o.link = rl.target; }
        return o;
      };
      // resolve level styles for a shape
      const levelChain = (kind, lists, ctx) => {
        const styleRoot = txStyles ? ch(txStyles, kind === 'title' ? 'titleStyle' : kind === 'other' ? 'otherStyle' : 'bodyStyle') : null;
        const chain = [lvlProps(styleRoot)].concat(lists.map(lvlProps));
        const levels = [];
        for (let i = 0; i < 9; i++) {
          let o = { align: 'left', marL: 0, indent: 0, rpr: { size: 18 } };
          chain.forEach((L) => { if (L.def) o = readPPr(L.def, o, ctx); if (L[i]) o = readPPr(L[i], o, ctx); });
          levels.push(o);
        }
        return levels;
      };
      const readTx = (txBody, kind, inherit, ctx, rels, defaultColor) => {
        const bodyPr = ch(txBody, 'bodyPr');
        const lst = ch(txBody, 'lstStyle');
        const levels = levelChain(kind, inherit.lists.concat([lst]), ctx);
        const bp = Object.assign({}, inherit.bodyPr);
        const readBP = (b) => {
          if (!b) return;
          ['lIns', 'tIns', 'rIns', 'bIns'].forEach((k) => { if (b.getAttribute(k) != null) bp[k] = +b.getAttribute(k) / EMU; });
          if (b.getAttribute('anchor')) bp.anchor = b.getAttribute('anchor');
          if (b.getAttribute('wrap')) bp.wrap = b.getAttribute('wrap');
          if (b.getAttribute('vert') && b.getAttribute('vert') !== 'horz') bp.vert = b.getAttribute('vert');
          const na = ch(b, 'normAutofit'); if (na) { bp.fontScale = na.getAttribute('fontScale') ? +na.getAttribute('fontScale') / 100000 : 1; bp.lnRed = na.getAttribute('lnSpcReduction') ? +na.getAttribute('lnSpcReduction') / 100000 : 0; }
          if (ch(b, 'spAutoFit')) bp.spAuto = true;
        };
        readBP(bodyPr);
        const scale = bp.fontScale || 1;
        const paras = [];
        chs(txBody, 'p').forEach((p) => {
          const pPr = ch(p, 'pPr');
          const lvl = pPr && pPr.getAttribute('lvl') ? +pPr.getAttribute('lvl') : 0;
          const base = levels[Math.min(lvl, 8)];
          const pp = readPPr(pPr, base, ctx);
          const baseR = Object.assign({}, pp.rpr || {}, defaultColor ? { color: defaultColor } : {});
          const runs = [];
          Array.from(p.children).forEach((c) => {
            if (c.localName === 'r' || c.localName === 'fld') {
              const t = (ch(c, 't') || {}).textContent || '';
              const ro = readRPr(ch(c, 'rPr'), baseR, ctx, rels);
              runs.push(Object.assign({ t }, cleanRun(ro, scale)));
            } else if (c.localName === 'br') {
              const ro = readRPr(ch(c, 'rPr'), baseR, ctx, rels);
              runs.push(Object.assign({ t: '\n' }, cleanRun(ro, scale)));
            }
          });
          const endR = readRPr(ch(p, 'endParaRPr'), baseR, ctx, rels);
          const P2 = { align: pp.align || 'left', lvl, runs };
          if (!runs.length) P2.endSize = (endR.size || 18) * scale;
          if (pp.bullet) P2.bullet = Object.assign({}, pp.bullet);
          if (pp.marL) P2.marL = pp.marL;
          if (pp.indent) P2.indent = pp.indent;
          if (pp.lh) P2.lh = Math.max(0.5, pp.lh - (bp.lnRed || 0));
          if (pp.lhPt) P2.lhPt = pp.lhPt * scale;
          if (pp.sb) P2.sb = pp.sb * scale;
          if (pp.sa) P2.sa = pp.sa * scale;
          if (pp.buColor) P2.buColor = pp.buColor;
          paras.push(P2);
        });
        return { paras, bp };
      };
      function cleanRun(ro, scale) {
        const o = {};
        if (ro.size) o.size = Math.round(ro.size * scale * 10) / 10;
        if (ro.b) o.b = 1; if (ro.i) o.i = 1; if (ro.u) o.u = 1; if (ro.s) o.s = 1;
        if (ro.color) o.color = ro.color;
        if (ro.font) o.font = ro.font;
        if (ro.fontEA) o.fontEA = ro.fontEA;
        if (ro.hl) o.hl = ro.hl;
        if (ro.va) o.va = ro.va;
        if (ro.link) o.link = ro.link;
        return o;
      }
      const xfrmOf = (spPr) => {
        const x = spPr && ch(spPr, 'xfrm');
        if (!x) return null;
        const off = ch(x, 'off'), ext = ch(x, 'ext');
        if (!off || !ext) return null;
        return { x: +off.getAttribute('x') / EMU, y: +off.getAttribute('y') / EMU, w: +ext.getAttribute('cx') / EMU, h: +ext.getAttribute('cy') / EMU, rot: (+x.getAttribute('rot') || 0) / 60000, flipH: x.getAttribute('flipH') === '1', flipV: x.getAttribute('flipV') === '1' };
      };
      // parse a shape tree into elements
      const parseTree = async (tree, rels, opts) => {
        const els = [];
        const T = opts.T || ((b) => b);
        for (const node of Array.from(tree.children)) {
          let n = node;
          if (n.localName === 'AlternateContent') { n = ch(n, 'Fallback') || ch(n, 'Choice'); if (!n) continue; for (const c of Array.from(n.children)) els.push(...(await parseNode(c, rels, opts, T))); continue; }
          els.push(...(await parseNode(n, rels, opts, T)));
        }
        return els;
      };
      const parseNode = async (n, rels, opts, T) => {
        const name = n.localName;
        if (name === 'sp' || name === 'cxnSp') {
          const nv = ch(n, name === 'sp' ? 'nvSpPr' : 'nvCxnSpPr');
          const phEl = nv && nv.getElementsByTagNameNS('*', 'ph')[0];
          const ph = phEl ? { type: phEl.getAttribute('type') || 'obj', idx: phEl.getAttribute('idx') } : null;
          if (ph && opts.skipPh) return [];
          if (ph && /^(dt|ftr|sldNum)$/.test(ph.type) && opts.isSlide) { /* keep footers only if they have text */ }
          const spPr = ch(n, 'spPr');
          const styleEl = ch(n, 'style');
          let xf = xfrmOf(spPr);
          let layPhEl = null, masPhEl = null;
          if (ph) { const lp = findPh(layPh, ph.type, ph.idx); layPhEl = lp && lp.sp; const mp = findPh(masPh, lp ? lp.type : ph.type, null); masPhEl = mp && mp.sp; }
          if (!xf && layPhEl) xf = xfrmOf(ch(layPhEl, 'spPr'));
          if (!xf && masPhEl) xf = xfrmOf(ch(masPhEl, 'spPr'));
          if (!xf) return [];
          xf = T(xf);
          const geom = spPr && ch(spPr, 'prstGeom');
          const prst = geom ? geom.getAttribute('prst') : spPr && ch(spPr, 'custGeom') ? 'rect' : 'rect';
          const ctx = Object.assign({}, ctxBase, { grpFill: opts.grpFill });
          const fontRef = styleEl && ch(styleEl, 'fontRef');
          const defColor = fontRef && fontRef.firstElementChild ? colorOf(fontRef.firstElementChild, ctx) : null;
          let fill = fillOf(spPr, styleEl, ctx);
          let fillA = fill ? fillAlpha(spPr, styleEl) : 1;
          let line = lineOf(spPr, styleEl, ctx);
          if (fill === undefined && layPhEl) { fill = fillOf(ch(layPhEl, 'spPr'), null, ctx); if (fill) fillA = fillAlpha(ch(layPhEl, 'spPr'), null); }
          if (line === undefined && layPhEl) line = lineOf(ch(layPhEl, 'spPr'), null, ctx);
          if (fill === undefined) fill = null;
          if (line === undefined) line = null;
          const isLine = name === 'cxnSp' || /^(line|straightConnector1|bentConnector\d|curvedConnector\d)$/.test(prst);
          if (isLine) {
            const ln = line || { color: '#000000', w: 1, dash: 'solid' };
            return [{ id: OL.uid('e'), type: 'line', x: xf.x, y: xf.y, w: Math.max(1, xf.w), h: Math.max(0, xf.h), rot: xf.rot, flipH: xf.flipH, flipV: xf.flipV, line: ln, locked: opts.locked }];
          }
          const el = { id: OL.uid('e'), type: 'shape', shape: SHAPES[prst] ? prst : 'rect', x: xf.x, y: xf.y, w: xf.w, h: xf.h, rot: xf.rot || 0, fill, line, locked: opts.locked };
          if (fill && fillA < 0.999) el.fillA = Math.round(fillA * 1000) / 1000;
          if (!SHAPES[prst] && geom) warnings.add('일부 도형');
          if (xf.flipH) el.flipH = true;
          if (xf.flipV) el.flipV = true;
          const tx = ch(n, 'txBody');
          const kind = ph ? (/title/i.test(ph.type) ? 'title' : 'body') : 'other';
          const inherit = { lists: [], bodyPr: {} };
          if (masPhEl) { const t = ch(masPhEl, 'txBody'); if (t) { inherit.lists.push(ch(t, 'lstStyle')); readBodyInto(inherit.bodyPr, ch(t, 'bodyPr')); } }
          if (layPhEl) { const t = ch(layPhEl, 'txBody'); if (t) { inherit.lists.push(ch(t, 'lstStyle')); readBodyInto(inherit.bodyPr, ch(t, 'bodyPr')); } }
          if (tx) {
            const r = readTx(tx, kind, inherit, ctx, rels, defColor);
            el.paras = r.paras;
            el.valign = r.bp.anchor === 'ctr' ? 'middle' : r.bp.anchor === 'b' ? 'bottom' : 'top';
            el.pad = [r.bp.lIns ?? 9.6, r.bp.tIns ?? 4.8, r.bp.rIns ?? 9.6, r.bp.bIns ?? 4.8];
            if (r.bp.wrap === 'none') el.nowrap = true;
            if (r.bp.vert) warnings.add('세로 텍스트');
          }
          if (ph) {
            el.ph = normType(ph.type);
            if (!el.paras || !el.paras.some((p) => p.runs.some((x) => x.t.trim()))) { if (opts.isSlide) { el.paras = el.paras || [para('')]; el.empty = true; } }
          }
          if (el.type === 'shape' && !el.fill && !el.line && el.shape === 'rect') el.type = 'text';
          if (ph && el.empty && opts.isSlide) return [];
          return [el];
        }
        if (name === 'pic') {
          const spPr = ch(n, 'spPr');
          let xf = xfrmOf(spPr);
          const nv = ch(n, 'nvPicPr');
          const phEl = nv && nv.getElementsByTagNameNS('*', 'ph')[0];
          if (!xf && phEl) { const lp = findPh(layPh, phEl.getAttribute('type') || 'obj', phEl.getAttribute('idx')); if (lp) xf = xfrmOf(ch(lp.sp, 'spPr')); }
          if (!xf) return [];
          xf = T(xf);
          const bf = ch(n, 'blipFill');
          const blip = bf && ch(bf, 'blip');
          const r = blip && rels[rAttr(blip, 'embed')];
          if (!r) return [];
          const f = zip.file(r.target);
          if (!f) return [];
          let bytes = await f.async('uint8array'), mime = mimeOf(r.target);
          if (/emf|wmf|tif/.test(mime)) { warnings.add('EMF/WMF 그림'); return [{ id: OL.uid('e'), type: 'shape', shape: 'rect', x: xf.x, y: xf.y, w: xf.w, h: xf.h, fill: '#f2f2f2', line: { color: '#bfbfbf', w: 1, dash: 'dash' }, paras: [para('(표시할 수 없는 그림)', { align: 'center' }, { color: '#7f7f7f', size: 12 })], valign: 'middle', locked: opts.locked }]; }
          const el = { id: OL.uid('e'), type: 'image', x: xf.x, y: xf.y, w: xf.w, h: xf.h, rot: xf.rot || 0, img: { bytes, mime }, locked: opts.locked };
          if (xf.flipH) el.flipH = true;
          if (xf.flipV) el.flipV = true;
          const sr = bf && ch(bf, 'srcRect');
          if (sr && (sr.getAttribute('l') || sr.getAttribute('t') || sr.getAttribute('r') || sr.getAttribute('b'))) el.crop = { l: +(sr.getAttribute('l') || 0) / 100000, t: +(sr.getAttribute('t') || 0) / 100000, r: +(sr.getAttribute('r') || 0) / 100000, b: +(sr.getAttribute('b') || 0) / 100000 };
          const geom = spPr && ch(spPr, 'prstGeom');
          if (geom && geom.getAttribute('prst') === 'ellipse') el.round = true;
          return [el];
        }
        if (name === 'graphicFrame') {
          const xfe = ch(n, 'xfrm');
          if (!xfe) return [];
          const off = ch(xfe, 'off'), ext = ch(xfe, 'ext');
          let xf = T({ x: +off.getAttribute('x') / EMU, y: +off.getAttribute('y') / EMU, w: +ext.getAttribute('cx') / EMU, h: +ext.getAttribute('cy') / EMU });
          const gd = n.getElementsByTagNameNS('*', 'graphicData')[0];
          const uri = gd && gd.getAttribute('uri') || '';
          if (/table/.test(uri)) {
            const tbl = gd.getElementsByTagNameNS('*', 'tbl')[0];
            return tbl ? [parseTable(tbl, xf, rels)] : [];
          }
          if (/chart/.test(uri) && OL.chartx) {
            const cEl = Array.from(gd.children).find((c) => c.localName === 'chart');
            const cr = cEl && rels[rAttr(cEl, 'id')];
            const cDoc = cr && !cr.external ? await xml(cr.target) : null;
            if (cDoc) {
              try {
                const spec = OL.chartx.parse(cDoc, { color: (c) => colorOf(c, ctxBase), font: (th.minor && (th.minor.ea || th.minor.latin)) || out.theme.font, accents: ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'].map((k) => th.colors[k] || out.theme.accent[0]) });
                if (spec && OL.chartx.canDraw(spec)) {
                  if (spec.plots.some((p) => !OL.chartx.DRAWABLE[p.kind])) warnings.add('일부 차트 형식');
                  return [{ id: OL.uid('e'), type: 'chart', x: xf.x, y: xf.y, w: xf.w, h: xf.h, chart: spec, locked: opts.locked }];
                }
              } catch (e) { console.warn('chart parse failed', e); }
            }
          }
          warnings.add(/chart/.test(uri) ? '차트' : /diagram/.test(uri) ? 'SmartArt' : '개체');
          return [{ id: OL.uid('e'), type: 'shape', shape: 'rect', x: xf.x, y: xf.y, w: xf.w, h: xf.h, fill: '#f7f7f7', line: { color: '#bfbfbf', w: 1, dash: 'dash' }, paras: [para(/chart/.test(uri) ? '차트 (이 앱에서는 표시할 수 없음)' : /diagram/.test(uri) ? 'SmartArt (표시할 수 없음)' : '개체', { align: 'center' }, { color: '#7f7f7f', size: 14 })], valign: 'middle', locked: opts.locked }];
        }
        if (name === 'grpSp') {
          const gp = ch(n, 'grpSpPr');
          const x = gp && ch(gp, 'xfrm');
          let T2 = T;
          if (x && ch(x, 'off') && ch(x, 'chOff')) {
            const off = ch(x, 'off'), ext = ch(x, 'ext'), co = ch(x, 'chOff'), ce = ch(x, 'chExt');
            const ox = +off.getAttribute('x') / EMU, oy = +off.getAttribute('y') / EMU, ew = +ext.getAttribute('cx') / EMU, eh = +ext.getAttribute('cy') / EMU;
            const cx = +co.getAttribute('x') / EMU, cy = +co.getAttribute('y') / EMU, cw = +ce.getAttribute('cx') / EMU || ew, chh = +ce.getAttribute('cy') / EMU || eh;
            const sx = cw ? ew / cw : 1, sy = chh ? eh / chh : 1;
            T2 = (b) => T(Object.assign({}, b, { x: ox + (b.x - cx) * sx, y: oy + (b.y - cy) * sy, w: b.w * sx, h: b.h * sy }));
          }
          const sub = Object.assign({}, opts, { T: T2, grpFill: fillOf(gp, null, ctxBase) });
          return parseTree(n, rels, sub);
        }
        return [];
      };
      function readBodyInto(o, b) {
        if (!b) return;
        ['lIns', 'tIns', 'rIns', 'bIns'].forEach((k) => { if (b.getAttribute(k) != null) o[k] = +b.getAttribute(k) / EMU; });
        if (b.getAttribute('anchor')) o.anchor = b.getAttribute('anchor');
        if (b.getAttribute('wrap')) o.wrap = b.getAttribute('wrap');
      }
      const parseTable = (tbl, xf, rels) => {
        const grid = path(tbl, 'tblGrid');
        const colW = chs(grid, 'gridCol').map((g) => +g.getAttribute('w') / EMU);
        const tblPr = ch(tbl, 'tblPr');
        const flag = (k) => !!tblPr && (tblPr.getAttribute(k) === '1' || tblPr.getAttribute(k) === 'true');
        const firstRow = flag('firstRow'), band = flag('bandRow'), lastRow = flag('lastRow'), firstCol = flag('firstCol'), lastCol = flag('lastCol'), bandCol = flag('bandCol');
        const acc = th.colors.accent1 || '#4472c4';
        // table style (ppt/tableStyles.xml, else well-known built-in ids)
        const sidEl = tblPr && ch(tblPr, 'tableStyleId');
        const sid = sidEl ? sidEl.textContent.trim() : '';
        const stEl = sid && tblStyles ? Array.from(tblStyles.getElementsByTagNameNS('*', 'tblStyle')).find((x) => x.getAttribute('styleId') === sid) : null;
        const MS2 = { '{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}': 'dk1', '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}': 'accent1', '{21E4AEA4-8DFA-4A89-87EB-49C32662AFE8}': 'accent2', '{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}': 'accent3', '{00A15C55-8517-42AA-B614-E9B94910E393}': 'accent4', '{7DF18680-E054-41AD-8BC1-D1AEF772440D}': 'accent5', '{93296810-A885-4BE3-A3E7-6D5BEEA58F35}': 'accent6' };
        const ms2 = !stEl && MS2[sid.toUpperCase()] ? (th.colors[MS2[sid.toUpperCase()]] || acc) : null;
        const partFill = (part) => {
          const ts = part && ch(part, 'tcStyle'); if (!ts) return undefined;
          const f = ch(ts, 'fill');
          if (f) { if (ch(f, 'noFill')) return null; const sf = ch(f, 'solidFill'); if (sf) return colorOf(sf, ctxBase); }
          const fr = ch(ts, 'fillRef'); if (fr && fr.firstElementChild) return colorOf(fr.firstElementChild, ctxBase);
          return undefined;
        };
        const partText = (part) => {
          const tx = part && ch(part, 'tcTxStyle'); if (!tx) return null;
          const c = Array.from(tx.children).find((x) => /Clr$/.test(x.localName));
          return { color: c ? colorOf(c, ctxBase) : undefined, b: tx.getAttribute('b') === 'on' ? 1 : tx.getAttribute('b') === 'off' ? 0 : undefined };
        };
        const nRows = chs(tbl, 'tr').length, nCols = colW.length;
        const styleFor = (ri, ci) => {
          if (!stEl) return null;
          const parts = ['wholeTbl'];
          if (bandCol) parts.push(((ci - (firstCol ? 1 : 0)) % 2 === 0) ? 'band1V' : 'band2V');
          if (band) { const k = ri - (firstRow ? 1 : 0); if (k >= 0 && !(lastRow && ri === nRows - 1)) parts.push(k % 2 === 0 ? 'band1H' : 'band2H'); }
          if (lastCol && ci === nCols - 1) parts.push('lastCol');
          if (firstCol && ci === 0) parts.push('firstCol');
          if (lastRow && ri === nRows - 1) parts.push('lastRow');
          if (firstRow && ri === 0) parts.push('firstRow');
          const o = { fill: undefined, color: undefined, b: undefined };
          parts.forEach((n) => { const p = ch(stEl, n); if (!p) return; const f = partFill(p); if (f !== undefined) o.fill = f; const t = partText(p); if (t) { if (t.color) o.color = t.color; if (t.b !== undefined) o.b = t.b; } });
          return o;
        };
        let border = { color: tblPr && firstRow ? '#ffffff' : '#000000', w: 1 };
        if (stEl) {
          const wb = path(stEl, 'wholeTbl', 'tcStyle', 'tcBdr');
          const ln = wb && ['insideH', 'insideV', 'left', 'top', 'bottom', 'right'].map((k) => path(wb, k, 'ln')).find(Boolean);
          if (ln) { const sf = ch(ln, 'solidFill'); border = { color: (sf && colorOf(sf, ctxBase)) || (ch(ln, 'noFill') ? 'transparent' : '#000000'), w: Math.max(0.5, +(ln.getAttribute('w') || 12700) / EMU) }; }
          else if (wb && !wb.children.length) border = { color: 'transparent', w: 1 };
        }
        const rows = [], rowH = [];
        chs(tbl, 'tr').forEach((tr, ri) => {
          rowH.push(+tr.getAttribute('h') / EMU);
          const row = [];
          chs(tr, 'tc').forEach((tc, ci) => {
            const cell = {};
            const sty = styleFor(ri, ci);
            if (tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1') cell.merged = true;
            if (tc.getAttribute('gridSpan')) cell.cs = +tc.getAttribute('gridSpan');
            if (tc.getAttribute('rowSpan')) cell.rs = +tc.getAttribute('rowSpan');
            const tcPr = ch(tc, 'tcPr');
            const head = firstRow && ri === 0;
            const tx = ch(tc, 'txBody');
            const defColor = sty && sty.color ? sty.color : head ? '#ffffff' : th.colors[clrMap.tx1 || 'dk1'] || '#000000';
            cell.paras = tx ? readTx(tx, 'other', { lists: [], bodyPr: {} }, ctxBase, rels, defColor).paras : [para('')];
            const bold = sty ? sty.b : head ? 1 : undefined;
            if (bold) cell.paras.forEach((p) => p.runs.forEach((r) => { if (r.b === undefined) r.b = 1; }));
            let fill = tcPr ? fillOf(tcPr, null, ctxBase) : undefined;
            if (fill === undefined && sty) fill = sty.fill === undefined ? null : sty.fill;
            if (fill === undefined && ms2) { const k = ri - (firstRow ? 1 : 0); fill = head ? ms2 : band && k >= 0 && k % 2 === 0 ? tintHex(ms2, 0.4) : tintHex(ms2, 0.2); }
            if (fill === undefined) fill = head ? acc : band ? ((ri - (firstRow ? 1 : 0)) % 2 === 0 ? tintHex(acc, 0.4) : tintHex(acc, 0.2)) : null;
            if (fill) cell.fill = fill;
            if (tcPr && tcPr.getAttribute('anchor')) cell.valign = tcPr.getAttribute('anchor') === 'ctr' ? 'middle' : tcPr.getAttribute('anchor') === 'b' ? 'bottom' : 'top';
            row.push(cell);
          });
          rows.push(row);
        });
        return { id: OL.uid('e'), type: 'table', x: xf.x, y: xf.y, w: xf.w || colW.reduce((a, b) => a + b, 0), h: xf.h || rowH.reduce((a, b) => a + b, 0), table: { rows, colW, rowH, border } };
      };

      // build slide
      const slide = { id: OL.uid('s'), els: [], notes: '', bg: null };
      if (sDoc.documentElement.getAttribute('show') === '0') slide.hidden = true;
      slide.bg = (await bgOf(sDoc, sRels)) || (await bgOf(lDoc, lRels)) || (await bgOf(mDoc, mRels)) || { color: '#ffffff' };
      if (showMasterSp(sDoc)) {
        if (showMasterSp(lDoc) && mDoc) { const t = mDoc.getElementsByTagNameNS('*', 'spTree')[0]; if (t) slide.els.push(...(await parseTree(t, mRels, { skipPh: true, locked: true }))); }
        if (lDoc) { const t = lDoc.getElementsByTagNameNS('*', 'spTree')[0]; if (t) slide.els.push(...(await parseTree(t, lRels, { skipPh: true, locked: true }))); }
      }
      const tree = sDoc.getElementsByTagNameNS('*', 'spTree')[0];
      if (tree) slide.els.push(...(await parseTree(tree, sRels, { isSlide: true })));
      const notesRel = Object.values(sRels).find((r) => r.type === 'notesSlide');
      if (notesRel) {
        const nd = await xml(notesRel.target);
        if (nd) {
          const sps = Array.from(nd.getElementsByTagNameNS('*', 'sp'));
          const body = sps.find((sp) => { const ph = sp.getElementsByTagNameNS('*', 'ph')[0]; return ph && ph.getAttribute('type') === 'body'; });
          if (body) slide.notes = Array.from(body.getElementsByTagNameNS('*', 'p')).map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join('')).join('\n').trim();
        }
      }
      out.slides.push(slide);
    }
    if (!out.slides.length) out.slides.push({ id: OL.uid('s'), els: [], notes: '', bg: { color: '#ffffff' } });
    if (Object.keys(zip.files).some((n) => /^ppt\/media\/.*\.(mp4|mov|wmv|mp3|wav|m4a)$/i.test(n))) warnings.add('동영상·소리');
    if (/<p:timing/.test(await (zip.file(sldIds.length ? (presRels[rAttr(sldIds[0], 'id')] || {}).target || '' : '') || { async: async () => '' }).async('string'))) warnings.add('애니메이션');
    out.warnings = Array.from(warnings);
    return out;
  }
  function mixHex(a, b, t) { const A = hexToRgb(a), B = hexToRgb(b); return rgbToHex(A[0] + (B[0] - A[0]) * t, A[1] + (B[1] - A[1]) * t, A[2] + (B[2] - A[2]) * t); }
  function mimeOf(p) { const e = (p.split('.').pop() || '').toLowerCase(); return { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', emf: 'image/emf', wmf: 'image/wmf', tif: 'image/tiff', tiff: 'image/tiff', webp: 'image/webp' }[e] || 'image/png'; }

  /* ---------- pptx export ---------- */
  const NUMTYPE = { arabicPeriod: 'arabicPeriod', arabicParenR: 'arabicParenR', alphaLcPeriod: 'alphaLcPeriod', alphaUcPeriod: 'alphaUcPeriod', romanLcPeriod: 'romanLcPeriod', romanUcPeriod: 'romanUcPeriod', circleNumDbPlain: 'circleNumDbPlain' };
  async function cropImage(img, crop) {
    if (!crop) return img;
    const url = URL.createObjectURL(new Blob([img.bytes], { type: img.mime }));
    try {
      const im = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = url; });
      const sx = im.naturalWidth * crop.l, sy = im.naturalHeight * crop.t;
      const sw = im.naturalWidth * (1 - crop.l - crop.r), sh = im.naturalHeight * (1 - crop.t - crop.b);
      const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(sw)); c.height = Math.max(1, Math.round(sh));
      c.getContext('2d').drawImage(im, sx, sy, sw, sh, 0, 0, c.width, c.height);
      const b = await new Promise((r) => c.toBlob(r, img.mime === 'image/jpeg' ? 'image/jpeg' : 'image/png', 0.92));
      return { bytes: new Uint8Array(await b.arrayBuffer()), mime: b.type };
    } finally { URL.revokeObjectURL(url); }
  }
  async function toPngIfNeeded(img) {
    if (/^image\/(png|jpeg|gif)$/.test(img.mime)) return img;
    const r = await OL.normalizeImage(new Blob([img.bytes], { type: img.mime }));
    return { bytes: r.bytes, mime: r.mime };
  }
  function runsFor(paras, defFont, extra) {
    const out = [];
    paras.forEach((p, pi) => {
      const popt = { align: p.align || 'left' };
      if (p.bullet) {
        if (p.bullet.num) popt.bullet = { type: 'number', style: NUMTYPE[p.bullet.num] || 'arabicPeriod', startAt: p.bullet.start || 1, indent: Math.max(10, Math.round((-(p.indent || -24) * 72) / 96)) };
        else popt.bullet = { characterCode: (p.bullet.char || '•').charCodeAt(0).toString(16).toUpperCase().padStart(4, '0'), indent: Math.max(10, Math.round((-(p.indent || -24) * 72) / 96)) };
        if (p.lvl) popt.indentLevel = p.lvl;
      } else if (p.lvl) popt.indentLevel = p.lvl;
      if (p.lh) popt.lineSpacingMultiple = Math.round(p.lh * 100) / 100;
      if (p.sb) popt.paraSpaceBefore = p.sb;
      if (p.sa) popt.paraSpaceAfter = p.sa;
      const runs = p.runs.length ? p.runs : [{ t: '', size: p.endSize }];
      // split runs on line breaks
      const flat = [];
      runs.forEach((r) => { const parts = String(r.t).split('\n'); parts.forEach((t, i) => { if (i > 0) flat.push(Object.assign({}, r, { t: '', _br: true })); flat.push(Object.assign({}, r, { t })); }); });
      flat.forEach((r, i) => {
        const o = Object.assign({}, popt, extra || {});
        if (r.size) o.fontSize = r.size;
        if (r.b) o.bold = true;
        if (r.i) o.italic = true;
        if (r.u) o.underline = { style: 'sng' };
        if (r.s) o.strike = 'sngStrike';
        if (r.color) o.color = r.color.replace('#', '');
        if (r.hl) o.highlight = r.hl.replace('#', '');
        o.fontFace = r.fontEA || r.font || defFont;
        if (r.va === 'super') o.superscript = true;
        if (r.va === 'sub') o.subscript = true;
        if (r.link) o.hyperlink = { url: r.link };
        if (r._br) { out.push({ text: '', options: Object.assign({}, o, { softBreakBefore: true }) }); return; }
        if (i === flat.length - 1 && pi < paras.length - 1) o.breakLine = true;
        out.push({ text: r.t, options: o });
      });
    });
    return out;
  }
  // chart element → native pptx chart (PptxGenJS); unsupported kinds become a picture
  async function addChartTo(pptx, slide, el, pos, defFont) {
    const sp = el.chart, CX = OL.chartx;
    const T = { bar: pptx.ChartType.bar, line: pptx.ChartType.line, area: pptx.ChartType.area, pie: pptx.ChartType.pie, doughnut: pptx.ChartType.doughnut, scatter: pptx.ChartType.scatter, radar: pptx.ChartType.radar };
    const plots = (sp.plots || []).filter((p) => p.series && p.series.length);
    const picture = async () => { const bytes = await CX.toPng(sp, el.w, el.h, 2); slide.addImage(Object.assign({ data: OL.bytesToDataURL(bytes, 'image/png') }, pos)); };
    if (!plots.length || plots.some((p) => !T[p.kind]) || (plots.length > 1 && plots.some((p) => p.kind === 'pie' || p.kind === 'doughnut' || p.kind === 'scatter' || p.kind === 'radar'))) return picture();
    const hex = (c) => String(c || '#000000').replace('#', '').toUpperCase();
    const base = sp.base || { size: 10, color: '#000000' };
    const cats = (sp.cats || []).map((c) => String(c == null ? '' : c));
    const ax = (p, kind) => p.axIds.map((id) => sp.axes[id]).filter(Boolean).find((a) => (kind === 'val' ? a.kind === 'val' : a.kind !== 'val')) || null;
    const p0 = plots[0];
    const catAx = p0.kind === 'scatter' ? p0.axIds.map((id) => sp.axes[id]).find((a) => a && /[bt]/.test(a.pos)) : ax(p0, 'cat');
    const valAx = p0.kind === 'scatter' ? p0.axIds.map((id) => sp.axes[id]).find((a) => a && !/[bt]/.test(a.pos)) : ax(p0, 'val');
    const dataOf = (p) => p.kind === 'scatter'
      ? [{ name: 'X', values: (p.series[0].xs || []).map((v) => (v == null ? null : v)) }].concat(p.series.map((s) => ({ name: s.name, values: s.values.map((v) => (v == null ? null : v)) })))
      : p.series.map((s) => ({ name: s.name, labels: cats, values: cats.map((_, i) => (s.values[i] == null ? null : s.values[i])) }));
    const SYM = { circle: 'circle', square: 'square', diamond: 'diamond', triangle: 'triangle', dash: 'dash', dot: 'dot' };
    const POS = { outEnd: 'outEnd', inEnd: 'inEnd', ctr: 'ctr', inBase: 'inBase', t: 't', b: 'b', l: 'l', r: 'r', bestFit: 'bestFit' };
    const plotOpts = (p) => {
      const o = { chartColors: CX.colorsFor(sp, p).map(hex) };
      const s0 = p.series[0];
      if (s0.fmt) o.valLabelFormatCode = s0.fmt;
      if (p.kind === 'bar') Object.assign(o, { barDir: p.dir === 'bar' ? 'bar' : 'col', barGrouping: /stacked/i.test(p.grouping) ? p.grouping : 'clustered', barGapWidthPct: Math.round(p.gap == null ? 150 : p.gap), barOverlapPct: Math.round(p.overlap || 0) });
      if (p.kind === 'area' && /stacked/i.test(p.grouping)) o.barGrouping = 'stacked';
      if (p.kind === 'line' || p.kind === 'scatter' || p.kind === 'radar') {
        const mk = s0.marker && s0.marker.symbol;
        o.lineDataSymbol = (p.kind === 'line' && p.marker === false && (!mk || mk === 'auto')) || mk === 'none' || (p.kind === 'scatter' && /^(line|smooth)$/.test(p.style || '') && !mk) ? 'none' : SYM[mk] || 'circle';
        o.lineDataSymbolSize = Math.round((s0.marker && s0.marker.size) || 6);
        o.lineSize = s0.line === null || (p.kind === 'scatter' && p.style === 'marker') ? 0 : s0.line && s0.line.w ? Math.max(0.5, Math.round(s0.line.w * 0.75 * 4) / 4) : 2.25;
        if (s0.smooth || /smooth/i.test(p.style || '')) o.lineSmooth = true;
        if (p.kind === 'radar') o.radarStyle = p.style === 'filled' ? 'filled' : p.style === 'marker' ? 'marker' : 'standard';
      }
      if (p.kind === 'pie' || p.kind === 'doughnut') { o.firstSliceAng = Math.round(p.first || 0); if (p.kind === 'doughnut') o.holeSize = Math.round(p.hole || 50); }
      const lb = p.series.map((s) => s.labels).find(Boolean);
      if (!lb) Object.assign(o, { showValue: false, showPercent: false, showLabel: false, showSerName: false });
      if (lb) {
        Object.assign(o, { showValue: !!lb.showVal, showPercent: !!lb.showPercent, showLabel: !!lb.showCatName, showSerName: !!lb.showSerName });
        if (lb.pos && POS[lb.pos]) o.dataLabelPosition = POS[lb.pos];
        if (lb.text) { o.dataLabelFontSize = Math.round(lb.text.size || base.size); if (lb.text.color) o.dataLabelColor = hex(lb.text.color); if (lb.text.b) o.dataLabelFontBold = true; }
        if (lb.fmt) o.dataLabelFormatCode = lb.fmt;
        else if (lb.showPercent && !lb.showVal) o.dataLabelFormatCode = '0%';
        else if (s0.fmt) o.dataLabelFormatCode = s0.fmt;
      }
      return o;
    };
    const valOpts = (a, p) => {
      const o = {};
      if (!a) return o;
      const sf = p && p.series[0] && p.series[0].fmt;
      if (a.del) o.valAxisHidden = true;
      const t = a.text || base;
      o.valAxisLabelFontSize = Math.round(t.size || base.size); o.valAxisLabelColor = hex(t.color || base.color); o.valAxisLabelFontFace = t.font || base.font || defFont;
      if (a.min != null) o.valAxisMinVal = a.min;
      if (a.max != null) o.valAxisMaxVal = a.max;
      if (a.major != null) o.valAxisMajorUnit = a.major;
      if (a.fmt && !/^general$/i.test(a.fmt) && !a.linked) o.valAxisLabelFormatCode = a.fmt;
      else if (sf && !/^general$/i.test(sf)) o.valAxisLabelFormatCode = sf;
      else if (p && /percentStacked/i.test(p.grouping || '')) o.valAxisLabelFormatCode = '0%';
      if (a.unit) o.valAxisDisplayUnit = { 100: 'hundreds', 1000: 'thousands', 10000: 'tenThousands', 100000: 'hundredThousands', 1000000: 'millions', 10000000: 'tenMillions', 100000000: 'hundredMillions', 1000000000: 'billions' }[a.unit];
      if (a.reverse) o.valAxisOrientation = 'maxMin';
      o.valAxisLineShow = !!a.line;
      if (a.line && a.line.color) o.valAxisLineColor = hex(a.line.color);
      o.valGridLine = a.grid ? { color: hex(a.grid.color), size: Math.max(0.25, (a.grid.w || 1) * 0.75), style: 'solid' } : { style: 'none' };
      if (a.title && a.title.text) Object.assign(o, { showValAxisTitle: true, valAxisTitle: a.title.text, valAxisTitleFontSize: Math.round(a.title.size || base.size), valAxisTitleColor: hex(a.title.color || base.color) });
      return o;
    };
    const catOpts = (a) => {
      const o = {};
      if (!a) return o;
      if (a.del) o.catAxisHidden = true;
      const t = a.text || base;
      o.catAxisLabelFontSize = Math.round(t.size || base.size); o.catAxisLabelColor = hex(t.color || base.color); o.catAxisLabelFontFace = t.font || base.font || defFont;
      if (t.rot) o.catAxisLabelRotate = Math.round(t.rot);
      if (a.reverse) o.catAxisOrientation = 'maxMin';
      o.catAxisLineShow = !!a.line;
      if (a.line && a.line.color) o.catAxisLineColor = hex(a.line.color);
      o.catGridLine = a.grid ? { color: hex(a.grid.color), size: Math.max(0.25, (a.grid.w || 1) * 0.75), style: 'solid' } : { style: 'none' };
      if (a.title && a.title.text) Object.assign(o, { showCatAxisTitle: true, catAxisTitle: a.title.text, catAxisTitleFontSize: Math.round(a.title.size || base.size), catAxisTitleColor: hex(a.title.color || base.color) });
      if (p0.kind === 'scatter') { if (a.min != null) o.catAxisMinVal = a.min; if (a.max != null) o.catAxisMaxVal = a.max; }
      return o;
    };
    const opts = Object.assign({}, pos, { fontFace: base.font || defFont, showLegend: !!sp.legend });
    if (sp.legend) {
      const L = sp.legend;
      Object.assign(opts, { legendPos: { r: 'r', l: 'l', t: 't', b: 'b', tr: 'tr' }[L.pos] || 'r', legendFontSize: Math.round((L.text && L.text.size) || base.size), legendColor: hex((L.text && L.text.color) || base.color), legendFontFace: (L.text && L.text.font) || base.font || defFont });
    }
    if (sp.title && sp.title.text) Object.assign(opts, { showTitle: true, title: sp.title.text, titleFontSize: Math.round(sp.title.size || base.size * 1.4), titleColor: hex(sp.title.color || base.color), titleBold: !!sp.title.b, titleFontFace: sp.title.font || base.font || defFont });
    else opts.showTitle = false;
    if (sp.plotLayout && sp.plotLayout.w != null && sp.plotLayout.target === 'inner') opts.layout = { x: sp.plotLayout.x, y: sp.plotLayout.y, w: sp.plotLayout.w, h: sp.plotLayout.h };
    try {
      if (plots.length === 1) {
        const p = p0;
        Object.assign(opts, plotOpts(p));
        if (p.kind !== 'pie' && p.kind !== 'doughnut') Object.assign(opts, catOpts(catAx), valOpts(valAx, p));
        slide.addChart(T[p.kind], dataOf(p), opts);
      } else {
        const v0 = valAx && valAx.id;
        const isSec = (p) => { const a = ax(p, 'val'); return !!(a && v0 && a.id !== v0); };
        const sec = plots.find(isSec);
        const types = plots.map((p) => ({ type: T[p.kind], data: dataOf(p), options: Object.assign(plotOpts(p), isSec(p) ? { secondaryValAxis: true, secondaryCatAxis: true } : {}) }));
        Object.assign(opts, catOpts(catAx), valOpts(valAx, p0));
        if (sec) {
          opts.valAxes = [valOpts(valAx, p0), Object.assign(valOpts(ax(sec, 'val'), sec), { valGridLine: { style: 'none' } })];
          opts.catAxes = [catOpts(catAx), { catAxisHidden: true }];
        }
        slide.addChart(types, opts);
      }
    } catch (e) { console.warn('chart export fell back to picture', e); await picture(); }
  }
  async function exportPptx(model) {
    await OL.need('ppt');
    const pptx = new PptxGenJS();
    const inch = (px) => Math.round((px / 96) * 10000) / 10000;
    pptx.defineLayout({ name: 'OL', width: inch(model.w), height: inch(model.h) });
    pptx.layout = 'OL';
    pptx.author = OL.settings.get('author', '') || OL.APP_NAME;
    pptx.theme = { headFontFace: model.theme.head || '맑은 고딕', bodyFontFace: model.theme.font || '맑은 고딕' };
    const defFont = model.theme.font || '맑은 고딕';
    for (const s of model.slides) {
      const slide = pptx.addSlide();
      if (s.hidden) slide.hidden = true;
      if (s.bg && s.bg.img) { const im = await toPngIfNeeded(s.bg.img); slide.background = { data: OL.bytesToDataURL(im.bytes, im.mime) }; }
      else if (s.bg && s.bg.color) slide.background = { color: s.bg.color.replace('#', '') };
      for (const el of s.els) {
        const pos = { x: inch(el.x), y: inch(el.y), w: inch(Math.max(1, el.w)), h: inch(Math.max(el.type === 'line' ? 0 : 1, el.h)) };
        if (el.rot) pos.rotate = Math.round(el.rot);
        if (el.flipH) pos.flipH = true;
        if (el.flipV) pos.flipV = true;
        try {
          if (el.type === 'image') {
            let im = await toPngIfNeeded(el.img);
            if (el.crop) im = await cropImage(im, el.crop);
            const o = Object.assign({ data: OL.bytesToDataURL(im.bytes, im.mime) }, pos);
            if (el.round) o.rounding = true;
            slide.addImage(o);
          } else if (el.type === 'chart') {
            await addChartTo(pptx, slide, el, pos, defFont);
          } else if (el.type === 'line') {
            const ln = el.line || { color: '#000000', w: 1 };
            slide.addShape(pptx.ShapeType.line, Object.assign({}, pos, { line: { color: (ln.color || '#000000').replace('#', ''), width: Math.max(0.25, (ln.w * 72) / 96), dashType: ln.dash === 'dot' ? 'sysDot' : ln.dash === 'dash' ? 'dash' : 'solid', endArrowType: ln.tail ? 'triangle' : undefined, beginArrowType: ln.head ? 'triangle' : undefined } }));
          } else if (el.type === 'table') {
            const t = el.table;
            const rows = t.rows.map((row) => row.filter((c) => !c.merged).map((c) => {
              const o = { valign: c.valign === 'middle' ? 'middle' : c.valign === 'bottom' ? 'bottom' : 'top', margin: [5, 5, 3, 3] };
              if (c.fill) o.fill = { color: c.fill.replace('#', '') };
              if (c.cs > 1) o.colspan = c.cs;
              if (c.rs > 1) o.rowspan = c.rs;
              o.border = { type: 'solid', pt: Math.max(0.5, ((t.border && t.border.w) || 1) * 0.75), color: ((t.border && t.border.color) || '#000000').replace('#', '') };
              const runs = runsFor(c.paras && c.paras.length ? c.paras : [para('')], defFont);
              return { text: runs.length ? runs : '', options: o };
            }));
            slide.addTable(rows, { x: pos.x, y: pos.y, w: pos.w, colW: t.colW.map(inch), rowH: t.rowH.map(inch), fontFace: defFont, fontSize: 14, autoPage: false });
          } else {
            const paras = el.paras && el.paras.length ? el.paras : [];
            const o = Object.assign({}, pos, { valign: el.valign === 'middle' ? 'middle' : el.valign === 'bottom' ? 'bottom' : 'top', wrap: !el.nowrap, fit: 'none' });
            const pad = el.pad || [9.6, 4.8, 9.6, 4.8];
            o.margin = [Math.round((pad[0] * 72) / 96 * 10) / 10, Math.round((pad[2] * 72) / 96 * 10) / 10, Math.round((pad[3] * 72) / 96 * 10) / 10, Math.round((pad[1] * 72) / 96 * 10) / 10];
            if (el.type === 'shape') {
              o.shape = pptx.ShapeType[PPTX_SHAPE[el.shape] || 'rect'] || PPTX_SHAPE[el.shape] || 'rect';
              if (el.shape === 'roundRect') o.rectRadius = inch(Math.min(el.w, el.h) * 0.16);
            }
            if (el.fill) { o.fill = { color: el.fill.replace('#', '') }; if (el.fillA != null && el.fillA < 1) o.fill.transparency = Math.round((1 - el.fillA) * 100); }
            if (el.line) o.line = { color: (el.line.color || '#000000').replace('#', ''), width: Math.max(0.25, (el.line.w * 72) / 96), dashType: el.line.dash === 'dot' ? 'sysDot' : el.line.dash === 'dash' ? 'dash' : 'solid' };
            const runs = el.empty ? [] : runsFor(paras, defFont);
            slide.addText(runs.length ? runs : '', o);
          }
        } catch (e) { console.warn('export element failed', el, e); }
      }
      if (s.notes) slide.addNotes(s.notes);
    }
    const ab = await pptx.write({ outputType: 'arraybuffer' });
    return new Blob([ab], { type: OL.FILE_TYPES.ppt.mime });
  }

  OL.pp = { SHAPES, SHAPE_MENU, newPres, run, para, paraText, elText, clone, importPptx, exportPptx, mixHex, EMU };
})();
