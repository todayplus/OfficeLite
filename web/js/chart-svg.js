/* 오피스 라이트 — Office 차트(DrawingML chart) 읽기·그리기
 * parse(chartXmlDoc, { color, font }) → 차트 사양(JSON)
 * svg(spec, w, h) → SVG 문자열 (슬라이드·인쇄·축소판 공용)
 * 지원: 세로/가로 막대(묶은·누적·100% 누적), 꺾은선, 영역, 원형, 도넛, 분산형, 방사형, 혼합(보조 축)
 */
(function () {
  'use strict';
  const OL = (window.OL = window.OL || {});
  const PX = 96 / 72;
  const KINDS = { barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', radarChart: 'radar', bubbleChart: 'bubble', stockChart: 'stock', surfaceChart: 'surface', surface3DChart: 'surface' };
  const DRAWABLE = { bar: 1, line: 1, area: 1, pie: 1, doughnut: 1, scatter: 1, radar: 1 };
  const DEF_ACC = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47'];

  /* ---------- small helpers ---------- */
  const kids = (el, n) => (el ? Array.from(el.children).filter((c) => c.localName === n) : []);
  const kid = (el, n) => (el ? Array.from(el.children).find((c) => c.localName === n) || null : null);
  const val = (el, n, d) => { const e = kid(el, n); return e && e.getAttribute('val') != null ? e.getAttribute('val') : d; };
  const bool = (el, n, d) => { const e = kid(el, n); if (!e) return d; const v = e.getAttribute('val'); return v == null || v === '1' || v === 'true'; };
  const num = (el, n, d) => { const v = val(el, n, null); return v == null || v === '' || !isFinite(+v) ? d : +v; };
  const esc = (s) => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const r2 = (v) => Math.round(v * 100) / 100;
  function hex2rgb(h) { h = String(h || '#000').replace('#', ''); if (h.length === 3) h = h.split('').map((c) => c + c).join(''); return [parseInt(h.slice(0, 2), 16) || 0, parseInt(h.slice(2, 4), 16) || 0, parseInt(h.slice(4, 6), 16) || 0]; }
  function rgb2hex(r, g, b) { return '#' + [r, g, b].map((x) => Math.round(Math.max(0, Math.min(255, x))).toString(16).padStart(2, '0')).join(''); }
  function shade(hex, k) { const [r, g, b] = hex2rgb(hex); return k < 0 ? rgb2hex(r * (1 + k), g * (1 + k), b * (1 + k)) : rgb2hex(r + (255 - r) * k, g + (255 - g) * k, b + (255 - b) * k); }
  function autoColor(i, acc) {
    const a = acc && acc.length ? acc : DEF_ACC;
    const base = a[i % a.length], cyc = Math.floor(i / a.length);
    if (!cyc) return base;
    const steps = [-0.4, 0.4, -0.25, 0.25, -0.5, 0.5];
    return shade(base, steps[(cyc - 1) % steps.length]);
  }
  function lumOf(hex) { const [r, g, b] = hex2rgb(hex); return (0.299 * r + 0.587 * g + 0.114 * b) / 255; }

  /* ---------- number formatting (Excel format codes, common subset) ---------- */
  function serialToDate(n) { const ms = Math.round((n - 25569) * 86400000); return new Date(ms); }
  function fmtDate(v, code) {
    const d = serialToDate(v);
    const Y = d.getUTCFullYear(), M = d.getUTCMonth() + 1, D = d.getUTCDate(), h = d.getUTCHours(), mi = d.getUTCMinutes();
    let out = '';
    const c = code.replace(/\[[^\]]*\]/g, '').replace(/\\(.)/g, '$1').replace(/"([^"]*)"/g, '$1');
    let i = 0;
    let lastH = false;
    while (i < c.length) {
      const rest = c.slice(i).toLowerCase();
      let m;
      if ((m = /^y+/.exec(rest))) { out += m[0].length <= 2 ? String(Y).slice(-2) : String(Y); i += m[0].length; continue; }
      if ((m = /^m+/.exec(rest))) {
        if (lastH && m[0].length <= 2) out += String(mi).padStart(m[0].length, '0');
        else out += m[0].length === 1 ? String(M) : m[0].length === 2 ? String(M).padStart(2, '0') : m[0].length === 3 ? M + '월' : M + '월';
        i += m[0].length; continue;
      }
      if ((m = /^d+/.exec(rest))) { out += m[0].length === 1 ? String(D) : m[0].length === 2 ? String(D).padStart(2, '0') : ['일', '월', '화', '수', '목', '금', '토'][d.getUTCDay()]; i += m[0].length; continue; }
      if ((m = /^h+/.exec(rest))) { out += String(h).padStart(m[0].length, '0'); i += m[0].length; lastH = true; continue; }
      if ((m = /^s+/.exec(rest))) { out += String(d.getUTCSeconds()).padStart(m[0].length, '0'); i += m[0].length; continue; }
      out += c[i]; i++;
    }
    return out;
  }
  function fmtNum(v, code) {
    if (v == null || v === '') return '';
    if (typeof v !== 'number') { const n = parseFloat(v); if (!isFinite(n)) return String(v); v = n; }
    if (!code || /^general$/i.test(code.trim())) return general(v);
    let secs = code.split(/;(?=(?:[^"]*"[^"]*")*[^"]*$)/);
    let sec = secs[0], neg = false;
    if (v < 0 && secs.length > 1) { sec = secs[1]; v = -v; neg = true; }
    else if (v === 0 && secs.length > 2) sec = secs[2];
    if (/^@$/.test(sec.trim())) return general(v);
    const clean = sec.replace(/\[[^\]]*\]/g, '');
    if (/[yd]|m{1,4}(?![^"]*")/i.test(clean.replace(/"[^"]*"/g, '')) && !/[0#?]/.test(clean.replace(/"[^"]*"/g, ''))) return fmtDate(v, clean);
    // literal parts
    let s = clean.replace(/_./g, ' ').replace(/\*./g, '');
    const pct = (s.replace(/"[^"]*"/g, '').match(/%/g) || []).length;
    if (pct) v *= Math.pow(100, pct);
    const core = s.replace(/"[^"]*"/g, '').replace(/\\./g, '');
    const m = /[0#?,.]*[0#?][0#?,.]*/.exec(core);
    if (!m) return s.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1');
    const pat = m[0];
    let scale = 0;
    let p2 = pat;
    while (/,$/.test(p2)) { scale++; p2 = p2.slice(0, -1); }
    if (scale) v /= Math.pow(1000, scale);
    const dot = p2.indexOf('.');
    const dec = dot < 0 ? 0 : (p2.slice(dot + 1).match(/[0#?]/g) || []).length;
    const minDec = dot < 0 ? 0 : (p2.slice(dot + 1).match(/0/g) || []).length;
    const grp = /,/.test(dot < 0 ? p2 : p2.slice(0, dot));
    let txt = Math.abs(v).toFixed(dec);
    if (dec > minDec) { const parts = txt.split('.'); let b = (parts[1] || '').replace(/0+$/, ''); if (b.length < minDec) b = b.padEnd(minDec, '0'); txt = b ? parts[0] + '.' + b : parts[0]; }
    let [ip, fp] = txt.split('.');
    const intZeros = ((dot < 0 ? p2 : p2.slice(0, dot)).match(/0/g) || []).length;
    if (ip === '0' && !intZeros && fp) ip = '';
    if (grp) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    let numStr = ip + (fp != null && fp !== '' ? '.' + fp : '');
    if (v < 0 && !neg) numStr = '-' + numStr;
    // rebuild with literals around the numeric pattern
    const idx = s.replace(/"[^"]*"/g, (q) => '\u0001'.repeat(q.length)).indexOf(pat);
    let pre = idx >= 0 ? s.slice(0, idx) : '', post = idx >= 0 ? s.slice(idx + pat.length) : '';
    const lit = (t) => t.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1');
    return lit(pre) + numStr + lit(post);
  }
  function general(v) {
    if (!isFinite(v)) return String(v);
    if (v === 0) return '0';
    const a = Math.abs(v);
    if (a >= 1e11 || a < 1e-9) return v.toExponential(2).replace('e+', 'E+').replace('e-', 'E-');
    return String(+v.toPrecision(10));
  }

  /* ---------- parse ---------- */
  function colorEl(parent) { return parent ? Array.from(parent.children).find((c) => /Clr$/.test(c.localName)) || null : null; }
  function fillOf(spPr, X) {
    if (!spPr) return undefined;
    if (kid(spPr, 'noFill')) return null;
    const sf = kid(spPr, 'solidFill'); if (sf) return X.color(colorEl(sf));
    const gf = kid(spPr, 'gradFill');
    if (gf) { const gs = gf.getElementsByTagNameNS('*', 'gs'); if (gs.length) return X.color(colorEl(gs[0])); }
    const pf = kid(spPr, 'pattFill'); if (pf) return X.color(colorEl(kid(pf, 'fgClr')));
    return undefined;
  }
  function alphaOf(spPr) {
    const sf = spPr && kid(spPr, 'solidFill'); const c = colorEl(sf); const a = c && kid(c, 'alpha');
    return a ? +a.getAttribute('val') / 100000 : 1;
  }
  function lineOf(spPr, X) {
    const ln = spPr && kid(spPr, 'ln');
    if (!ln) return undefined;
    if (kid(ln, 'noFill')) return null;
    const o = {};
    const sf = kid(ln, 'solidFill'); if (sf) { const c = X.color(colorEl(sf)); if (c) o.color = c; }
    const gf = kid(ln, 'gradFill'); if (!o.color && gf) { const gs = gf.getElementsByTagNameNS('*', 'gs'); if (gs.length) o.color = X.color(colorEl(gs[0])); }
    if (ln.getAttribute('w')) o.w = +ln.getAttribute('w') / 9525;
    const pd = kid(ln, 'prstDash'); if (pd && pd.getAttribute('val') && pd.getAttribute('val') !== 'solid') o.dash = pd.getAttribute('val');
    return o;
  }
  function textOf(txPr, X, base) {
    const o = Object.assign({}, base);
    if (!txPr) return o;
    const d = txPr.getElementsByTagNameNS('*', 'defRPr')[0] || txPr.getElementsByTagNameNS('*', 'rPr')[0];
    if (d) {
      if (d.getAttribute('sz')) o.size = +d.getAttribute('sz') / 100;
      if (d.getAttribute('b') != null) o.b = d.getAttribute('b') === '1' || d.getAttribute('b') === 'true';
      if (d.getAttribute('i') != null) o.i = d.getAttribute('i') === '1';
      const sf = kid(d, 'solidFill'); if (sf) { const c = X.color(colorEl(sf)); if (c) o.color = c; }
      const ea = kid(d, 'ea'), lat = kid(d, 'latin');
      const f = (ea && ea.getAttribute('typeface')) || (lat && lat.getAttribute('typeface'));
      if (f && !/^\+/.test(f)) o.font = f;
    }
    const bp = txPr.getElementsByTagNameNS('*', 'bodyPr')[0];
    if (bp && bp.getAttribute('rot') != null) { const r = +bp.getAttribute('rot') / 60000; if (r && r > -91 && r < 91) o.rot = r; }
    return o;
  }
  function richText(tx, X, base) {
    const rich = kid(tx, 'rich');
    if (!rich) return null;
    const lines = kids(rich, 'p').map((p) => Array.from(p.getElementsByTagNameNS('*', 't')).map((t) => t.textContent).join(''));
    const st = textOf(rich, X, base);
    const r = rich.getElementsByTagNameNS('*', 'rPr')[0];
    if (r) {
      if (r.getAttribute('sz')) st.size = +r.getAttribute('sz') / 100;
      if (r.getAttribute('b') != null) st.b = r.getAttribute('b') === '1';
      const sf = kid(r, 'solidFill'); if (sf) { const c = X.color(colorEl(sf)); if (c) st.color = c; }
    }
    return Object.assign(st, { text: lines.join('\n') });
  }
  function layoutOf(lay) {
    const ml = lay && kid(lay, 'manualLayout');
    if (!ml) return null;
    const o = { target: val(ml, 'layoutTarget', 'outer'), xMode: val(ml, 'xMode', 'factor'), yMode: val(ml, 'yMode', 'factor'), x: num(ml, 'x', 0), y: num(ml, 'y', 0) };
    const w = num(ml, 'w', null), h = num(ml, 'h', null);
    if (w != null) o.w = w;
    if (h != null) o.h = h;
    return o;
  }
  function numData(ref) {
    if (!ref) return { vals: [], fmt: null };
    const cache = ref.localName === 'numLit' ? ref : kid(ref, 'numCache');
    if (!cache) return { vals: [], fmt: null };
    const n = num(cache, 'ptCount', 0);
    const out = new Array(n).fill(null);
    kids(cache, 'pt').forEach((p) => { const i = +p.getAttribute('idx'); const v = kid(p, 'v'); if (v && i >= 0) { const x = parseFloat(v.textContent); out[i] = isFinite(x) ? x : null; } });
    const fc = kid(cache, 'formatCode');
    return { vals: out, fmt: fc ? fc.textContent : null };
  }
  function strData(holder) {
    if (!holder) return null;
    const ref = holder.firstElementChild;
    if (!ref) return null;
    if (ref.localName === 'numRef' || ref.localName === 'numLit') { const d = numData(ref); return { labels: d.vals.map((v) => (v == null ? '' : fmtNum(v, d.fmt))), nums: d.vals, fmt: d.fmt }; }
    let cache = ref.localName === 'strLit' ? ref : ref.localName === 'strRef' ? kid(ref, 'strCache') : null;
    if (ref.localName === 'multiLvlStrRef') { const mc = kid(ref, 'multiLvlStrCache'); cache = mc; const lvl = kids(mc, 'lvl')[0]; if (lvl) { const n = num(mc, 'ptCount', 0); const out = new Array(n).fill(''); kids(lvl, 'pt').forEach((p) => { const v = kid(p, 'v'); out[+p.getAttribute('idx')] = v ? v.textContent : ''; }); return { labels: out }; } }
    if (!cache) return null;
    const n = num(cache, 'ptCount', 0);
    const out = new Array(n).fill('');
    kids(cache, 'pt').forEach((p) => { const v = kid(p, 'v'); const i = +p.getAttribute('idx'); if (i >= 0) out[i] = v ? v.textContent : ''; });
    return { labels: out };
  }
  function serName(ser) {
    const tx = kid(ser, 'tx');
    if (!tx) return null;
    const v = kid(tx, 'v'); if (v) return v.textContent;
    const d = strData(tx); return d && d.labels.length ? d.labels.join(' ') : null;
  }
  function dLblsOf(el, X, base, inherit) {
    const dl = kid(el, 'dLbls');
    if (!dl) return inherit || null;
    const o = Object.assign({}, inherit || {});
    if (kid(dl, 'delete') && bool(dl, 'delete', false)) return null;
    ['showVal', 'showPercent', 'showCatName', 'showSerName'].forEach((k) => { if (kid(dl, k)) o[k] = bool(dl, k, false); });
    const pos = val(dl, 'dLblPos', null); if (pos) o.pos = pos;
    const nf = kid(dl, 'numFmt'); if (nf && nf.getAttribute('formatCode') && nf.getAttribute('sourceLinked') !== '1') o.fmt = nf.getAttribute('formatCode');
    o.text = textOf(kid(dl, 'txPr'), X, (inherit && inherit.text) || base);
    const sep = kid(dl, 'separator'); if (sep) o.sep = sep.textContent;
    const del = {}, pts = {};
    kids(dl, 'dLbl').forEach((d) => {
      const i = +val(d, 'idx', -1);
      if (i < 0) return;
      if (bool(d, 'delete', false)) { del[i] = 1; return; }
      const q = {};
      ['showVal', 'showPercent', 'showCatName', 'showSerName'].forEach((k) => { if (kid(d, k)) q[k] = bool(d, k, false); });
      const ps = val(d, 'dLblPos', null); if (ps) q.pos = ps;
      const nf2 = kid(d, 'numFmt'); if (nf2 && nf2.getAttribute('formatCode') && nf2.getAttribute('sourceLinked') !== '1') q.fmt = nf2.getAttribute('formatCode');
      if (kid(d, 'txPr')) q.text = textOf(kid(d, 'txPr'), X, o.text);
      const rt = kid(d, 'tx') && richText(kid(d, 'tx'), X, o.text); if (rt && rt.text) q.custom = rt.text;
      if (Object.keys(q).length) pts[i] = q;
    });
    if (Object.keys(del).length) o.del = del;
    if (Object.keys(pts).length) o.pts = pts;
    return o;
  }
  function axisOf(a, kind, X, base) {
    const sc = kid(a, 'scaling');
    const ax = {
      id: val(a, 'axId'), kind: kind === 'valAx' ? 'val' : kind === 'dateAx' ? 'date' : kind === 'serAx' ? 'ser' : 'cat',
      del: bool(a, 'delete', false), pos: val(a, 'axPos', 'b'), cross: val(a, 'crossAx'),
      reverse: val(sc, 'orientation', 'minMax') === 'maxMin',
      min: num(sc, 'min', null), max: num(sc, 'max', null), log: num(sc, 'logBase', null),
      major: num(a, 'majorUnit', null), tick: val(a, 'majorTickMark', 'out'), lblPos: val(a, 'tickLblPos', 'nextTo'),
      crosses: val(a, 'crosses', 'autoZero'), crossesAt: num(a, 'crossesAt', null), between: val(a, 'crossBetween', null),
      skip: num(a, 'tickLblSkip', null),
    };
    const nf = kid(a, 'numFmt');
    if (nf) { ax.fmt = nf.getAttribute('formatCode'); ax.linked = nf.getAttribute('sourceLinked') === '1'; }
    const sp = kid(a, 'spPr');
    const ln = lineOf(sp, X);
    ax.line = ln === undefined ? { color: '#bfbfbf', w: 1 } : ln && Object.assign({ color: '#bfbfbf', w: 1 }, ln);
    const g = kid(a, 'majorGridlines');
    if (g) { const gl = lineOf(kid(g, 'spPr'), X); ax.grid = gl === null ? null : Object.assign({ color: '#d9d9d9', w: 1 }, gl || {}); }
    const gm = kid(a, 'minorGridlines');
    if (gm) { const gl = lineOf(kid(gm, 'spPr'), X); ax.gridMinor = gl === null ? null : Object.assign({ color: '#eeeeee', w: 0.75 }, gl || {}); }
    ax.minor = num(a, 'minorUnit', null);
    ax.text = textOf(kid(a, 'txPr'), X, base);
    const t = kid(a, 'title');
    if (t) { const rt = richText(kid(t, 'tx'), X, Object.assign({}, base, { b: true })); if (rt && rt.text) ax.title = rt; }
    const du = kid(a, 'dispUnits');
    if (du) { const bu = val(du, 'builtInUnit', null); const map = { hundreds: 100, thousands: 1e3, tenThousands: 1e4, hundredThousands: 1e5, millions: 1e6, tenMillions: 1e7, hundredMillions: 1e8, billions: 1e9, trillions: 1e12 }; ax.unit = num(du, 'custUnit', null) || map[bu] || null; }
    return ax;
  }
  function markerOf(m, X) {
    if (!m) return null;
    const o = { symbol: val(m, 'symbol', 'auto') };
    const sz = num(m, 'size', null); if (sz) o.size = sz;
    const sp = kid(m, 'spPr');
    const f = fillOf(sp, X); if (f !== undefined) o.fill = f;
    const l = lineOf(sp, X); if (l !== undefined) o.line = l;
    return o;
  }

  function parse(doc, X) {
    X = Object.assign({ color: () => null, font: '', accents: DEF_ACC }, X || {});
    const cs = doc && doc.documentElement;
    if (!cs) return null;
    const chart = kid(cs, 'chart');
    if (!chart) return null;
    const base = textOf(kid(cs, 'txPr'), X, { size: 10, color: '#000000', font: X.font || '' });
    const spec = { v: 1, base, plots: [], axes: {}, acc: (X.accents || DEF_ACC).slice(0, 6) };
    const csp = kid(cs, 'spPr');
    const bg = fillOf(csp, X); if (bg) { spec.bg = bg; const a = alphaOf(csp); if (a < 1) spec.bgA = a; }
    const bd = lineOf(csp, X); if (bd) spec.border = Object.assign({ color: '#d9d9d9', w: 1 }, bd);
    spec.blanks = val(chart, 'dispBlanksAs', 'gap');
    const t = kid(chart, 'title');
    const atd = bool(chart, 'autoTitleDeleted', false);
    if (t) {
      const tb = textOf(kid(t, 'txPr'), X, Object.assign({}, base, { size: Math.round(base.size * 1.4 * 10) / 10, b: !kid(cs, 'txPr') }));
      const rt = richText(kid(t, 'tx'), X, tb);
      spec.title = rt && rt.text ? rt : Object.assign({ auto: true }, tb);
      const lay = layoutOf(kid(t, 'layout')); if (lay) spec.title.layout = lay;
      spec.title.overlay = bool(t, 'overlay', false);
    }
    const pa = kid(chart, 'plotArea');
    if (!pa) return null;
    spec.plotLayout = layoutOf(kid(pa, 'layout'));
    const psp = kid(pa, 'spPr');
    const pbg = fillOf(psp, X); if (pbg) spec.plotBg = pbg;
    const pbd = lineOf(psp, X); if (pbd) spec.plotBorder = Object.assign({ color: '#d9d9d9', w: 1 }, pbd);
    ['catAx', 'valAx', 'dateAx', 'serAx'].forEach((k) => kids(pa, k).forEach((a) => { const ax = axisOf(a, k, X, base); spec.axes[ax.id] = ax; }));
    let gi = 0;
    for (const p of Array.from(pa.children)) {
      const kind = KINDS[p.localName];
      if (!kind) continue;
      const plot = { kind, axIds: kids(p, 'axId').map((e) => e.getAttribute('val')) };
      plot.vary = bool(p, 'varyColors', false);
      if (kind === 'bar') {
        plot.dir = val(p, 'barDir', 'col');
        plot.grouping = val(p, 'grouping', 'clustered');
        plot.gap = num(p, 'gapWidth', 150);
        plot.overlap = num(p, 'overlap', /stacked/i.test(plot.grouping) ? 100 : 0);
      } else if (kind === 'line' || kind === 'area') {
        plot.grouping = val(p, 'grouping', 'standard');
        if (kind === 'line') plot.marker = bool(p, 'marker', true);
        if (kind === 'line' && kid(p, 'dropLines')) plot.dropLines = true;
      } else if (kind === 'pie' || kind === 'doughnut') {
        plot.first = num(p, 'firstSliceAng', 0);
        if (kind === 'doughnut') plot.hole = num(p, 'holeSize', 50);
        if (p.localName === 'pie3DChart') plot.d3 = true;
      } else if (kind === 'scatter') {
        plot.style = val(p, 'scatterStyle', 'lineMarker');
      } else if (kind === 'radar') {
        plot.style = val(p, 'radarStyle', 'marker');
      }
      const plotLbls = dLblsOf(p, X, base, null);
      plot.series = kids(p, 'ser').map((ser) => {
        const idx = num(ser, 'idx', gi);
        const order = num(ser, 'order', gi);
        gi++;
        const s = { idx, order, name: serName(ser) || '계열' + (order + 1) };
        const sp = kid(ser, 'spPr');
        const f = fillOf(sp, X); if (f !== undefined) s.fill = f;
        const fa = alphaOf(sp); if (fa < 1) s.fillA = fa;
        const l = lineOf(sp, X); if (l !== undefined) s.line = l;
        s.auto = autoColor(idx, X.accents);
        if (kind === 'scatter') {
          const xs = strData(kid(ser, 'xVal'));
          const ys = numData((kid(ser, 'yVal') || {}).firstElementChild);
          s.values = ys.vals; s.fmt = ys.fmt;
          if (xs) { s.xs = xs.nums || xs.labels.map((_, i) => i + 1); if (!xs.nums) s.xLabels = xs.labels; }
          else s.xs = s.values.map((_, i) => i + 1);
        } else {
          const vd = numData((kid(ser, 'val') || {}).firstElementChild);
          s.values = vd.vals; s.fmt = vd.fmt;
          const cd = strData(kid(ser, 'cat'));
          if (cd) {
            s.cats = cd.labels;
            const dax = plot.axIds.map((id) => spec.axes[id]).find((a) => a && a.kind === 'date');
            if (dax && cd.nums) { const code = dax.fmt && !dax.linked ? dax.fmt : cd.fmt && !/^general$/i.test(cd.fmt) ? cd.fmt : dax.fmt || 'yyyy-mm-dd'; s.cats = cd.nums.map((v) => (v == null ? '' : fmtNum(v, code))); }
          }
        }
        const mk = kid(ser, 'marker'); if (mk) s.marker = markerOf(mk, X);
        if (kid(ser, 'smooth')) s.smooth = bool(ser, 'smooth', false);
        const exp = num(ser, 'explosion', 0); if (exp) s.explode = exp;
        const pts = {};
        kids(ser, 'dPt').forEach((d) => { const i = num(d, 'idx', -1); if (i < 0) return; const o = {}; const dsp = kid(d, 'spPr'); const ff = fillOf(dsp, X); if (ff !== undefined) o.fill = ff; const ll = lineOf(dsp, X); if (ll !== undefined) o.line = ll; const ex = num(d, 'explosion', 0); if (ex) o.explode = ex; const m = kid(d, 'marker'); if (m) o.marker = markerOf(m, X); pts[i] = o; });
        if (Object.keys(pts).length) s.pts = pts;
        const lb = dLblsOf(ser, X, base, plotLbls);
        const any = (q) => q && (q.showVal || q.showPercent || q.showCatName || q.showSerName || q.custom);
        if (lb && (any(lb) || Object.values(lb.pts || {}).some(any))) s.labels = lb;
        if (kid(ser, 'trendline')) s.trend = true;
        return s;
      }).sort((a, b) => a.order - b.order);
      spec.plots.push(plot);
    }
    // categories (from first series that has them)
    const allSer = spec.plots.flatMap((p) => p.series);
    const withCats = allSer.find((s) => s.cats && s.cats.length);
    const n = Math.max(0, ...allSer.map((s) => (s.values || []).length));
    spec.cats = withCats ? withCats.cats.slice() : Array.from({ length: n }, (_, i) => String(i + 1));
    while (spec.cats.length < n) spec.cats.push('');
    // legend
    const lg = kid(chart, 'legend');
    if (lg) {
      spec.legend = { pos: val(lg, 'legendPos', 'r'), overlay: bool(lg, 'overlay', false), text: textOf(kid(lg, 'txPr'), X, base) };
      const lay = layoutOf(kid(lg, 'layout')); if (lay) spec.legend.layout = lay;
      const del = kids(lg, 'legendEntry').filter((e) => bool(e, 'delete', false)).map((e) => num(e, 'idx', -1));
      if (del.length) spec.legend.del = del;
      const lsp = kid(lg, 'spPr'); const lf = fillOf(lsp, X); if (lf) spec.legend.bg = lf; const ll = lineOf(lsp, X); if (ll) spec.legend.border = ll;
    }
    if (!t && !atd && allSer.length === 1) spec.title = Object.assign({ auto: true, text: allSer[0].name }, textOf(null, X, Object.assign({}, base, { size: Math.round(base.size * 1.4 * 10) / 10, b: !kid(cs, 'txPr') })));
    if (spec.title && spec.title.auto && !spec.title.text) {
      if (allSer.length === 1) spec.title.text = allSer[0].name;
      else delete spec.title;
    }
    return spec;
  }
  function canDraw(spec) { return !!(spec && spec.plots && spec.plots.some((p) => DRAWABLE[p.kind] && p.series.length)); }

  /* ---------- text measure ---------- */
  let mctx = null;
  function fontStack(f) { return (f ? `'${String(f).replace(/'/g, '')}',` : '') + "'Malgun Gothic','맑은 고딕','Apple SD Gothic Neo','Noto Sans KR',sans-serif"; }
  function tw(s, st) {
    const px = (st.size || 10) * PX;
    if (typeof document === 'undefined') return String(s).length * px * 0.6;
    if (!mctx) mctx = document.createElement('canvas').getContext('2d');
    mctx.font = `${st.b ? 'bold ' : ''}${px}px ${fontStack(st.font)}`;
    return Math.max(...String(s).split('\n').map((l) => mctx.measureText(l).width));
  }
  function txt(x, y, s, st, o) {
    o = o || {};
    const px = (st.size || 10) * PX;
    const lines = String(s).split('\n');
    const anchor = o.anchor || 'middle';
    const tr = o.rot ? ` transform="rotate(${r2(o.rot)} ${r2(x)} ${r2(y)})"` : '';
    const fill = o.color || st.color || '#595959';
    const lh = px * 1.15;
    const y0 = o.vmid ? y - ((lines.length - 1) * lh) / 2 + px * 0.35 : o.top ? y + px * 0.85 : y;
    const span = lines.length === 1 ? esc(lines[0]) : lines.map((l, i) => `<tspan x="${r2(x)}" y="${r2(y0 + i * lh)}">${esc(l)}</tspan>`).join('');
    return `<text x="${r2(x)}" y="${r2(y0)}" font-size="${r2(px)}"${st.b ? ' font-weight="bold"' : ''}${st.i ? ' font-style="italic"' : ''} text-anchor="${anchor}" fill="${fill}"${st.font ? ` font-family="${esc(fontStack(st.font))}"` : ''}${tr}>${span}</text>`;
  }
  function dashAttr(ln) {
    if (!ln || !ln.dash) return '';
    const w = Math.max(1, ln.w || 1);
    const m = { dash: [4, 3], sysDash: [3, 1], lgDash: [8, 3], dashDot: [4, 3, 1, 3], sysDot: [1, 1], dot: [1, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDot: [3, 1, 1, 1] }[ln.dash] || [4, 3];
    return ` stroke-dasharray="${m.map((v) => r2(v * w)).join(' ')}"`;
  }

  /* ---------- scales ---------- */
  function niceStep(raw) {
    if (!(raw > 0)) return 1;
    const e = Math.pow(10, Math.floor(Math.log10(raw)));
    const f = raw / e;
    return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 5 ? 5 : 10) * e;
  }
  function scaleFor(dmin, dmax, ax, nTarget, percent) {
    if (percent) return { lo: ax && ax.min != null ? ax.min : 0, hi: ax && ax.max != null ? ax.max : 1, step: (ax && ax.major) || 0.1 };
    if (!isFinite(dmin) || !isFinite(dmax)) { dmin = 0; dmax = 1; }
    let lo = ax && ax.min != null ? ax.min : dmin >= 0 ? 0 : dmin;
    let hi = ax && ax.max != null ? ax.max : dmax <= 0 && dmin < 0 ? 0 : dmax;
    if (ax && ax.min == null && dmin > 0 && dmin > (dmax * 5) / 6) lo = dmin - (dmax - dmin) / 2;
    if (ax && ax.max == null && dmax < 0 && dmax < (dmin * 5) / 6) hi = dmax + (dmax - dmin) / 2;
    if (hi <= lo) { hi = lo + (Math.abs(lo) || 1); }
    let span = hi - lo;
    if (!(ax && ax.max != null) && hi > 0) span += span * 0.05;
    if (!(ax && ax.min != null) && lo < 0) span += (hi - lo) * 0.05;
    const step = (ax && ax.major) || niceStep(span / Math.max(2, nTarget));
    if (!(ax && ax.min != null)) lo = Math.floor(lo / step + 1e-9) * step;
    if (!(ax && ax.max != null)) { const h2 = hi + (hi > 0 ? (hi - lo) * 0.05 : 0); hi = Math.ceil(h2 / step - 1e-9) * step; if (hi === lo) hi = lo + step; }
    return { lo, hi, step };
  }
  function ticksOf(sc) { const out = []; const n = Math.round((sc.hi - sc.lo) / sc.step); if (n > 200 || !(n >= 0)) return [sc.lo, sc.hi]; for (let i = 0; i <= n; i++) out.push(+(sc.lo + i * sc.step).toPrecision(12)); return out; }
  function axFmt(ax, sc, ser, percent) {
    let code = ax && ax.fmt && !(ax.linked && ser && ser.fmt) ? ax.fmt : ser && ser.fmt;
    if (ax && ax.linked && ser && ser.fmt) code = ser.fmt;
    if (percent && (!code || /^general$/i.test(code))) code = '0%';
    const dec = sc && sc.step < 1 ? Math.min(6, Math.ceil(-Math.log10(sc.step) - 1e-9)) : 0;
    return (v) => { if (ax && ax.unit) v = v / ax.unit; if (!code || /^general$/i.test(code)) return dec ? String(+v.toFixed(dec)) : general(+v.toPrecision(12)); return fmtNum(v, code); };
  }

  /* ---------- svg ---------- */
  function seriesColor(s, plot, i) { const c = s.fill != null ? s.fill : s.line && s.line.color; return c || s.auto; }
  function lineColor(s) { return (s.line && s.line.color) || s.auto; }
  function legendEntries(spec) {
    const out = [];
    const p0 = spec.plots[0];
    if (spec.plots.length === 1 && p0 && (p0.kind === 'pie' || p0.kind === 'doughnut' || (p0.vary && p0.series.length === 1 && p0.kind !== 'line'))) {
      const s = p0.series[0];
      spec.cats.forEach((c, i) => { if (s.values[i] == null && p0.kind !== 'bar') return; const pt = (s.pts || {})[i] || {}; out.push({ label: c, kind: 'box', color: pointColor(p0, s, i, spec), line: pt.line || s.line, i }); });
    } else {
      spec.plots.forEach((p) => p.series.forEach((s) => {
        if (p.kind === 'line' || (p.kind === 'scatter' && !/marker$/i.test(p.style) && p.style !== 'marker') || (p.kind === 'radar' && p.style !== 'filled')) out.push({ label: s.name, kind: 'line', color: lineColor(s), line: s.line, marker: markerFor(s, p), i: s.idx });
        else if (p.kind === 'scatter') out.push({ label: s.name, kind: 'line', color: lineColor(s), line: s.line, marker: markerFor(s, p), i: s.idx });
        else out.push({ label: s.name, kind: 'box', color: seriesColor(s, p), line: s.line, i: s.idx });
      }));
    }
    const del = (spec.legend && spec.legend.del) || [];
    const res = out.filter((e) => !del.includes(e.i));
    // Office lists stacked/horizontal series bottom-up in a vertical legend, matching the drawing
    const vert = spec.legend && /^(r|l|tr)$/.test(spec.legend.pos) && !spec.legend.layout;
    if (vert && spec.plots.length === 1 && p0 && ((p0.kind === 'bar' && (p0.dir === 'bar' || /stacked/i.test(p0.grouping || ''))) || (p0.kind === 'area' && /stacked/i.test(p0.grouping || ''))) && !(p0.vary && p0.series.length === 1)) res.reverse();
    return res;
  }
  function pointColor(p, s, i, spec) {
    const pt = (s.pts || {})[i] || {};
    if (pt.fill !== undefined) return pt.fill;
    if (p.vary) return autoColor(i, spec.acc);
    return s.fill !== undefined ? s.fill : s.auto;
  }
  const AUTO_SYM = ['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'plus', 'dash'];
  function markerFor(s, p, ptIdx) {
    const m = Object.assign({}, s.marker || {}, ptIdx != null && s.pts && s.pts[ptIdx] && s.pts[ptIdx].marker ? s.pts[ptIdx].marker : {});
    let sym = m.symbol || 'auto';
    if (p.kind === 'line' && p.marker === false && sym === 'auto') return null;
    if (p.kind === 'scatter' && (p.style === 'line' || p.style === 'smooth') && sym === 'auto') return null;
    if (p.kind === 'radar' && p.style !== 'marker' && sym === 'auto') return null;
    if (sym === 'none') return null;
    if (sym === 'auto') sym = s.marker ? 'circle' : AUTO_SYM[s.idx % AUTO_SYM.length];
    const col = lineColor(s);
    return { symbol: sym, size: (m.size || 5) * PX, fill: m.fill !== undefined ? m.fill : col, line: m.line !== undefined ? m.line : { color: col, w: 0.75 } };
  }
  function markerSVG(x, y, m) {
    if (!m) return '';
    const r = m.size / 2;
    const f = m.fill || 'none', st = m.line ? `stroke="${m.line.color || f}" stroke-width="${r2(Math.max(0.5, m.line.w || 0.75))}"` : 'stroke="none"';
    switch (m.symbol) {
      case 'square': return `<rect x="${r2(x - r)}" y="${r2(y - r)}" width="${r2(r * 2)}" height="${r2(r * 2)}" fill="${f}" ${st}/>`;
      case 'diamond': return `<path d="M${r2(x)} ${r2(y - r)}L${r2(x + r)} ${r2(y)}L${r2(x)} ${r2(y + r)}L${r2(x - r)} ${r2(y)}Z" fill="${f}" ${st}/>`;
      case 'triangle': return `<path d="M${r2(x)} ${r2(y - r)}L${r2(x + r)} ${r2(y + r)}L${r2(x - r)} ${r2(y + r)}Z" fill="${f}" ${st}/>`;
      case 'x': return `<path d="M${r2(x - r)} ${r2(y - r)}L${r2(x + r)} ${r2(y + r)}M${r2(x + r)} ${r2(y - r)}L${r2(x - r)} ${r2(y + r)}" stroke="${(m.line && m.line.color) || f}" stroke-width="1.2"/>`;
      case 'plus': return `<path d="M${r2(x - r)} ${r2(y)}L${r2(x + r)} ${r2(y)}M${r2(x)} ${r2(y - r)}L${r2(x)} ${r2(y + r)}" stroke="${(m.line && m.line.color) || f}" stroke-width="1.2"/>`;
      case 'star': return `<path d="M${r2(x - r)} ${r2(y - r)}L${r2(x + r)} ${r2(y + r)}M${r2(x + r)} ${r2(y - r)}L${r2(x - r)} ${r2(y + r)}M${r2(x)} ${r2(y - r)}L${r2(x)} ${r2(y + r)}" stroke="${(m.line && m.line.color) || f}" stroke-width="1.2"/>`;
      case 'dash': return `<rect x="${r2(x - r)}" y="${r2(y - r / 4)}" width="${r2(r * 2)}" height="${r2(r / 2)}" fill="${f}"/>`;
      case 'dot': return `<rect x="${r2(x - r / 4)}" y="${r2(y - r / 4)}" width="${r2(r / 2)}" height="${r2(r / 2)}" fill="${f}"/>`;
      default: return `<circle cx="${r2(x)}" cy="${r2(y)}" r="${r2(r)}" fill="${f}" ${st}/>`;
    }
  }
  function smoothPath(pts) {
    if (pts.length < 3) return pts.map((p, i) => (i ? 'L' : 'M') + r2(p[0]) + ' ' + r2(p[1])).join('');
    let d = `M${r2(pts[0][0])} ${r2(pts[0][1])}`;
    for (let i = 0; i < pts.length - 1; i++) {
      const p0 = pts[i - 1] || pts[i], p1 = pts[i], p2 = pts[i + 1], p3 = pts[i + 2] || p2;
      const c1 = [p1[0] + (p2[0] - p0[0]) / 6, p1[1] + (p2[1] - p0[1]) / 6], c2 = [p2[0] - (p3[0] - p1[0]) / 6, p2[1] - (p3[1] - p1[1]) / 6];
      d += `C${r2(c1[0])} ${r2(c1[1])} ${r2(c2[0])} ${r2(c2[1])} ${r2(p2[0])} ${r2(p2[1])}`;
    }
    return d;
  }
  function labelAt(lb, i) { return lb && lb.pts && lb.pts[i] ? Object.assign({}, lb, lb.pts[i]) : lb; }
  function labelText(lb, s, i, v, cat, pct) {
    lb = labelAt(lb, i);
    if (lb.custom) return lb.custom;
    const parts = [];
    if (lb.showSerName) parts.push(s.name);
    if (lb.showCatName) parts.push(cat);
    if (lb.showVal) parts.push(fmtNum(v, lb.fmt || s.fmt || null));
    if (lb.showPercent && pct != null) parts.push(fmtNum(pct, lb.fmt && /%/.test(lb.fmt) ? lb.fmt : '0%'));
    return parts.join(lb.sep != null ? lb.sep : lb.showCatName && (lb.showVal || lb.showPercent) && parts.length === 2 ? '\n' : ', ');
  }
  function placeLegend(spec, W, H, area, entries) {
    const L = spec.legend;
    if (!L || !entries.length) return { svg: '', area };
    const st = L.text;
    const px = st.size * PX;
    const sym = px * 0.7, gap = px * 0.35, padX = px * 0.6, rowH = px * 1.35;
    const items = entries.map((e) => ({ e, w: (e.kind === 'line' ? px * 1.6 : sym) + gap + tw(e.label, st) }));
    const vertical = L.pos === 'r' || L.pos === 'l';
    let boxes = [], bw = 0, bh = 0;
    const lay = L.layout;
    const maxW = lay && lay.w != null ? lay.w * W : vertical ? W * 0.45 : area.w;
    if (vertical) {
      bw = Math.min(maxW, Math.max(...items.map((it) => it.w)) + padX);
      items.forEach((it, i) => boxes.push({ it, x: 0, y: i * rowH }));
      bh = items.length * rowH;
    } else {
      let x = 0, y = 0, rowW = [];
      items.forEach((it) => { const w = it.w + padX * 1.4; if (x > 0 && x + w > maxW) { rowW.push(x); x = 0; y += rowH; } boxes.push({ it, x, y, row: rowW.length }); x += w; });
      rowW.push(x);
      bw = Math.max(...rowW); bh = y + rowH;
      boxes.forEach((b) => { b.x += (bw - rowW[b.row]) / 2; });
    }
    let lx, ly;
    const m = Math.max(4, px * 0.5);
    if (lay) { lx = lay.x * W; ly = lay.y * H; if (lay.w != null && !vertical) { const off = (lay.w * W - bw) / 2; if (off > 0) lx += off; } if (lay.h != null) { const off = (lay.h * H - bh) / 2; if (off > 0) ly += off; } }
    else if (L.pos === 'r') { lx = area.x + area.w - bw; ly = area.y + (area.h - bh) / 2; if (!L.overlay) area = Object.assign({}, area, { w: area.w - bw - m }); }
    else if (L.pos === 'l') { lx = area.x; ly = area.y + (area.h - bh) / 2; if (!L.overlay) area = Object.assign({}, area, { x: area.x + bw + m, w: area.w - bw - m }); }
    else if (L.pos === 't') { lx = area.x + (area.w - bw) / 2; ly = area.y; if (!L.overlay) area = Object.assign({}, area, { y: area.y + bh + m * 0.6, h: area.h - bh - m * 0.6 }); }
    else if (L.pos === 'tr') { lx = area.x + area.w - bw; ly = area.y; if (!L.overlay) area = Object.assign({}, area, { w: area.w - bw - m }); }
    else { lx = area.x + (area.w - bw) / 2; ly = area.y + area.h - bh; if (!L.overlay) area = Object.assign({}, area, { h: area.h - bh - m * 0.6 }); }
    let svg = '';
    if (L.bg || L.border) svg += `<rect x="${r2(lx - 3)}" y="${r2(ly - 2)}" width="${r2(bw + 6)}" height="${r2(bh + 4)}" fill="${L.bg || 'none'}" stroke="${(L.border && L.border.color) || 'none'}"/>`;
    boxes.forEach((b) => {
      const e = b.it.e, x = lx + b.x + (vertical ? 0 : padX * 0.7), cy = ly + b.y + rowH / 2;
      let sw;
      if (e.kind === 'line') {
        sw = px * 1.6;
        const ln = e.line || {};
        if (e.line !== null) svg += `<line x1="${r2(x)}" y1="${r2(cy)}" x2="${r2(x + sw)}" y2="${r2(cy)}" stroke="${e.color}" stroke-width="${r2(Math.min(4, Math.max(1, ln.w || 3)))}"${dashAttr(ln)}/>`;
        if (e.marker) svg += markerSVG(x + sw / 2, cy, Object.assign({}, e.marker, { size: Math.min(e.marker.size, px * 0.8) }));
      } else {
        sw = sym;
        svg += `<rect x="${r2(x)}" y="${r2(cy - sym / 2)}" width="${r2(sym)}" height="${r2(sym)}" fill="${e.color || 'none'}"${e.line && e.line.color ? ` stroke="${e.line.color}" stroke-width="0.75"` : ''}/>`;
      }
      svg += txt(x + sw + gap, cy + px * 0.35, e.label, st, { anchor: 'start' });
    });
    return { svg, area, box: { x: lx, y: ly, w: bw, h: bh } };
  }

  function svg(spec, W, H) {
    W = Math.max(1, W); H = Math.max(1, H);
    const ff = fontStack(spec.base && spec.base.font);
    let out = `<svg class="pe-svg ol-chart" xmlns="http://www.w3.org/2000/svg" width="${r2(W)}" height="${r2(H)}" viewBox="0 0 ${r2(W)} ${r2(H)}" font-family="${esc(ff)}" overflow="hidden">`;
    if (spec.bg || spec.border) out += `<rect x="0.5" y="0.5" width="${r2(W - 1)}" height="${r2(H - 1)}" fill="${spec.bg || 'none'}"${spec.bgA != null ? ` fill-opacity="${spec.bgA}"` : ''} stroke="${(spec.border && spec.border.color) || 'none'}" stroke-width="${r2((spec.border && spec.border.w) || 0)}"/>`;
    if (!canDraw(spec)) { out += txt(W / 2, H / 2, '차트 (이 형식은 표시할 수 없음)', { size: 12, color: '#7f7f7f' }); return out + '</svg>'; }
    spec.acc = spec.acc || DEF_ACC;
    const base = spec.base || { size: 10, color: '#595959' };
    const pad = Math.max(6, Math.min(W, H) * 0.02);
    let area = { x: pad, y: pad, w: W - pad * 2, h: H - pad * 2 };
    // title
    if (spec.title && spec.title.text) {
      const T = spec.title, px = T.size * PX, lines = String(T.text).split('\n').length;
      if (T.layout) out += txt(T.layout.x * W + tw(T.text, T) / 2, T.layout.y * H, T.text, T, { top: true });
      else {
        out += txt(W / 2, area.y, T.text, T, { top: true });
        if (!T.overlay) { const th = lines * px * 1.15 + px * 0.45; area.y += th; area.h -= th; }
      }
    }
    const plots = spec.plots.filter((p) => DRAWABLE[p.kind] && p.series.length);
    const entries = legendEntries(spec);
    const lg = placeLegend(spec, W, H, area, entries);
    area = lg.area;
    const polar = plots.every((p) => p.kind === 'pie' || p.kind === 'doughnut');
    let body = '';
    if (polar) body = drawPolar(spec, plots, area, W, H);
    else if (plots.some((p) => p.kind === 'radar')) body = drawRadar(spec, plots.filter((p) => p.kind === 'radar'), area, W, H);
    else body = drawCartesian(spec, plots.filter((p) => p.kind !== 'pie' && p.kind !== 'doughnut' && p.kind !== 'radar'), area, W, H);
    out += body + lg.svg + '</svg>';
    return out;
  }

  function plotRectFrom(spec, area, W, H) {
    const L = spec.plotLayout;
    if (L && L.w != null && L.h != null && L.xMode === 'edge') return { x: L.x * W, y: L.y * H, w: L.w * W, h: L.h * H, inner: L.target === 'inner' };
    return null;
  }

  /* ----- pie / doughnut ----- */
  function drawPolar(spec, plots, area, W, H) {
    let out = '';
    const p = plots[0];
    const manual = plotRectFrom(spec, area, W, H);
    const rect = manual || area;
    const lblOut = p.kind === 'pie' && p.series.some((s) => s.labels && s.labels.pos === 'outEnd');
    const R = Math.max(4, (Math.min(rect.w, rect.h) / 2) * (manual ? (lblOut ? 0.85 : 1) : lblOut ? 0.78 : 0.92));
    const cx = rect.x + rect.w / 2, cy = rect.y + rect.h / 2;
    const rings = p.kind === 'doughnut' ? p.series : [p.series[0]];
    const hole = p.kind === 'doughnut' ? R * Math.max(0.1, Math.min(0.9, (p.hole || 50) / 100)) : 0;
    const ringW = (R - hole) / rings.length;
    const labels = [];
    rings.forEach((s, ri) => {
      const vals = s.values.map((v) => (v == null || v < 0 ? 0 : v));
      const tot = vals.reduce((a, b) => a + b, 0) || 1;
      let ang = ((p.first || 0) * Math.PI) / 180;
      const r1 = R - ri * ringW, r0 = r1 - ringW;
      vals.forEach((v, i) => {
        const a0 = ang, a1 = ang + (v / tot) * Math.PI * 2;
        ang = a1;
        if (!v) return;
        const pt = (s.pts || {})[i] || {};
        const col = pointColor(p, s, i, spec);
        const ex = p.kind === 'pie' && (pt.explode || s.explode) ? (((pt.explode || s.explode) / 100) * R) : 0;
        const mid = (a0 + a1) / 2;
        const ox = Math.sin(mid) * ex, oy = -Math.cos(mid) * ex;
        const P = (a, r) => [cx + ox + Math.sin(a) * r, cy + oy - Math.cos(a) * r];
        const large = a1 - a0 > Math.PI ? 1 : 0;
        const ln = pt.line !== undefined ? pt.line : s.line !== undefined ? s.line : { color: '#ffffff', w: 1 };
        const stroke = ln ? ` stroke="${ln.color || '#ffffff'}" stroke-width="${r2(Math.max(0.5, ln.w || 1))}" stroke-linejoin="round"` : '';
        let d;
        if (a1 - a0 >= Math.PI * 2 - 1e-6) {
          d = `M${r2(cx + ox)} ${r2(cy + oy - r1)}A${r2(r1)} ${r2(r1)} 0 1 1 ${r2(cx + ox - 0.01)} ${r2(cy + oy - r1)}Z` + (r0 > 0 ? `M${r2(cx + ox)} ${r2(cy + oy - r0)}A${r2(r0)} ${r2(r0)} 0 1 0 ${r2(cx + ox - 0.01)} ${r2(cy + oy - r0)}Z` : '');
        } else if (r0 > 0) {
          const [x1, y1] = P(a0, r1), [x2, y2] = P(a1, r1), [x3, y3] = P(a1, r0), [x4, y4] = P(a0, r0);
          d = `M${r2(x1)} ${r2(y1)}A${r2(r1)} ${r2(r1)} 0 ${large} 1 ${r2(x2)} ${r2(y2)}L${r2(x3)} ${r2(y3)}A${r2(r0)} ${r2(r0)} 0 ${large} 0 ${r2(x4)} ${r2(y4)}Z`;
        } else {
          const [x1, y1] = P(a0, r1), [x2, y2] = P(a1, r1);
          d = `M${r2(cx + ox)} ${r2(cy + oy)}L${r2(x1)} ${r2(y1)}A${r2(r1)} ${r2(r1)} 0 ${large} 1 ${r2(x2)} ${r2(y2)}Z`;
        }
        out += `<path d="${d}" fill="${col}" fill-rule="evenodd"${stroke}/>`;
        const lb = s.labels;
        if (lb && !(lb.del && lb.del[i])) {
          const t = labelText(lb, s, i, s.values[i], spec.cats[i] || '', v / tot);
          if (t) {
            const L = labelAt(lb, i);
            let lr = r0 > 0 ? (r0 + r1) / 2 : r1 * (L.pos === 'ctr' ? 0.5 : L.pos === 'inEnd' ? 0.8 : 0.68);
            let anchor = 'middle';
            if (L.pos === 'outEnd' && p.kind === 'pie') { lr = r1 + (L.text.size * PX) * 0.9; anchor = Math.sin(mid) > 0.2 ? 'start' : Math.sin(mid) < -0.2 ? 'end' : 'middle'; }
            const [lx, ly] = P(mid, lr);
            labels.push(txt(lx, ly, t, L.text, { anchor, vmid: true }));
          }
        }
      });
    });
    return out + labels.join('');
  }
  function base(spec) { return spec.base || { size: 10, color: '#595959' }; }

  /* ----- radar ----- */
  function drawRadar(spec, plots, area, W, H) {
    const p = plots[0];
    const n = spec.cats.length || 1;
    const B = base(spec);
    const labW = Math.max(...spec.cats.map((c) => tw(c, B)), 10);
    const R = Math.max(10, Math.min(area.w - labW * 2, area.h - B.size * PX * 3) / 2);
    const cx = area.x + area.w / 2, cy = area.y + area.h / 2;
    const valAx = Object.values(spec.axes).find((a) => a.kind === 'val') || {};
    let dmin = Infinity, dmax = -Infinity;
    p.series.forEach((s) => s.values.forEach((v) => { if (v != null) { dmin = Math.min(dmin, v); dmax = Math.max(dmax, v); } }));
    const sc = scaleFor(dmin, dmax, valAx, 5, false);
    const rv = (v) => ((v - sc.lo) / (sc.hi - sc.lo)) * R;
    const P = (i, r) => [cx + Math.sin((i / n) * Math.PI * 2) * r, cy - Math.cos((i / n) * Math.PI * 2) * r];
    let out = '';
    const grid = valAx.grid === undefined ? { color: '#d9d9d9', w: 1 } : valAx.grid;
    ticksOf(sc).forEach((t) => { const r = rv(t); if (grid) out += `<path d="${Array.from({ length: n }, (_, i) => (i ? 'L' : 'M') + P(i, r).map(r2).join(' ')).join('')}Z" fill="none" stroke="${grid.color}" stroke-width="${r2(grid.w || 1)}"/>`; if (!valAx.del) out += txt(cx - 4, cy - r + B.size * PX * 0.35, axFmt(valAx, sc, p.series[0], false)(t), valAx.text || B, { anchor: 'end' }); });
    for (let i = 0; i < n; i++) { const [x, y] = P(i, R); out += `<line x1="${r2(cx)}" y1="${r2(cy)}" x2="${r2(x)}" y2="${r2(y)}" stroke="#d9d9d9"/>`; const [lx, ly] = P(i, R + B.size * PX * 0.9); out += txt(lx, ly, spec.cats[i], B, { vmid: true, anchor: Math.abs(lx - cx) < 4 ? 'middle' : lx > cx ? 'start' : 'end' }); }
    p.series.forEach((s) => {
      const pts = s.values.map((v, i) => P(i, rv(v == null ? sc.lo : v)));
      const col = lineColor(s);
      const d = pts.map((q, i) => (i ? 'L' : 'M') + r2(q[0]) + ' ' + r2(q[1])).join('') + 'Z';
      if (p.style === 'filled') out += `<path d="${d}" fill="${seriesColor(s, p)}" fill-opacity="0.85"/>`;
      else out += `<path d="${d}" fill="none" stroke="${col}" stroke-width="${r2((s.line && s.line.w) || 2)}"/>`;
      const mk = markerFor(s, p);
      if (mk && p.style !== 'filled') pts.forEach((q) => { out += markerSVG(q[0], q[1], mk); });
    });
    return out;
  }

  /* ----- cartesian (bar / line / area / scatter, combo) ----- */
  function drawCartesian(spec, plots, area, W, H) {
    const B = base(spec);
    const nCat = Math.max(1, spec.cats.length);
    const axes = spec.axes;
    const prim = plots[0];
    const horiz = prim.kind === 'bar' && prim.dir === 'bar';
    const isScatter = prim.kind === 'scatter';
    // axis assignment
    const axOf = (p) => { const as = p.axIds.map((id) => axes[id]).filter(Boolean); return { cat: as.find((a) => a.kind !== 'val') || (isScatter ? as.find((a) => /[bt]/.test(a.pos)) : null), val: as.filter((a) => a.kind === 'val').find((a) => !(isScatter && /[bt]/.test(a.pos) && as.filter((x) => x.kind === 'val').length > 1)) || as.find((a) => a.kind === 'val') }; };
    const primAx = axOf(prim);
    const valIds = [];
    plots.forEach((p) => { const a = axOf(p); p._val = a.val; p._cat = a.cat; if (a.val && !valIds.includes(a.val.id)) valIds.push(a.val.id); });
    const groups = valIds.map((id) => ({ ax: axes[id], plots: plots.filter((p) => p._val && p._val.id === id) }));
    if (!groups.length) groups.push({ ax: {}, plots });
    groups.forEach((g, gi) => { g.secondary = gi > 0; g.side = g.ax && g.ax.pos ? g.ax.pos : gi ? (horiz ? 't' : 'r') : horiz ? 'b' : 'l'; if (gi > 0 && g.ax.crosses === 'max') g.side = horiz ? 't' : 'r'; if (gi > 0 && g.side === (horiz ? 'b' : 'l')) g.side = horiz ? 't' : 'r'; });
    const catAx = primAx.cat || {};
    // data ranges
    groups.forEach((g) => {
      let mn = Infinity, mx = -Infinity, percent = false;
      g.plots.forEach((p) => {
        const stacked = /stacked/i.test(p.grouping || '') && p.kind !== 'scatter';
        if (/percentStacked/i.test(p.grouping || '')) percent = true;
        if (p.kind === 'scatter') { p.series.forEach((s) => s.values.forEach((v) => { if (v != null) { mn = Math.min(mn, v); mx = Math.max(mx, v); } })); return; }
        if (stacked) {
          for (let i = 0; i < nCat; i++) {
            let pos = 0, neg = 0;
            p.series.forEach((s) => { const v = s.values[i]; if (v == null) return; if (v >= 0) pos += v; else neg += v; });
            if (/percent/i.test(p.grouping)) { const t = pos - neg || 1; pos /= t; neg /= t; }
            mx = Math.max(mx, pos); mn = Math.min(mn, neg);
          }
        } else p.series.forEach((s) => s.values.forEach((v) => { if (v != null) { mn = Math.min(mn, v); mx = Math.max(mx, v); } }));
      });
      if (!isFinite(mn)) { mn = 0; mx = 1; }
      g.dmin = mn; g.dmax = mx; g.percent = percent;
    });
    // scatter x range
    let xr = null;
    if (isScatter) {
      let mn = Infinity, mx = -Infinity;
      prim.series.forEach((s) => (s.xs || []).forEach((v) => { if (v != null && isFinite(v)) { mn = Math.min(mn, v); mx = Math.max(mx, v); } }));
      xr = { dmin: isFinite(mn) ? mn : 0, dmax: isFinite(mx) ? mx : 1, ax: catAx };
    }
    const catText = catAx.text || B;
    const catLabels = spec.cats.map((c) => String(c == null ? '' : c));
    // layout plot rect
    const manual = plotRectFrom(spec, area, W, H);
    const px = (st) => (st.size || 10) * PX;
    const gap = 5;
    const showCatLbl = !catAx.del && catAx.lblPos !== 'none';
    const estScale = (g, len) => scaleFor(g.dmin, g.dmax, g.ax, Math.max(2, Math.min(10, Math.floor(len / (px(g.ax.text || B) * (horiz ? 4 : 2.2))))), g.percent);
    const valLabelW = (g, len) => { if (!g.ax || g.ax.del || g.ax.lblPos === 'none') return 0; const sc = estScale(g, len); const f = axFmt(g.ax, sc, g.plots[0].series[0], g.percent); return Math.max(...ticksOf(sc).map((t) => tw(f(t), g.ax.text || B))); };
    let rect;
    let catRot = 0, catLines = catLabels.map((l) => [l]);
    const fitCats = (len) => {
      // returns {rot, lines, size}
      const band = len / nCat;
      const maxW = Math.max(0, ...catLabels.map((l) => tw(l, catText)));
      if (horiz || isScatter) return { rot: 0, lines: catLabels.map((l) => [l]), h: px(catText), w: maxW };
      if (catText.rot) return { rot: catText.rot, lines: catLabels.map((l) => [l]), h: Math.abs(Math.sin((catText.rot * Math.PI) / 180)) * maxW + px(catText), w: maxW };
      if (maxW <= band * 0.98) return { rot: 0, lines: catLabels.map((l) => [l]), h: px(catText) * 1.2, w: maxW };
      const wrapped = catLabels.map((l) => wrapWords(l, band * 0.98, catText));
      if (wrapped.every((ls) => ls.length <= 3 && ls.every((x) => tw(x, catText) <= band * 1.02))) return { rot: 0, lines: wrapped, h: px(catText) * 1.15 * Math.max(...wrapped.map((x) => x.length)) + px(catText) * 0.1, w: maxW };
      return { rot: -45, lines: catLabels.map((l) => [l]), h: maxW * 0.72 + px(catText) * 0.8, w: maxW };
    };
    const g0 = groups[0], g1 = groups[1];
    const titleSpace = (ax) => (ax && ax.title && !ax.del ? px(ax.title) * 1.6 : 0);
    if (manual && manual.inner) rect = { x: manual.x, y: manual.y, w: manual.w, h: manual.h };
    else {
      const outer = manual || area;
      let l = 0, r = 0, t = 0, b = 0;
      for (let pass = 0; pass < 2; pass++) {
        const wNow = outer.w - l - r, hNow = outer.h - t - b;
        l = r = t = b = 0;
        if (horiz) {
          const cw = showCatLbl ? Math.max(0, ...catLabels.map((x) => tw(x, catText))) + gap * 1.5 : 0;
          if (catAx.pos === 'r') r += cw; else l += cw;
          const vh = g0.ax && !g0.ax.del ? px(g0.ax.text || B) * 1.3 + gap : 0;
          b += vh + titleSpace(g0.ax); l += titleSpace(catAx);
          if (g1 && !g1.ax.del) t += px(g1.ax.text || B) * 1.3 + gap;
        } else {
          const vw = valLabelW(g0, hNow) + (g0.ax && !g0.ax.del ? gap * 1.5 : 0);
          if (g0.side === 'r') r += vw; else l += vw;
          l += titleSpace(g0.ax);
          if (g1) { r += valLabelW(g1, hNow) + (g1.ax && !g1.ax.del ? gap * 1.5 : 0) + titleSpace(g1.ax); }
          if (isScatter) { b += showCatLbl ? px(catText) * 1.3 + gap : 0; }
          else if (showCatLbl) { const fc = fitCats(wNow); catRot = fc.rot; catLines = fc.lines; b += fc.h + gap; }
          b += titleSpace(catAx);
        }
        if (!r) r = Math.min(outer.w * 0.03, 10);
        if (!t) t = Math.min(outer.h * 0.03, px(B) * 0.6);
      }
      rect = { x: outer.x + l, y: outer.y + t, w: Math.max(10, outer.w - l - r), h: Math.max(10, outer.h - t - b) };
    }
    if (!horiz && !isScatter && showCatLbl && manual && manual.inner) { const fc = fitCats(rect.w); catRot = fc.rot; catLines = fc.lines; }
    // final scales
    const valLen = horiz ? rect.w : rect.h;
    groups.forEach((g) => { g.sc = estScale(g, valLen); g.fmt = axFmt(g.ax, g.sc, g.plots[0].series[0], g.percent); });
    if (xr) { xr.sc = scaleFor(xr.dmin, xr.dmax, Object.assign({}, xr.ax, xr.ax && xr.ax.min == null && xr.dmin > 0 ? { min: null } : {}), Math.max(2, Math.min(10, Math.floor(rect.w / (px(catText) * 4)))), false); xr.fmt = axFmt(xr.ax, xr.sc, { fmt: null }, false); }
    const vpos = (g, v) => { const sc = g.sc; let f = (v - sc.lo) / (sc.hi - sc.lo); if (g.ax && g.ax.reverse) f = 1 - f; return horiz ? rect.x + f * rect.w : rect.y + rect.h - f * rect.h; };
    const clampV = (g, v) => Math.max(g.sc.lo, Math.min(g.sc.hi, v));
    const btw = (groups[0].ax && groups[0].ax.between) || null;
    const between = btw ? btw === 'between' : !(prim.kind === 'area' || isScatter);
    const catRev = !!catAx.reverse;
    const cpos = (i) => {
      // centre of category i along the category direction
      let f;
      if (between) f = (i + 0.5) / nCat; else f = nCat > 1 ? i / (nCat - 1) : 0.5;
      if (horiz) { if (!catRev) f = 1 - f; return rect.y + f * rect.h; }
      if (catRev) f = 1 - f;
      return rect.x + f * rect.w;
    };
    const band = (horiz ? rect.h : rect.w) / nCat;
    const xpos = (v) => { const sc = xr.sc; let f = (v - sc.lo) / (sc.hi - sc.lo); if (xr.ax && xr.ax.reverse) f = 1 - f; return rect.x + f * rect.w; };
    let out = '';
    if (spec.plotBg || spec.plotBorder) out += `<rect x="${r2(rect.x)}" y="${r2(rect.y)}" width="${r2(rect.w)}" height="${r2(rect.h)}" fill="${spec.plotBg || 'none'}" stroke="${(spec.plotBorder && spec.plotBorder.color) || 'none'}" stroke-width="${r2((spec.plotBorder && spec.plotBorder.w) || 0)}"/>`;
    // gridlines (value axis)
    const gv = groups[0];
    const vgrid = gv.ax && gv.ax.grid;
    if (gv.ax && gv.ax.gridMinor) {
      const ms = gv.ax.minor || gv.sc.step / 5; const n = Math.round((gv.sc.hi - gv.sc.lo) / ms);
      if (n < 200) for (let k = 0; k <= n; k++) { const p = vpos(gv, gv.sc.lo + k * ms); out += horiz ? `<line x1="${r2(p)}" y1="${r2(rect.y)}" x2="${r2(p)}" y2="${r2(rect.y + rect.h)}" stroke="${gv.ax.gridMinor.color}" stroke-width="${r2(gv.ax.gridMinor.w || 0.75)}"/>` : `<line x1="${r2(rect.x)}" y1="${r2(p)}" x2="${r2(rect.x + rect.w)}" y2="${r2(p)}" stroke="${gv.ax.gridMinor.color}" stroke-width="${r2(gv.ax.gridMinor.w || 0.75)}"/>`; }
    }
    if (vgrid) ticksOf(gv.sc).forEach((t) => { const p = vpos(gv, t); out += horiz ? `<line x1="${r2(p)}" y1="${r2(rect.y)}" x2="${r2(p)}" y2="${r2(rect.y + rect.h)}" stroke="${vgrid.color}" stroke-width="${r2(vgrid.w || 1)}"${dashAttr(vgrid)}/>` : `<line x1="${r2(rect.x)}" y1="${r2(p)}" x2="${r2(rect.x + rect.w)}" y2="${r2(p)}" stroke="${vgrid.color}" stroke-width="${r2(vgrid.w || 1)}"${dashAttr(vgrid)}/>`; });
    if (catAx.grid) {
      if (isScatter) ticksOf(xr.sc).forEach((t) => { const p = xpos(t); out += `<line x1="${r2(p)}" y1="${r2(rect.y)}" x2="${r2(p)}" y2="${r2(rect.y + rect.h)}" stroke="${catAx.grid.color}" stroke-width="${r2(catAx.grid.w || 1)}"/>`; });
      else for (let i = 0; i <= nCat; i++) { const f = i / nCat; if (horiz) { const y = rect.y + f * rect.h; out += `<line x1="${r2(rect.x)}" y1="${r2(y)}" x2="${r2(rect.x + rect.w)}" y2="${r2(y)}" stroke="${catAx.grid.color}" stroke-width="${r2(catAx.grid.w || 1)}"/>`; } else { const x = rect.x + f * rect.w; out += `<line x1="${r2(x)}" y1="${r2(rect.y)}" x2="${r2(x)}" y2="${r2(rect.y + rect.h)}" stroke="${catAx.grid.color}" stroke-width="${r2(catAx.grid.w || 1)}"/>`; } }
    }
    const labels = [];
    // ---- series ----
    const lblColor = (lb) => (lb.text && lb.text.color) || '#404040';
    // areas first, then bars, then lines/scatter (Office draws in this order)
    const order = { area: 0, bar: 1, line: 2, scatter: 3 };
    const sorted = plots.slice().sort((a, b) => (order[a.kind] || 0) - (order[b.kind] || 0));
    sorted.forEach((p) => {
      const g = groups.find((x) => x.plots.includes(p)) || groups[0];
      const base0 = vpos(g, clampV(g, 0));
      const stacked = /stacked/i.test(p.grouping || ''), percent = /percent/i.test(p.grouping || '');
      const totals = [];
      if (percent) for (let i = 0; i < nCat; i++) { let t = 0; p.series.forEach((s) => { const v = s.values[i]; if (v != null) t += Math.abs(v); }); totals[i] = t || 1; }
      const val = (s, i) => { const v = s.values[i]; if (v == null) return null; return percent ? v / totals[i] : v; };
      if (p.kind === 'bar') {
        const n = p.series.length;
        const o = stacked ? 1 : Math.max(-1, Math.min(1, (p.overlap || 0) / 100));
        const gw = Math.max(0, (p.gap == null ? 150 : p.gap) / 100);
        const slots = stacked ? 1 : n - (n - 1) * o;
        const bw = band / (slots + gw);
        const posAcc = new Array(nCat).fill(0), negAcc = new Array(nCat).fill(0);
        p.series.forEach((s, si) => {
          for (let i = 0; i < nCat; i++) {
            const v = val(s, i);
            if (v == null) continue;
            let a0 = 0, a1 = v;
            if (stacked) { if (v >= 0) { a0 = posAcc[i]; a1 = posAcc[i] += v; } else { a0 = negAcc[i]; a1 = negAcc[i] += v; } }
            const p0 = vpos(g, clampV(g, a0)), p1 = vpos(g, clampV(g, a1));
            const c = cpos(i);
            const off = -band / 2 + (gw * bw) / 2 + (stacked ? 0 : si * bw * (1 - o));
            const pt = (s.pts || {})[i] || {};
            const col = pt.fill !== undefined ? pt.fill : p.vary && n === 1 ? autoColor(i, spec.acc) : s.fill !== undefined ? s.fill : s.auto;
            const ln = pt.line !== undefined ? pt.line : s.line;
            const st = ln && ln.color ? ` stroke="${ln.color}" stroke-width="${r2(Math.max(0.5, ln.w || 0.75))}"` : '';
            const fo = s.fillA != null ? ` fill-opacity="${s.fillA}"` : '';
            let x, y, w, hh;
            if (horiz) { y = c - off - bw; hh = bw; x = Math.min(p0, p1); w = Math.abs(p1 - p0); }
            else { x = c + off; w = bw; y = Math.min(p0, p1); hh = Math.abs(p1 - p0); }
            if (col !== null || st) out += `<rect x="${r2(x)}" y="${r2(y)}" width="${r2(Math.max(0, w))}" height="${r2(Math.max(0, hh))}" fill="${col == null ? 'none' : col}"${fo}${st}/>`;
            const lb = s.labels;
            if (lb && !(lb.del && lb.del[i])) {
              const t = labelText(lb, s, i, s.values[i], spec.cats[i] || '', percent ? v : null);
              if (t) {
                const L = labelAt(lb, i);
                const pos = L.pos || (stacked ? 'ctr' : 'outEnd');
                const lpx = L.text.size * PX;
                const neg = a1 < a0;
                let lx, ly, anchor = 'middle', inside = pos !== 'outEnd';
                if (horiz) {
                  ly = y + hh / 2 + lpx * 0.35;
                  const far = Math.max(p0, p1), near = Math.min(p0, p1);
                  if (pos === 'ctr') lx = (p0 + p1) / 2;
                  else if (pos === 'inEnd') { lx = neg ? near + 3 : far - 3; anchor = neg ? 'start' : 'end'; }
                  else if (pos === 'inBase') { lx = neg ? far - 3 : near + 3; anchor = neg ? 'end' : 'start'; }
                  else { lx = neg ? near - 3 : far + 3; anchor = neg ? 'end' : 'start'; }
                } else {
                  lx = x + w / 2;
                  if (pos === 'ctr') ly = (p0 + p1) / 2 + lpx * 0.35;
                  else if (pos === 'inEnd') ly = neg ? Math.max(p0, p1) - 4 : Math.min(p0, p1) + lpx + 2;
                  else if (pos === 'inBase') ly = neg ? Math.min(p0, p1) + lpx + 2 : Math.max(p0, p1) - 4;
                  else ly = neg ? Math.max(p0, p1) + lpx + 2 : Math.min(p0, p1) - 4;
                }
                labels.push(txt(lx, ly, t, L.text, { anchor, color: lblColor(L) }));
              }
            }
          }
        });
      } else if (p.kind === 'line' || p.kind === 'area') {
        const acc = new Array(nCat).fill(0);
        const layers = [];
        p.series.forEach((s) => {
          const pts = [];
          for (let i = 0; i < nCat; i++) {
            let v = val(s, i);
            if (v == null) { if (spec.blanks === 'zero' || p.kind === 'area') v = 0; else { pts.push(null); continue; } }
            const lo = stacked ? acc[i] : 0;
            const hi = stacked ? (acc[i] += v) : v;
            const pp = vpos(g, clampV(g, hi)), pl = vpos(g, clampV(g, lo));
            const c = cpos(i);
            pts.push(horiz ? { x: pp, y: c, bx: pl, by: c, v: s.values[i], i } : { x: c, y: pp, bx: c, by: pl, v: s.values[i], i });
          }
          layers.push({ s, pts });
        });
        if (p.kind === 'area') {
          layers.forEach(({ s, pts }) => {
            const ok = pts.filter(Boolean);
            if (!ok.length) return;
            const top = ok.map((q, k) => (k ? 'L' : 'M') + r2(q.x) + ' ' + r2(q.y)).join('');
            const bottom = ok.slice().reverse().map((q) => 'L' + r2(q.bx) + ' ' + r2(stacked ? q.by : base0)).join('');
            const col = s.fill !== undefined ? s.fill : s.auto;
            const ln = s.line;
            out += `<path d="${top}${bottom}Z" fill="${col == null ? 'none' : col}"${s.fillA != null ? ` fill-opacity="${s.fillA}"` : ''}${ln && ln.color ? ` stroke="${ln.color}" stroke-width="${r2(ln.w || 1)}"` : ''}/>`;
          });
        } else {
          layers.forEach(({ s, pts }) => {
            const ln = s.line;
            const col = lineColor(s);
            const w = ln && ln.w ? ln.w : 2.25 * PX;
            if (ln !== null) {
              let segs = [], cur = [];
              pts.forEach((q) => { if (!q) { if (spec.blanks !== 'span') { if (cur.length) segs.push(cur); cur = []; } return; } cur.push([q.x, q.y]); });
              if (cur.length) segs.push(cur);
              segs.forEach((sg) => { if (sg.length < 2) return; const d = s.smooth ? smoothPath(sg) : sg.map((q, k) => (k ? 'L' : 'M') + r2(q[0]) + ' ' + r2(q[1])).join(''); out += `<path d="${d}" fill="none" stroke="${col}" stroke-width="${r2(w)}" stroke-linejoin="round" stroke-linecap="round"${dashAttr(ln)}/>`; });
            }
            pts.forEach((q) => { if (!q) return; const mk = markerFor(s, p, q.i); if (mk) out += markerSVG(q.x, q.y, mk); });
          });
        }
        layers.forEach(({ s, pts }) => {
          const lb = s.labels; if (!lb) return;
          pts.forEach((q) => {
            if (!q || (lb.del && lb.del[q.i])) return;
            const t = labelText(lb, s, q.i, q.v, spec.cats[q.i] || '', percent ? val(s, q.i) : null);
            if (!t) return;
            const L = labelAt(lb, q.i);
            const lpx = L.text.size * PX;
            const pos = L.pos || (p.kind === 'area' ? 'ctr' : 'r');
            let lx = q.x, ly = q.y + lpx * 0.35, anchor = 'middle';
            if (p.kind === 'area') { ly = (q.y + (stacked ? q.by : base0)) / 2 + lpx * 0.35; }
            else if (pos === 't') ly = q.y - lpx * 0.6;
            else if (pos === 'b') ly = q.y + lpx * 1.2;
            else if (pos === 'l') { lx = q.x - lpx * 0.5; anchor = 'end'; }
            else if (pos === 'ctr') { /* centre */ }
            else { lx = q.x + lpx * 0.5; anchor = 'start'; }
            labels.push(txt(lx, ly, t, L.text, { anchor, color: lblColor(L) }));
          });
        });
      } else if (p.kind === 'scatter') {
        p.series.forEach((s) => {
          const pts = s.values.map((v, i) => (v == null || s.xs[i] == null ? null : { x: xpos(s.xs[i]), y: vpos(g, clampV(g, v)), v, i }));
          const ln = s.line;
          const col = lineColor(s);
          const drawLine = ln !== null && !(p.style === 'marker') && !(ln === undefined && /^(lineMarker)$/.test(p.style) && false);
          if (drawLine) {
            const ok = pts.filter(Boolean).map((q) => [q.x, q.y]);
            if (ok.length > 1) { const d = s.smooth || /smooth/i.test(p.style) ? smoothPath(ok) : ok.map((q, k) => (k ? 'L' : 'M') + r2(q[0]) + ' ' + r2(q[1])).join(''); out += `<path d="${d}" fill="none" stroke="${col}" stroke-width="${r2((ln && ln.w) || 2.25 * PX)}" stroke-linejoin="round"${dashAttr(ln)}/>`; }
          }
          pts.forEach((q) => { if (!q) return; const mk = markerFor(s, p, q.i); if (mk) out += markerSVG(q.x, q.y, mk); });
          const lb = s.labels;
          if (lb) pts.forEach((q) => { if (!q) return; const t = labelText(lb, s, q.i, q.v, s.xLabels ? s.xLabels[q.i] : fmtNum(s.xs[q.i], null), null); if (t) labels.push(txt(q.x + 4, q.y - 4, t, lb.text, { anchor: 'start', color: lblColor(lb, null, false) })); });
        });
      }
    });
    // ---- axes ----
    // category axis line + labels
    const catLine = catAx.line;
    const crossVal = (g) => { if (g.ax && g.ax.crossesAt != null) return clampV(g, g.ax.crossesAt); return clampV(g, 0); };
    const catAxisPos = (() => { const cg = groups[0]; if (catAx.crosses === 'max') return horiz ? rect.x + rect.w : rect.y; const vc = cg.ax && cg.ax.crosses; if (vc === 'max') return horiz ? rect.x + rect.w : rect.y; return vpos(cg, crossVal(cg)); })();
    if (!catAx.del || catLine) {
      if (catLine && !catAx.del) {
        if (isScatter) { const y = vpos(groups[0], crossVal(groups[0])); out += `<line x1="${r2(rect.x)}" y1="${r2(y)}" x2="${r2(rect.x + rect.w)}" y2="${r2(y)}" stroke="${catLine.color}" stroke-width="${r2(catLine.w || 1)}"/>`; }
        else if (horiz) out += `<line x1="${r2(catAxisPos)}" y1="${r2(rect.y)}" x2="${r2(catAxisPos)}" y2="${r2(rect.y + rect.h)}" stroke="${catLine.color}" stroke-width="${r2(catLine.w || 1)}"/>`;
        else out += `<line x1="${r2(rect.x)}" y1="${r2(catAxisPos)}" x2="${r2(rect.x + rect.w)}" y2="${r2(catAxisPos)}" stroke="${catLine.color}" stroke-width="${r2(catLine.w || 1)}"/>`;
        if (!isScatter && (catAx.tick === 'out' || catAx.tick === 'cross')) {
          for (let i = 0; i <= nCat; i++) { const f = between ? i / nCat : nCat > 1 ? Math.min(1, i / (nCat - 1)) : 0; if (!between && i === nCat) break; if (horiz) { const y = rect.y + f * rect.h; out += `<line x1="${r2(catAxisPos - 4)}" y1="${r2(y)}" x2="${r2(catAxisPos)}" y2="${r2(y)}" stroke="${catLine.color}"/>`; } else { const x = rect.x + f * rect.w; out += `<line x1="${r2(x)}" y1="${r2(catAxisPos)}" x2="${r2(x)}" y2="${r2(catAxisPos + 4)}" stroke="${catLine.color}"/>`; } }
        }
      }
    }
    if (showCatLbl) {
      const cpx = px(catText);
      if (isScatter) {
        const yb = (catAx.lblPos === 'low' || true) ? rect.y + rect.h : catAxisPos;
        ticksOf(xr.sc).forEach((t) => { out += txt(xpos(t), yb + gap + cpx * 0.85, xr.fmt(t), catText); });
        if (xr.ax && xr.ax.grid === undefined) { /* no grid */ }
      } else if (horiz) {
        const xl = catAx.lblPos === 'high' ? rect.x + rect.w + gap : catAx.lblPos === 'low' ? rect.x - gap : (groups[0].sc.lo < 0 ? rect.x : catAxisPos) - gap;
        const step = catAx.skip || Math.max(1, Math.ceil((cpx * 1.15) / Math.max(1, band)));
        catLabels.forEach((l, i) => { if (i % step) return; out += txt(xl, cpos(i) + cpx * 0.35, l, catText, { anchor: 'end' }); });
      } else {
        const yl = (catAx.lblPos === 'low' || groups[0].sc.lo < 0 ? rect.y + rect.h : catAx.lblPos === 'high' ? rect.y : catAxisPos) + gap;
        const step = catAx.skip || (catRot ? Math.max(1, Math.ceil((cpx * 1.2) / Math.max(1, band))) : 1);
        catLabels.forEach((l, i) => {
          if (i % step) return;
          const x = cpos(i);
          if (catRot) out += txt(x + cpx * 0.3, yl + cpx * 0.5, l, catText, { anchor: catRot < 0 ? 'end' : 'start', rot: catRot });
          else { const ls = catLines[i] || [l]; out += txt(x, yl + cpx * 0.85, ls.join('\n'), catText); }
        });
      }
    }
    // value axes
    groups.forEach((g, gi) => {
      const ax = g.ax || {};
      const st = ax.text || B;
      const vpx = px(st);
      const side = g.side;
      const linePos = horiz ? (side === 't' ? rect.y : rect.y + rect.h) : (side === 'r' ? rect.x + rect.w : rect.x);
      if (ax.line && !ax.del) {
        if (horiz) out += `<line x1="${r2(rect.x)}" y1="${r2(linePos)}" x2="${r2(rect.x + rect.w)}" y2="${r2(linePos)}" stroke="${ax.line.color}" stroke-width="${r2(ax.line.w || 1)}"/>`;
        else out += `<line x1="${r2(linePos)}" y1="${r2(rect.y)}" x2="${r2(linePos)}" y2="${r2(rect.y + rect.h)}" stroke="${ax.line.color}" stroke-width="${r2(ax.line.w || 1)}"/>`;
        if (ax.tick === 'out' || ax.tick === 'cross') ticksOf(g.sc).forEach((t) => { const p = vpos(g, t); out += horiz ? `<line x1="${r2(p)}" y1="${r2(linePos)}" x2="${r2(p)}" y2="${r2(linePos + (side === 't' ? -4 : 4))}" stroke="${ax.line.color}"/>` : `<line x1="${r2(linePos)}" y1="${r2(p)}" x2="${r2(linePos + (side === 'r' ? 4 : -4))}" y2="${r2(p)}" stroke="${ax.line.color}"/>`; });
      }
      if (ax.del || ax.lblPos === 'none') return;
      ticksOf(g.sc).forEach((t) => {
        const p = vpos(g, t);
        const s = g.fmt(t);
        if (horiz) out += txt(p, side === 't' ? rect.y - gap : rect.y + rect.h + gap + vpx * 0.85, s, st);
        else out += txt(side === 'r' ? rect.x + rect.w + gap : rect.x - gap, p + vpx * 0.35, s, st, { anchor: side === 'r' ? 'start' : 'end' });
      });
      if (ax.title) {
        const tp = px(ax.title);
        if (horiz) out += txt(rect.x + rect.w / 2, side === 't' ? rect.y - gap - vpx * 1.3 - tp * 0.3 : rect.y + rect.h + gap + vpx * 1.3 + tp, ax.title.text, ax.title);
        else { const w = valLabelW(g, rect.h) + gap * 1.5; const x = side === 'r' ? rect.x + rect.w + w + tp : rect.x - w - tp * 0.6; out += txt(x, rect.y + rect.h / 2, ax.title.text, ax.title, { rot: side === 'r' ? 90 : -90 }); }
      }
    });
    if (catAx.title && !catAx.del) {
      const tp = px(catAx.title);
      if (horiz) out += txt(rect.x - (Math.max(0, ...catLabels.map((x) => tw(x, catText))) + gap * 2) - tp * 0.4, rect.y + rect.h / 2, catAx.title.text, catAx.title, { rot: -90 });
      else out += txt(rect.x + rect.w / 2, Math.min(H - 2, rect.y + rect.h + gap + (showCatLbl ? (catRot ? Math.max(0, ...catLabels.map((x) => tw(x, catText))) * 0.72 + px(catText) : px(catText) * 1.2 * Math.max(1, ...catLines.map((x) => x.length))) : 0) + tp * 1.1), catAx.title.text, catAx.title);
    }
    return out + labels.join('');
  }
  function wrapWords(s, maxW, st) {
    const words = String(s).split(/\s+/).filter(Boolean);
    if (words.length < 2) return [s];
    const lines = []; let cur = '';
    words.forEach((w) => { const t = cur ? cur + ' ' + w : w; if (cur && tw(t, st) > maxW) { lines.push(cur); cur = w; } else cur = t; });
    if (cur) lines.push(cur);
    return lines;
  }

  /* ---------- PNG (for fallbacks, e.g. export of unsupported kinds) ---------- */
  function toPng(spec, w, h, scale) {
    scale = scale || 2;
    return new Promise((resolve, reject) => {
      const s = svg(spec, w, h);
      const img = new Image();
      img.onload = () => {
        const c = document.createElement('canvas');
        c.width = Math.max(1, Math.round(w * scale)); c.height = Math.max(1, Math.round(h * scale));
        const g = c.getContext('2d');
        g.drawImage(img, 0, 0, c.width, c.height);
        c.toBlob((b) => (b ? b.arrayBuffer().then((ab) => resolve(new Uint8Array(ab))) : reject(new Error('png'))), 'image/png');
      };
      img.onerror = () => reject(new Error('svg'));
      img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(s);
    });
  }

  // colours as drawn, for export: one per series, or one per point for pie/doughnut and vary-colour single series
  function colorsFor(spec, p) {
    const s0 = p.series[0];
    if (p.kind === 'pie' || p.kind === 'doughnut' || (p.vary && p.series.length === 1 && p.kind === 'bar')) return spec.cats.map((_, i) => pointColor(p, s0, i, spec) || autoColor(i, spec.acc));
    return p.series.map((s) => (p.kind === 'line' || p.kind === 'scatter' || (p.kind === 'radar' && p.style !== 'filled') ? lineColor(s) : seriesColor(s, p)) || s.auto);
  }
  OL.chartx = { parse, svg, canDraw, toPng, fmtNum, autoColor, colorsFor, DRAWABLE };
})();
