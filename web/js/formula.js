/* 오피스 라이트 — 수식 엔진 (파서 + 평가기, 함수는 formulajs 사용) */
(function () {
  'use strict';
  const OL = window.OL;
  const MAXR = 1048576, MAXC = 16384;

  class FErr { constructor(code) { this.code = code; } toString() { return this.code; } }
  class RangeRef { constructor(sheet, r1, c1, r2, c2) { this.sheet = sheet; this.r1 = r1; this.c1 = c1; this.r2 = r2; this.c2 = c2; } get single() { return this.r1 === this.r2 && this.c1 === this.c2; } }
  const ERR = { div0: () => new FErr('#DIV/0!'), value: () => new FErr('#VALUE!'), ref: () => new FErr('#REF!'), name: () => new FErr('#NAME?'), na: () => new FErr('#N/A'), num: () => new FErr('#NUM!') };
  const isErr = (v) => v instanceof FErr;

  /* ---------- addresses ---------- */
  function colName(c) { let s = ''; c += 1; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
  function colIndex(name) { let n = 0; for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
  function addr(r, c, absR, absC) { return (absC ? '$' : '') + colName(c) + (absR ? '$' : '') + (r + 1); }
  function parseAddr(a) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a.trim());
    if (!m) return null;
    return { r: parseInt(m[2], 10) - 1, c: colIndex(m[1]) };
  }
  function parseRangeAddr(a) {
    const [x, y] = a.split(':');
    const p = parseAddr(x), q = y ? parseAddr(y) : p;
    if (!p || !q) return null;
    return { r1: Math.min(p.r, q.r), c1: Math.min(p.c, q.c), r2: Math.max(p.r, q.r), c2: Math.max(p.c, q.c) };
  }
  function rangeAddr(r1, c1, r2, c2) { return r1 === r2 && c1 === c2 ? addr(r1, c1) : addr(r1, c1) + ':' + addr(r2, c2); }
  function quoteSheet(n) { return /^[A-Za-z_\u0080-￿][\w.\u0080-￿]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) ? n : "'" + n.replace(/'/g, "''") + "'"; }

  /* ---------- tokenizer ---------- */
  const SHEET = "(?:'((?:[^']|'')+)'|([A-Za-z_\\u0080-\\uFFFF][\\w.\\u0080-\\uFFFF]*))!";
  const CELL = '(\\$?)([A-Za-z]{1,3})(\\$?)(\\d+)';
  const reRef = new RegExp('^(?:' + SHEET + ')?' + CELL + '(?::' + CELL + ')?(?![\\w(])');
  const reCols = new RegExp('^(?:' + SHEET + ')?(\\$?)([A-Za-z]{1,3}):(\\$?)([A-Za-z]{1,3})(?![\\w(])');
  const reRows = new RegExp('^(?:' + SHEET + ')?(\\$?)(\\d+):(\\$?)(\\d+)(?![\\w(])');
  function tokenize(src) {
    const toks = [];
    let i = 0;
    const s = src;
    while (i < s.length) {
      const ch = s[i];
      if (ch === ' ' || ch === '\n' || ch === '\t' || ch === '\r') { i++; continue; }
      const rest = s.slice(i);
      let m;
      if (ch === '"') {
        let j = i + 1, v = '';
        while (j < s.length) { if (s[j] === '"') { if (s[j + 1] === '"') { v += '"'; j += 2; continue; } break; } v += s[j++]; }
        toks.push({ t: 'str', v, raw: s.slice(i, j + 1) }); i = j + 1; continue;
      }
      if ((m = /^#(N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|SPILL!|CALC!)/i.exec(rest))) { toks.push({ t: 'err', v: m[0].toUpperCase(), raw: m[0] }); i += m[0].length; continue; }
      // references first (they may start with letters or quotes)
      if ((m = reRef.exec(rest))) {
        const sheet = m[1] != null ? m[1].replace(/''/g, "'") : m[2] != null ? m[2] : null;
        const t = { t: 'ref', raw: m[0], sheet, ac1: !!m[3], c1: colIndex(m[4]), ar1: !!m[5], r1: +m[6] - 1 };
        if (m[8] != null) { t.ac2 = !!m[7]; t.c2 = colIndex(m[8]); t.ar2 = !!m[9]; t.r2 = +m[10] - 1; t.range = true; }
        if (t.c1 < MAXC && (!t.range || t.c2 < MAXC)) { toks.push(t); i += m[0].length; continue; }
      }
      if ((m = reCols.exec(rest))) {
        const sheet = m[1] != null ? m[1].replace(/''/g, "'") : m[2] != null ? m[2] : null;
        toks.push({ t: 'ref', raw: m[0], sheet, range: true, cols: true, ac1: !!m[3], c1: colIndex(m[4]), ac2: !!m[5], c2: colIndex(m[6]), r1: 0, r2: MAXR - 1 }); i += m[0].length; continue;
      }
      if ((m = reRows.exec(rest))) {
        const sheet = m[1] != null ? m[1].replace(/''/g, "'") : m[2] != null ? m[2] : null;
        toks.push({ t: 'ref', raw: m[0], sheet, range: true, rows: true, ar1: !!m[3], r1: +m[4] - 1, ar2: !!m[5], r2: +m[6] - 1, c1: 0, c2: MAXC - 1 }); i += m[0].length; continue;
      }
      if ((m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(rest))) { toks.push({ t: 'num', v: parseFloat(m[0]), raw: m[0] }); i += m[0].length; continue; }
      if ((m = /^(_xlfn\.|_xlws\.)?([A-Za-z_\u0080-￿][\w.\u0080-￿]*)\s*\(/.exec(rest))) { toks.push({ t: 'fn', v: m[2].toUpperCase(), raw: m[0] }); i += m[0].length; continue; }
      if ((m = /^(TRUE|FALSE)(?![\w.(])/i.exec(rest))) { toks.push({ t: 'bool', v: m[1].toUpperCase() === 'TRUE', raw: m[0] }); i += m[0].length; continue; }
      if ((m = /^[A-Za-z_\u0080-￿][\w.\u0080-￿]*/.exec(rest))) { toks.push({ t: 'name', v: m[0], raw: m[0] }); i += m[0].length; continue; }
      if ((m = /^(<=|>=|<>)/.exec(rest))) { toks.push({ t: 'op', v: m[0], raw: m[0] }); i += 2; continue; }
      if ('+-*/^&=<>%'.includes(ch)) { toks.push({ t: 'op', v: ch, raw: ch }); i++; continue; }
      if (ch === '(' || ch === ')') { toks.push({ t: ch, raw: ch }); i++; continue; }
      if (ch === ',' || ch === ';') { toks.push({ t: ',', raw: ch }); i++; continue; }
      if (ch === '{' || ch === '}') { toks.push({ t: ch, raw: ch }); i++; continue; }
      throw new Error('수식 오류: ' + ch);
    }
    return toks;
  }

  /* ---------- parser ---------- */
  const PREC = { '=': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '<>': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  function parse(src) {
    const toks = tokenize(src);
    let p = 0;
    const peek = () => toks[p];
    const next = () => toks[p++];
    function expr(min) {
      let left = unary();
      for (;;) {
        const t = peek();
        if (!t || t.t !== 'op' || PREC[t.v] == null || PREC[t.v] < min) break;
        next();
        const right = expr(PREC[t.v] + 1);
        left = { k: 'bin', op: t.v, a: left, b: right };
      }
      return left;
    }
    function unary() {
      const t = peek();
      if (t && t.t === 'op' && (t.v === '-' || t.v === '+')) { next(); const a = unary(); return t.v === '-' ? { k: 'neg', a } : a; }
      let a = primary();
      while (peek() && peek().t === 'op' && peek().v === '%') { next(); a = { k: 'pct', a }; }
      // exponent binds after unary-minus in Excel; handled by PREC
      return a;
    }
    function primary() {
      const t = next();
      if (!t) throw new Error('수식이 끝나지 않았습니다');
      switch (t.t) {
        case 'num': return { k: 'v', v: t.v };
        case 'str': return { k: 'v', v: t.v };
        case 'bool': return { k: 'v', v: t.v };
        case 'err': return { k: 'v', v: new FErr(t.v) };
        case 'ref': return { k: 'ref', t };
        case 'name': return { k: 'name', v: t.v };
        case '(': { const e = expr(1); if (!peek() || peek().t !== ')') throw new Error('괄호가 닫히지 않았습니다'); next(); return e; }
        case '{': {
          const rows = [[]];
          for (;;) {
            const x = peek();
            if (!x) throw new Error('배열 상수 오류');
            if (x.t === '}') { next(); break; }
            if (x.t === ',') { next(); if (x.raw === ';') rows.push([]); continue; }
            const v = unary();
            rows[rows.length - 1].push(v.k === 'v' ? v.v : v.k === 'neg' && v.a.k === 'v' ? -v.a.v : 0);
          }
          return { k: 'arr', v: rows };
        }
        case 'fn': {
          const args = [];
          if (peek() && peek().t === ')') { next(); return { k: 'fn', name: t.v, args }; }
          for (;;) {
            if (peek() && (peek().t === ',' || peek().t === ')')) args.push({ k: 'missing' });
            else args.push(expr(1));
            const x = next();
            if (!x) throw new Error('함수 괄호가 닫히지 않았습니다');
            if (x.t === ')') break;
            if (x.t !== ',') throw new Error('함수 인수 오류');
          }
          return { k: 'fn', name: t.v, args };
        }
        default: throw new Error('수식 오류');
      }
    }
    const ast = expr(1);
    if (p < toks.length) throw new Error('수식을 해석할 수 없습니다');
    return ast;
  }

  /* ---------- value helpers ---------- */
  const EPOCH = Date.UTC(1899, 11, 30);
  function dateToSerial(d) { return (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) - EPOCH) / 86400000; }
  function serialToDate(n) { const ms = EPOCH + Math.round(n * 86400000); const u = new Date(ms); return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes(), u.getUTCSeconds()); }
  function toNum(v) {
    if (isErr(v)) return v;
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (v instanceof Date) return dateToSerial(v);
    const s = String(v).trim().replace(/,/g, '');
    if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?%?$/.test(s)) return s.endsWith('%') ? parseFloat(s) / 100 : parseFloat(s);
    const d = parseDateText(s);
    if (d != null) return d;
    return ERR.value();
  }
  function parseDateText(s) {
    let m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})\.?$/.exec(s);
    if (m) return dateToSerial(new Date(+m[1], +m[2] - 1, +m[3]));
    m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(s);
    if (m) return (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400;
    return null;
  }
  function numText(n) {
    if (!isFinite(n)) return '#NUM!';
    if (Number.isInteger(n)) return String(n);
    let s = n.toPrecision(15);
    if (s.includes('e')) return String(parseFloat(s));
    return s.replace(/\.?0+$/, '');
  }
  function toStr(v) {
    if (isErr(v)) return v;
    if (v == null) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') return numText(v);
    return String(v);
  }
  function toBool(v) {
    if (isErr(v)) return v;
    if (typeof v === 'boolean') return v;
    if (v == null || v === '') return false;
    if (typeof v === 'number') return v !== 0;
    const s = String(v).toUpperCase();
    if (s === 'TRUE') return true;
    if (s === 'FALSE') return false;
    return ERR.value();
  }
  function cmp(a, b) {
    const rank = (v) => (v == null ? -1 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : typeof v === 'boolean' ? 2 : 3);
    if (a == null && typeof b === 'string') a = '';
    if (b == null && typeof a === 'string') b = '';
    if (a == null && typeof b === 'number') a = 0;
    if (b == null && typeof a === 'number') b = 0;
    if (a == null && typeof b === 'boolean') a = false;
    if (b == null && typeof a === 'boolean') b = false;
    if (a == null && b == null) return 0;
    const ra = rank(a), rb = rank(b);
    if (ra !== rb) return ra - rb;
    if (typeof a === 'string') { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
    if (typeof a === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0);
    return a < b ? -1 : a > b ? 1 : 0;
  }

  /* ---------- evaluator ---------- */
  function Evaluator(ctx) { this.ctx = ctx; }
  Evaluator.prototype.refOf = function (t) {
    const sheet = t.sheet || this.ctx.sheet;
    if (!this.ctx.hasSheet(sheet)) return ERR.ref();
    if (!t.range) return new RangeRef(sheet, t.r1, t.c1, t.r1, t.c1);
    let r1 = Math.min(t.r1, t.r2), r2 = Math.max(t.r1, t.r2), c1 = Math.min(t.c1, t.c2), c2 = Math.max(t.c1, t.c2);
    if (t.cols || t.rows) { const b = this.ctx.bounds(sheet); if (t.cols) r2 = Math.min(r2, b.rows - 1); if (t.rows) c2 = Math.min(c2, b.cols - 1); if (r2 < r1) r2 = r1; if (c2 < c1) c2 = c1; }
    return new RangeRef(sheet, r1, c1, r2, c2);
  };
  Evaluator.prototype.matrix = function (rr) {
    const out = [];
    for (let r = rr.r1; r <= rr.r2; r++) { const row = []; for (let c = rr.c1; c <= rr.c2; c++) row.push(this.ctx.get(rr.sheet, r, c)); out.push(row); }
    return out;
  };
  // evaluate to a value or RangeRef / array
  Evaluator.prototype.ev = function (n) {
    switch (n.k) {
      case 'v': return n.v;
      case 'missing': return null;
      case 'arr': return n.v;
      case 'ref': return this.refOf(n.t);
      case 'name': { const nm = this.ctx.name && this.ctx.name(n.v); if (nm !== undefined) return nm; return ERR.name(); }
      case 'neg': return this.map1(this.ev(n.a), (v) => { const x = toNum(v); return isErr(x) ? x : -x; });
      case 'pct': return this.map1(this.ev(n.a), (v) => { const x = toNum(v); return isErr(x) ? x : x / 100; });
      case 'bin': return this.bin(n.op, this.ev(n.a), this.ev(n.b));
      case 'fn': return this.call(n.name, n.args);
    }
    return ERR.value();
  };
  Evaluator.prototype.scalar = function (v) {
    if (v instanceof RangeRef) {
      if (v.single) return this.ctx.get(v.sheet, v.r1, v.c1);
      // implicit intersection
      const { row, col } = this.ctx;
      if (v.c1 === v.c2 && row >= v.r1 && row <= v.r2) return this.ctx.get(v.sheet, row, v.c1);
      if (v.r1 === v.r2 && col >= v.c1 && col <= v.c2) return this.ctx.get(v.sheet, v.r1, col);
      return this.ctx.get(v.sheet, v.r1, v.c1);
    }
    if (Array.isArray(v)) return v.length ? (Array.isArray(v[0]) ? v[0][0] : v[0]) : null;
    if (v instanceof Date) return dateToSerial(v);
    return v;
  };
  Evaluator.prototype.arr = function (v) {
    if (v instanceof RangeRef) return this.matrix(v);
    if (Array.isArray(v)) return Array.isArray(v[0]) ? v : [v];
    return null;
  };
  Evaluator.prototype.map1 = function (v, f) {
    const a = this.arr(v);
    if (a) return a.map((row) => row.map(f));
    return f(this.scalar(v));
  };
  Evaluator.prototype.bin = function (op, A, B) {
    const aa = this.arr(A), bb = this.arr(B);
    if ((aa && !(A instanceof RangeRef && A.single)) || (bb && !(B instanceof RangeRef && B.single))) {
      const X = aa || [[this.scalar(A)]], Y = bb || [[this.scalar(B)]];
      const R = Math.max(X.length, Y.length), C = Math.max(X[0].length, Y[0].length);
      const out = [];
      for (let r = 0; r < R; r++) {
        const row = [];
        for (let c = 0; c < C; c++) {
          const x = (X[X.length === 1 ? 0 : r] || [])[X[0].length === 1 ? 0 : c];
          const y = (Y[Y.length === 1 ? 0 : r] || [])[Y[0].length === 1 ? 0 : c];
          row.push(x === undefined || y === undefined ? ERR.na() : this.op(op, x, y));
        }
        out.push(row);
      }
      return out;
    }
    return this.op(op, this.scalar(A), this.scalar(B));
  };
  Evaluator.prototype.op = function (op, a, b) {
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    switch (op) {
      case '&': { const x = toStr(a), y = toStr(b); return isErr(x) ? x : isErr(y) ? y : x + y; }
      case '=': return cmp(a, b) === 0;
      case '<>': return cmp(a, b) !== 0;
      case '<': return cmp(a, b) < 0;
      case '>': return cmp(a, b) > 0;
      case '<=': return cmp(a, b) <= 0;
      case '>=': return cmp(a, b) >= 0;
    }
    const x = toNum(a), y = toNum(b);
    if (isErr(x)) return x;
    if (isErr(y)) return y;
    switch (op) {
      case '+': return x + y;
      case '-': return x - y;
      case '*': return x * y;
      case '/': return y === 0 ? ERR.div0() : x / y;
      case '^': { const r = Math.pow(x, y); return isFinite(r) ? r : ERR.num(); }
    }
    return ERR.value();
  };
  Evaluator.prototype.argVal = function (n) { return this.scalar(this.ev(n)); };

  const LAZY = {
    IF(ev, a) {
      const c = toBool(ev.argVal(a[0]));
      if (isErr(c)) return c;
      if (c) return a.length > 1 ? (a[1].k === 'missing' ? 0 : ev.ev(a[1])) : true;
      return a.length > 2 ? (a[2].k === 'missing' ? 0 : ev.ev(a[2])) : false;
    },
    IFERROR(ev, a) { const v = ev.scalar(ev.ev(a[0])); return isErr(v) ? ev.ev(a[1]) : ev.ev(a[0]); },
    IFNA(ev, a) { const v = ev.scalar(ev.ev(a[0])); return isErr(v) && v.code === '#N/A' ? ev.ev(a[1]) : ev.ev(a[0]); },
    IFS(ev, a) { for (let i = 0; i + 1 < a.length; i += 2) { const c = toBool(ev.argVal(a[i])); if (isErr(c)) return c; if (c) return ev.ev(a[i + 1]); } return ERR.na(); },
    SWITCH(ev, a) {
      const v = ev.argVal(a[0]);
      let i = 1;
      for (; i + 1 < a.length; i += 2) if (cmp(v, ev.argVal(a[i])) === 0) return ev.ev(a[i + 1]);
      return i < a.length ? ev.ev(a[i]) : ERR.na();
    },
    CHOOSE(ev, a) { const i = Math.floor(toNum(ev.argVal(a[0]))); if (isErr(i)) return i; if (i < 1 || i >= a.length) return ERR.value(); return ev.ev(a[i]); },
    ROW(ev, a) { if (!a.length || a[0].k === 'missing') return ev.ctx.row + 1; const r = ev.ev(a[0]); return r instanceof RangeRef ? r.r1 + 1 : ERR.value(); },
    COLUMN(ev, a) { if (!a.length || a[0].k === 'missing') return ev.ctx.col + 1; const r = ev.ev(a[0]); return r instanceof RangeRef ? r.c1 + 1 : ERR.value(); },
    ROWS(ev, a) { const r = ev.ev(a[0]); if (r instanceof RangeRef) return r.r2 - r.r1 + 1; const m = ev.arr(r); return m ? m.length : 1; },
    COLUMNS(ev, a) { const r = ev.ev(a[0]); if (r instanceof RangeRef) return r.c2 - r.c1 + 1; const m = ev.arr(r); return m ? m[0].length : 1; },
    ISBLANK(ev, a) { const r = ev.ev(a[0]); const v = r instanceof RangeRef ? ev.ctx.get(r.sheet, r.r1, r.c1) : r; return v == null; },
    ISREF(ev, a) { return ev.ev(a[0]) instanceof RangeRef; },
    ISERROR(ev, a) { return isErr(ev.argVal(a[0])); },
    ISERR(ev, a) { const v = ev.argVal(a[0]); return isErr(v) && v.code !== '#N/A'; },
    ISNA(ev, a) { const v = ev.argVal(a[0]); return isErr(v) && v.code === '#N/A'; },
    ISNUMBER(ev, a) { return typeof ev.argVal(a[0]) === 'number'; },
    ISTEXT(ev, a) { return typeof ev.argVal(a[0]) === 'string'; },
    ISLOGICAL(ev, a) { return typeof ev.argVal(a[0]) === 'boolean'; },
    ISNONTEXT(ev, a) { return typeof ev.argVal(a[0]) !== 'string'; },
    ISFORMULA(ev, a) { const r = ev.ev(a[0]); return r instanceof RangeRef && !!(ev.ctx.isFormula && ev.ctx.isFormula(r.sheet, r.r1, r.c1)); },
    NA() { return ERR.na(); },
    TODAY() { const d = new Date(); return dateToSerial(new Date(d.getFullYear(), d.getMonth(), d.getDate())); },
    NOW() { return dateToSerial(new Date()); },
    INDIRECT(ev, a) {
      const s = toStr(ev.argVal(a[0]));
      if (isErr(s)) return s;
      try { const t = tokenize(s); if (t.length === 1 && t[0].t === 'ref') return ev.refOf(t[0]); } catch (e) {}
      return ERR.ref();
    },
    OFFSET(ev, a) {
      const base = ev.ev(a[0]);
      if (!(base instanceof RangeRef)) return ERR.value();
      const dr = toNum(ev.argVal(a[1] || { k: 'missing' })), dc = toNum(ev.argVal(a[2] || { k: 'missing' }));
      if (isErr(dr) || isErr(dc)) return ERR.value();
      const hgt = a[3] && a[3].k !== 'missing' ? toNum(ev.argVal(a[3])) : base.r2 - base.r1 + 1;
      const wid = a[4] && a[4].k !== 'missing' ? toNum(ev.argVal(a[4])) : base.c2 - base.c1 + 1;
      const r1 = base.r1 + dr, c1 = base.c1 + dc;
      if (r1 < 0 || c1 < 0 || hgt < 1 || wid < 1) return ERR.ref();
      return new RangeRef(base.sheet, r1, c1, r1 + hgt - 1, c1 + wid - 1);
    },
    INDEX(ev, a) {
      const src = ev.ev(a[0]);
      const r = a[1] && a[1].k !== 'missing' ? toNum(ev.argVal(a[1])) : 0;
      const c = a[2] && a[2].k !== 'missing' ? toNum(ev.argVal(a[2])) : 0;
      if (isErr(r) || isErr(c)) return ERR.value();
      if (src instanceof RangeRef) {
        const R = src.r2 - src.r1 + 1, C = src.c2 - src.c1 + 1;
        let rr = r, cc = c;
        if (R === 1 && a.length === 2) { cc = r; rr = 1; }
        if (rr > R || cc > C || rr < 0 || cc < 0) return ERR.ref();
        if (rr === 0 && cc === 0) return src;
        if (rr === 0) return new RangeRef(src.sheet, src.r1, src.c1 + cc - 1, src.r2, src.c1 + cc - 1);
        if (cc === 0) cc = C === 1 ? 1 : 0;
        if (cc === 0) return new RangeRef(src.sheet, src.r1 + rr - 1, src.c1, src.r1 + rr - 1, src.c2);
        return new RangeRef(src.sheet, src.r1 + rr - 1, src.c1 + cc - 1, src.r1 + rr - 1, src.c1 + cc - 1);
      }
      const m = ev.arr(src) || [[src]];
      const rr = m.length === 1 && a.length === 2 ? 1 : r || 1, cc = m.length === 1 && a.length === 2 ? r : c || 1;
      return (m[rr - 1] || [])[cc - 1] ?? ERR.ref();
    },
    XLOOKUP(ev, a) {
      const key = ev.argVal(a[0]);
      const look = (ev.arr(ev.ev(a[1])) || []);
      const ret = ev.ev(a[2]);
      const notFound = a[3] && a[3].k !== 'missing' ? a[3] : null;
      const mode = a[4] && a[4].k !== 'missing' ? toNum(ev.argVal(a[4])) : 0;
      const search = a[5] && a[5].k !== 'missing' ? toNum(ev.argVal(a[5])) : 1;
      const vertical = look.length > 1 || (look[0] && look[0].length === 1);
      const list = vertical ? look.map((r) => r[0]) : look[0] || [];
      let idx = -1;
      const wild = mode === 2 && typeof key === 'string' ? new RegExp('^' + key.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/~(.)/g, '\\$1') + '$', 'i') : null;
      const order = search === -1 ? [...list.keys()].reverse() : [...list.keys()];
      for (const i of order) { const v = list[i]; if (wild ? wild.test(toStr(v)) : cmp(v, key) === 0) { idx = i; break; } }
      if (idx < 0 && (mode === -1 || mode === 1)) {
        let best = -1;
        list.forEach((v, i) => { if (typeof v !== typeof key) return; const d = cmp(v, key); if ((mode === -1 && d < 0 && (best < 0 || cmp(v, list[best]) > 0)) || (mode === 1 && d > 0 && (best < 0 || cmp(v, list[best]) < 0))) best = i; });
        idx = best;
      }
      if (idx < 0) return notFound ? ev.ev(notFound) : ERR.na();
      if (ret instanceof RangeRef) return vertical ? new RangeRef(ret.sheet, ret.r1 + idx, ret.c1, ret.r1 + idx, ret.c2) : new RangeRef(ret.sheet, ret.r1, ret.c1 + idx, ret.r2, ret.c1 + idx);
      const m = ev.arr(ret) || [[ret]];
      return vertical ? (m[idx] || [])[0] : (m[0] || [])[idx];
    },
    TEXT(ev, a) {
      const v = ev.argVal(a[0]), f = toStr(ev.argVal(a[1]));
      if (isErr(v)) return v;
      if (isErr(f)) return f;
      try { return window.SSF ? SSF.format(f, typeof v === 'string' ? (isErr(toNum(v)) ? v : toNum(v)) : v == null ? 0 : v) : toStr(v); } catch (e) { return ERR.value(); }
    },
    HYPERLINK(ev, a) { return a[1] ? ev.argVal(a[1]) : ev.argVal(a[0]); },
    SUBTOTAL(ev, a) {
      const code = toNum(ev.argVal(a[0])) % 100;
      const names = { 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 7: 'STDEV', 8: 'STDEVP', 9: 'SUM', 10: 'VAR', 11: 'VARP' };
      const nm = names[code];
      if (!nm) return ERR.value();
      return ev.callLib(nm, a.slice(1).map((x) => ev.ev(x)));
    },
    AGGREGATE(ev, a) { return LAZY.SUBTOTAL(ev, [a[0]].concat(a.slice(2))); },
  };

  const DATE_RESULT = new Set(['DATE', 'EDATE', 'EOMONTH', 'WORKDAY', 'WORKDAY.INTL', 'DATEVALUE', 'TIME', 'TIMEVALUE']);
  Evaluator.prototype.call = function (name, args) {
    if (LAZY[name]) return LAZY[name](this, args);
    const vals = args.map((a) => this.ev(a));
    return this.callLib(name, vals);
  };
  Evaluator.prototype.callLib = function (name, vals) {
    const fn = resolveFn(name);
    if (typeof fn !== 'function') return ERR.name();
    const args = vals.map((v) => {
      if (v instanceof RangeRef) return this.matrix(v).map((r) => r.map(conv));
      if (Array.isArray(v)) return v.map((r) => (Array.isArray(r) ? r.map(conv) : conv(r)));
      return conv(v);
    });
    for (const x of args) if (isErr(x)) return x;
    let r;
    try { r = fn.apply(null, args); } catch (e) { return ERR.value(); }
    return back(r, DATE_RESULT.has(name));
  };
  const ALIAS = { 'STDEV.S': 'STDEV', 'STDEV.P': 'STDEVP', 'VAR.S': 'VAR', 'VAR.P': 'VARP', 'CONCAT': 'CONCATENATE', 'CEILING.MATH': 'CEILING', 'FLOOR.MATH': 'FLOOR', 'NORMSDIST': 'NORM.S.DIST' };
  function resolveFn(name, depth) {
    const F = window.formulajs;
    if (!F) return null;
    let fn = F[name];
    if (!fn && name.includes('.')) { const i = name.indexOf('.'); const x = F[name.slice(0, i)]; fn = x && x[name.slice(i + 1)]; }
    if (fn && typeof fn === 'object') fn = fn.EQ || fn.SNGL || fn.INC || fn.S || fn.DIST || null;
    if (!fn && ALIAS[name] && !depth) return resolveFn(ALIAS[name], 1);
    return typeof fn === 'function' ? fn : null;
  }
  function conv(v) {
    if (isErr(v)) { const e = new Error(v.code); e.name = v.code; return e; }
    return v;
  }
  function back(r, isDate) {
    if (r instanceof Error) return new FErr(/^#/.test(r.message) ? r.message : '#VALUE!');
    if (r instanceof Date) return isNaN(r) ? ERR.value() : dateToSerial(r);
    if (typeof r === 'number' && !isFinite(r)) return ERR.num();
    if (Array.isArray(r)) return r.map((x) => (Array.isArray(x) ? x.map((y) => back(y)) : back(x)));
    if (r === undefined) return null;
    return r;
  }

  function evaluate(ast, ctx) {
    const ev = new Evaluator(ctx);
    let v;
    try { v = ev.ev(ast); } catch (e) { return ERR.value(); }
    if (v instanceof RangeRef) v = ev.scalar(v);
    if (Array.isArray(v)) v = ev.scalar(v);
    if (v instanceof Date) v = dateToSerial(v);
    return v;
  }
  function returnsDate(ast) {
    if (!ast) return null;
    if (ast.k === 'fn') {
      if (ast.name === 'TODAY' || DATE_RESULT.has(ast.name)) return ast.name === 'TIME' || ast.name === 'TIMEVALUE' ? 'h:mm' : 'yyyy-mm-dd';
      if (ast.name === 'NOW') return 'yyyy-mm-dd h:mm';
    }
    if (ast.k === 'bin' && (ast.op === '+' || ast.op === '-')) { const l = returnsDate(ast.a); if (l && !(ast.op === '-' && returnsDate(ast.b))) return l; }
    return null;
  }

  /* ---------- reference rewriting ---------- */
  function rebuild(f, fnTok) {
    let toks;
    try { toks = tokenize(f); } catch (e) { return f; }
    let out = '', pos = 0;
    // re-scan raw positions
    for (const t of toks) {
      const idx = f.indexOf(t.raw, pos);
      if (idx < 0) return f;
      out += f.slice(pos, idx);
      out += t.t === 'ref' ? fnTok(t) : t.raw;
      pos = idx + t.raw.length;
    }
    return out + f.slice(pos);
  }
  function refText(t, sheetText) {
    const sp = sheetText != null ? sheetText : t.sheet != null ? quoteSheet(t.sheet) + '!' : '';
    if (t.bad) return '#REF!';
    if (t.cols) return sp + (t.ac1 ? '$' : '') + colName(t.c1) + ':' + (t.ac2 ? '$' : '') + colName(t.c2);
    if (t.rows) return sp + (t.ar1 ? '$' : '') + (t.r1 + 1) + ':' + (t.ar2 ? '$' : '') + (t.r2 + 1);
    let s = sp + addr(t.r1, t.c1, t.ar1, t.ac1);
    if (t.range) s += ':' + addr(t.r2, t.c2, t.ar2, t.ac2);
    return s;
  }
  function shift(f, dr, dc) {
    return rebuild(f, (t0) => {
      const t = Object.assign({}, t0);
      if (!t.cols) { if (!t.ar1) t.r1 += dr; if (t.range && !t.ar2) t.r2 += dr; }
      if (!t.rows) { if (!t.ac1) t.c1 += dc; if (t.range && !t.ac2) t.c2 += dc; }
      if (t.r1 < 0 || t.c1 < 0 || (t.range && (t.r2 < 0 || t.c2 < 0))) return '#REF!';
      return refText(t);
    });
  }
  // axis: 'row' | 'col'; at: 0-based index; n>0 insert, n<0 delete (-n items starting at 'at')
  function adjust(f, formulaSheet, targetSheet, axis, at, n) {
    return rebuild(f, (t0) => {
      const sheet = t0.sheet || formulaSheet;
      if (sheet !== targetSheet) return t0.raw;
      const t = Object.assign({}, t0);
      const K1 = axis === 'row' ? 'r1' : 'c1', K2 = axis === 'row' ? 'r2' : 'c2';
      if ((axis === 'row' && t.cols) || (axis === 'col' && t.rows)) return t0.raw;
      if (n > 0) {
        if (t[K1] >= at) t[K1] += n;
        if (t.range && t[K2] >= at) t[K2] += n;
      } else {
        const d = -n, end = at + d;
        if (!t.range) {
          if (t[K1] >= at && t[K1] < end) return (t0.sheet != null ? quoteSheet(t0.sheet) + '!' : '') + '#REF!';
          if (t[K1] >= end) t[K1] -= d;
        } else {
          let a = t[K1], b = t[K2];
          const na = a >= end ? a - d : a >= at ? at : a;
          const nb = b >= end ? b - d : b >= at ? at - 1 : b;
          if (nb < na) return '#REF!';
          t[K1] = na; t[K2] = nb;
        }
      }
      return refText(t);
    });
  }
  function renameSheet(f, oldName, newName) {
    return rebuild(f, (t) => (t.sheet != null && t.sheet === oldName ? refText(t, quoteSheet(newName) + '!') : t.raw));
  }
  function refsIn(f) {
    let toks;
    try { toks = tokenize(f); } catch (e) { return []; }
    return toks.filter((t) => t.t === 'ref');
  }
  // move refs that point into a moved block (cut/paste)
  function moveRefs(f, formulaSheet, src, dr, dc) {
    return rebuild(f, (t0) => {
      const sheet = t0.sheet || formulaSheet;
      if (sheet !== src.sheet || t0.cols || t0.rows) return t0.raw;
      const inside = (r, c) => r >= src.r1 && r <= src.r2 && c >= src.c1 && c <= src.c2;
      if (!t0.range) { if (!inside(t0.r1, t0.c1)) return t0.raw; const t = Object.assign({}, t0, { r1: t0.r1 + dr, c1: t0.c1 + dc }); return refText(t); }
      if (inside(t0.r1, t0.c1) && inside(t0.r2, t0.c2)) { const t = Object.assign({}, t0, { r1: t0.r1 + dr, c1: t0.c1 + dc, r2: t0.r2 + dr, c2: t0.c2 + dc }); return refText(t); }
      return t0.raw;
    });
  }

  OL.F = { FErr, RangeRef, isErr, parse, tokenize, evaluate, returnsDate, shift, adjust, renameSheet, moveRefs, refsIn, colName, colIndex, addr, parseAddr, parseRangeAddr, rangeAddr, quoteSheet, toNum, toStr, cmp, dateToSerial, serialToDate, numText, parseDateText, MAXR, MAXC };
})();
