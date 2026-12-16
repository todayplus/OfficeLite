/* 오피스 라이트 — 스프레드시트 명령 (서식 · 구조 · 정렬/필터 · 조건부 서식 · 차트 · 인쇄 · 리본) */
(function () {
  'use strict';
  const OL = window.OL;
  const h = OL.h;
  const KC = 16384;
  const F = () => OL.F;
  const range = (a, b) => OL.xlRange(a, b);
  const P = OL.ExcelEditor.prototype;
  const PTPX = 96 / 72;
  const CHART_COLORS = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#264478', '#9e480e', '#636363', '#997300'];
  const CHART_TYPES = [
    { value: 'col', label: '세로 막대형', icon: 'chart' }, { value: 'colstack', label: '누적 세로 막대형', icon: 'chart' }, { value: 'bar', label: '가로 막대형', icon: 'chart' },
    { value: 'line', label: '꺾은선형', icon: 'chart' }, { value: 'area', label: '영역형', icon: 'chart' }, { value: 'pie', label: '원형', icon: 'chart' }, { value: 'doughnut', label: '도넛형', icon: 'chart' }, { value: 'scatter', label: '분산형', icon: 'chart' },
  ];
  const NUM_FORMATS = [
    { label: '일반', nf: 'General', ex: '1234.5' },
    { label: '숫자', nf: '#,##0', ex: '1,235' },
    { label: '숫자 (소수 2자리)', nf: '#,##0.00', ex: '1,234.50' },
    { label: '통화 (₩)', nf: '"₩"#,##0', ex: '₩1,235' },
    { label: '회계 (₩)', nf: '_-"₩"* #,##0_-;-"₩"* #,##0_-;_-"₩"* "-"_-;_-@_-', ex: '₩ 1,235' },
    { label: '통화 ($)', nf: '"$"#,##0.00', ex: '$1,234.50' },
    { label: '백분율', nf: '0%', ex: '50%' },
    { label: '백분율 (소수 1자리)', nf: '0.0%', ex: '50.0%' },
    { label: '날짜 (2026-12-16)', nf: 'yyyy-mm-dd', ex: '' },
    { label: '날짜 (2026년 12월 16일)', nf: 'yyyy"년" m"월" d"일"', ex: '' },
    { label: '날짜 (12월 16일)', nf: 'm"월" d"일"', ex: '' },
    { label: '날짜·요일 (2026-12-16 (수))', nf: 'yyyy-mm-dd (aaa)', ex: '' },
    { label: '시간 (13:30)', nf: 'h:mm', ex: '' },
    { label: '날짜와 시간', nf: 'yyyy-mm-dd h:mm', ex: '' },
    { label: '분수', nf: '# ?/?', ex: '' },
    { label: '지수', nf: '0.00E+00', ex: '' },
    { label: '텍스트', nf: '@', ex: '' },
    { label: '전화번호 (010-0000-0000)', nf: '000-0000-0000', ex: '' },
  ];
  const FUNCS = {
    SUM: ['SUM(숫자1, 숫자2, ...)', '합계'], AVERAGE: ['AVERAGE(숫자1, 숫자2, ...)', '평균'], COUNT: ['COUNT(값1, 값2, ...)', '숫자가 든 셀 개수'], COUNTA: ['COUNTA(값1, 값2, ...)', '비어 있지 않은 셀 개수'], COUNTBLANK: ['COUNTBLANK(범위)', '빈 셀 개수'],
    MAX: ['MAX(숫자1, 숫자2, ...)', '최댓값'], MIN: ['MIN(숫자1, 숫자2, ...)', '최솟값'], ROUND: ['ROUND(숫자, 자릿수)', '반올림'], ROUNDUP: ['ROUNDUP(숫자, 자릿수)', '올림'], ROUNDDOWN: ['ROUNDDOWN(숫자, 자릿수)', '내림'], INT: ['INT(숫자)', '정수로 내림'], ABS: ['ABS(숫자)', '절댓값'], MOD: ['MOD(숫자, 나눌 수)', '나머지'],
    SUMIF: ['SUMIF(조건 범위, 조건, [합계 범위])', '조건에 맞는 값의 합'], SUMIFS: ['SUMIFS(합계 범위, 조건 범위1, 조건1, ...)', '여러 조건에 맞는 값의 합'], COUNTIF: ['COUNTIF(범위, 조건)', '조건에 맞는 셀 개수'], COUNTIFS: ['COUNTIFS(범위1, 조건1, ...)', '여러 조건에 맞는 셀 개수'], AVERAGEIF: ['AVERAGEIF(범위, 조건, [평균 범위])', '조건에 맞는 값의 평균'], AVERAGEIFS: ['AVERAGEIFS(평균 범위, 범위1, 조건1, ...)', '여러 조건 평균'], MAXIFS: ['MAXIFS(최대 범위, 범위1, 조건1, ...)', '조건에 맞는 최댓값'], MINIFS: ['MINIFS(최소 범위, 범위1, 조건1, ...)', '조건에 맞는 최솟값'], SUMPRODUCT: ['SUMPRODUCT(배열1, 배열2, ...)', '곱의 합'],
    IF: ['IF(조건, 참일 때, 거짓일 때)', '조건에 따라 다른 값'], IFS: ['IFS(조건1, 값1, 조건2, 값2, ...)', '여러 조건 중 처음 참인 값'], IFERROR: ['IFERROR(값, 오류일 때)', '오류면 다른 값'], AND: ['AND(조건1, 조건2, ...)', '모두 참이면 TRUE'], OR: ['OR(조건1, 조건2, ...)', '하나라도 참이면 TRUE'], NOT: ['NOT(조건)', '참/거짓 반대'], SWITCH: ['SWITCH(값, 경우1, 결과1, ..., [기본값])', '값에 따라 결과 선택'], CHOOSE: ['CHOOSE(번호, 값1, 값2, ...)', '번호에 해당하는 값'],
    VLOOKUP: ['VLOOKUP(찾을 값, 표 범위, 열 번호, [FALSE])', '표의 첫 열에서 찾아 같은 행의 값'], HLOOKUP: ['HLOOKUP(찾을 값, 표 범위, 행 번호, [FALSE])', '표의 첫 행에서 찾기'], XLOOKUP: ['XLOOKUP(찾을 값, 찾을 범위, 반환 범위, [없을 때])', '범위에서 찾아 대응 값'], INDEX: ['INDEX(범위, 행 번호, [열 번호])', '위치의 값'], MATCH: ['MATCH(찾을 값, 범위, [0])', '값의 위치'], OFFSET: ['OFFSET(기준, 행, 열, [높이], [너비])', '기준에서 떨어진 범위'], INDIRECT: ['INDIRECT(주소 텍스트)', '텍스트 주소의 값'], ROW: ['ROW([셀])', '행 번호'], COLUMN: ['COLUMN([셀])', '열 번호'],
    LEFT: ['LEFT(텍스트, [글자 수])', '왼쪽 글자'], RIGHT: ['RIGHT(텍스트, [글자 수])', '오른쪽 글자'], MID: ['MID(텍스트, 시작, 글자 수)', '가운데 글자'], LEN: ['LEN(텍스트)', '글자 수'], TRIM: ['TRIM(텍스트)', '앞뒤 공백 제거'], CONCAT: ['CONCAT(텍스트1, ...)', '텍스트 잇기'], TEXTJOIN: ['TEXTJOIN(구분자, 빈 셀 무시, 텍스트1, ...)', '구분자로 잇기'], SUBSTITUTE: ['SUBSTITUTE(텍스트, 찾을 문자, 바꿀 문자)', '문자 바꾸기'], TEXT: ['TEXT(값, "표시 형식")', '서식을 적용한 텍스트'], UPPER: ['UPPER(텍스트)', '대문자로'], LOWER: ['LOWER(텍스트)', '소문자로'], VALUE: ['VALUE(텍스트)', '숫자로 변환'], FIND: ['FIND(찾을 텍스트, 텍스트, [시작])', '위치 찾기(대소문자 구분)'], SEARCH: ['SEARCH(찾을 텍스트, 텍스트, [시작])', '위치 찾기'], REPT: ['REPT(텍스트, 횟수)', '반복'],
    TODAY: ['TODAY()', '오늘 날짜'], NOW: ['NOW()', '현재 날짜와 시간'], DATE: ['DATE(년, 월, 일)', '날짜 만들기'], YEAR: ['YEAR(날짜)', '연도'], MONTH: ['MONTH(날짜)', '월'], DAY: ['DAY(날짜)', '일'], WEEKDAY: ['WEEKDAY(날짜, [유형])', '요일 번호'], EDATE: ['EDATE(시작일, 개월 수)', '몇 달 뒤 날짜'], EOMONTH: ['EOMONTH(시작일, 개월 수)', '달의 마지막 날'], DATEDIF: ['DATEDIF(시작일, 종료일, "Y/M/D")', '두 날짜 사이 기간'], NETWORKDAYS: ['NETWORKDAYS(시작일, 종료일, [휴일])', '근무일 수'], WORKDAY: ['WORKDAY(시작일, 일수, [휴일])', '근무일 기준 날짜'],
    RANK: ['RANK(숫자, 범위, [0=내림])', '순위'], MEDIAN: ['MEDIAN(숫자1, ...)', '중앙값'], LARGE: ['LARGE(범위, k)', 'k번째로 큰 값'], SMALL: ['SMALL(범위, k)', 'k번째로 작은 값'], 'STDEV.S': ['STDEV.S(숫자1, ...)', '표본 표준편차'], PMT: ['PMT(이율, 기간, 현재가치)', '대출 상환액'], UNIQUE: ['UNIQUE(범위)', '고유 값 (첫 값 표시)'], ISBLANK: ['ISBLANK(셀)', '빈 셀인지'], ISNUMBER: ['ISNUMBER(값)', '숫자인지'], ISERROR: ['ISERROR(값)', '오류인지'], SUBTOTAL: ['SUBTOTAL(함수 번호, 범위)', '부분합 (9=합계, 1=평균)'],
  };
  OL.xlFuncs = FUNCS;
  const FUNC_CATS = {
    '자주 쓰는 함수': ['SUM', 'AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'SUMIF', 'COUNTIF', 'ROUND', 'TODAY'],
    '수학·통계': ['SUM', 'SUMIF', 'SUMIFS', 'SUMPRODUCT', 'AVERAGE', 'AVERAGEIF', 'AVERAGEIFS', 'COUNT', 'COUNTA', 'COUNTBLANK', 'COUNTIF', 'COUNTIFS', 'MAX', 'MIN', 'MAXIFS', 'MINIFS', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'ABS', 'MOD', 'RANK', 'MEDIAN', 'LARGE', 'SMALL', 'STDEV.S', 'SUBTOTAL'],
    '논리': ['IF', 'IFS', 'IFERROR', 'AND', 'OR', 'NOT', 'SWITCH', 'CHOOSE', 'ISBLANK', 'ISNUMBER', 'ISERROR'],
    '찾기·참조': ['VLOOKUP', 'HLOOKUP', 'XLOOKUP', 'INDEX', 'MATCH', 'OFFSET', 'INDIRECT', 'ROW', 'COLUMN', 'UNIQUE'],
    '텍스트': ['LEFT', 'RIGHT', 'MID', 'LEN', 'TRIM', 'CONCAT', 'TEXTJOIN', 'SUBSTITUTE', 'TEXT', 'UPPER', 'LOWER', 'VALUE', 'FIND', 'SEARCH', 'REPT'],
    '날짜·시간': ['TODAY', 'NOW', 'DATE', 'YEAR', 'MONTH', 'DAY', 'WEEKDAY', 'EDATE', 'EOMONTH', 'DATEDIF', 'NETWORKDAYS', 'WORKDAY'],
    '재무': ['PMT'],
  };

  /* ================= styling ================= */
  P.activeStyle = function () { const c = this.sh.get(this.sel.ar, this.sel.ac); return (c && c.s) || {}; };
  P.applyStyle = function (patch, opts) {
    const fn = typeof patch === 'function' ? patch : () => patch;
    this.tx(() => {
      this.forSel((r, c) => {
        const cell = this.sh.get(r, c);
        const p = fn(cell ? cell.s || {} : {}, r, c);
        if (!p) return;
        const s = OL.xl.patchStyle(cell && cell.s, p);
        const nc = Object.assign({}, cell || {}, { s });
        if (!s) delete nc.s;
        delete nc._ast; delete nc._f;
        if (nc.v == null && nc.f == null && !nc.s && !nc.note) this.put(this.si, r, c, null); else this.put(this.si, r, c, nc);
      });
    });
    if (opts && opts.autoRow) this.autoFitRows(range(this.sel.r1, Math.min(this.sel.r2, this.sh.extent().rows)));
  };
  P.toggleStyle = function (k) { const cur = !!this.activeStyle()[k]; this.applyStyle({ [k]: cur ? undefined : 1 }); };
  P.setAlign = function (h) { const cur = this.activeStyle().h; this.applyStyle({ h: cur === h ? undefined : h }); };
  P.setVAlign = function (v) { this.applyStyle({ v: v === 'bottom' ? undefined : v }); };
  P.setNumFmt = function (nf) { this.applyStyle({ nf: nf === 'General' ? undefined : nf }); };
  P.changeDecimals = function (d) {
    const cell = this.sh.get(this.sel.ar, this.sel.ac);
    let nf = (cell && cell.s && cell.s.nf) || 'General';
    const v = cell ? this.valueOf(cell) : null;
    if (nf === 'General') {
      const dec = typeof v === 'number' ? ((String(v).split('.')[1] || '').length) : 0;
      nf = dec ? '0.' + '0'.repeat(dec) : '0';
    }
    const m = /(0+)(\.(0*))?/.exec(nf);
    if (!m) return;
    const cur = m[3] ? m[3].length : 0;
    const n = Math.max(0, cur + d);
    const rep = m[1] + (n ? '.' + '0'.repeat(n) : '');
    const nf2 = nf.replace(/0+(\.0*)?/g, rep);
    this.setNumFmt(nf2);
  };
  P.setBorders = function (kind, color) {
    const col = color || '#000000';
    const b = this.selBounds();
    const thin = 'thin ' + col, med = 'medium ' + col;
    this.applyStyle((s, r, c) => {
      const top = r === b.r1, bot = r === b.r2, left = c === b.c1, right = c === b.c2;
      switch (kind) {
        case 'all': return { bt: thin, bb: thin, bl: thin, br: thin };
        case 'none': return { bt: undefined, bb: undefined, bl: undefined, br: undefined };
        case 'outer': return { bt: top ? thin : s.bt, bb: bot ? thin : s.bb, bl: left ? thin : s.bl, br: right ? thin : s.br };
        case 'thick': return { bt: top ? med : s.bt, bb: bot ? med : s.bb, bl: left ? med : s.bl, br: right ? med : s.br };
        case 'top': return top ? { bt: thin } : null;
        case 'bottom': return bot ? { bb: thin } : null;
        case 'left': return left ? { bl: thin } : null;
        case 'right': return right ? { br: thin } : null;
        case 'bottomDouble': return bot ? { bb: 'double ' + col } : null;
        case 'bottomThick': return bot ? { bb: med } : null;
        case 'inside': return { bt: top ? s.bt : thin, bb: bot ? s.bb : thin, bl: left ? s.bl : thin, br: right ? s.br : thin };
      }
      return null;
    });
  };
  P.merge = async function (mode) {
    const b = this.selBounds();
    if (mode === 'unmerge') {
      this.tx(() => { this.sh.merges = this.sh.merges.filter((m) => m.r2 < b.r1 || m.r1 > b.r2 || m.c2 < b.c1 || m.c1 > b.c2); }, true);
      return;
    }
    if (b.r1 === b.r2 && b.c1 === b.c2) return;
    const rowsList = mode === 'across' ? range(b.r1, b.r2).map((r) => ({ r1: r, r2: r })) : [{ r1: b.r1, r2: b.r2 }];
    let lost = 0;
    rowsList.forEach((rr) => { for (let r = rr.r1; r <= rr.r2; r++) for (let c = b.c1; c <= b.c2; c++) { if (r === rr.r1 && c === b.c1) continue; const x = this.sh.get(r, c); if (x && (x.v != null || x.f != null)) lost++; } });
    if (lost && !(await OL.confirm('셀을 병합하면 왼쪽 위 셀의 값만 남고 나머지 값은 지워집니다. 계속할까요?', { ok: '병합' }))) return;
    this.tx(() => {
      rowsList.forEach((rr) => {
        if (b.c1 === b.c2 && rr.r1 === rr.r2) return;
        this.sh.merges = this.sh.merges.filter((m) => m.r2 < rr.r1 || m.r1 > rr.r2 || m.c2 < b.c1 || m.c1 > b.c2);
        this.sh.merges.push({ r1: rr.r1, c1: b.c1, r2: rr.r2, c2: b.c2 });
        for (let r = rr.r1; r <= rr.r2; r++) for (let c = b.c1; c <= b.c2; c++) {
          if (r === rr.r1 && c === b.c1) continue;
          const x = this.sh.get(r, c);
          if (x) this.put(this.si, r, c, x.s ? { s: x.s } : null);
        }
        if (mode === 'center') { const x = this.sh.get(rr.r1, b.c1) || {}; this.put(this.si, rr.r1, b.c1, Object.assign({}, x, { s: OL.xl.patchStyle(x.s, { h: 'center', v: 'middle' }) })); }
      });
    }, true);
    this.selectRange(b.r1, b.c1, b.r1, b.c1, b.r2, b.c2);
  };
  P.clearSel = function (kind, keepUndoGroup) {
    const run = () => {
      this.forSel((r, c) => {
        const cell = this.sh.get(r, c);
        if (!cell) return;
        if (kind === 'all') this.put(this.si, r, c, null);
        else if (kind === 'contents') { const nc = {}; if (cell.s) nc.s = cell.s; if (cell.note) nc.note = cell.note; this.put(this.si, r, c, nc.s || nc.note ? nc : null); }
        else if (kind === 'formats') { const nc = Object.assign({}, cell); delete nc.s; delete nc._ast; delete nc._f; this.put(this.si, r, c, nc.v == null && nc.f == null && !nc.note ? null : nc); }
      });
    };
    this.tx(run);
  };
  P.startPainter = function () {
    const b = this.selBounds();
    const styles = [];
    for (let r = b.r1; r <= b.r2; r++) { const row = []; for (let c = b.c1; c <= b.c2; c++) { const x = this.sh.get(r, c); row.push(x ? x.s || null : null); } styles.push(row); }
    this.painter = { styles };
    OL.toast('서식을 붙일 셀을 클릭하거나 끌어서 선택하세요. (Esc 취소)', { ms: 2500 });
    OL.emit('ribbon-state');
  };
  P.applyPainter = function () {
    const p = this.painter;
    this.painter = null;
    if (!p) return;
    const b = this.selBounds();
    const R = p.styles.length, C = p.styles[0].length;
    this.tx(() => {
      for (let r = b.r1; r <= Math.max(b.r2, b.r1 + R - 1); r++) for (let c = b.c1; c <= Math.max(b.c2, b.c1 + C - 1); c++) {
        const s = p.styles[(r - b.r1) % R][(c - b.c1) % C];
        const cell = this.sh.get(r, c);
        const nc = Object.assign({}, cell || {}, { s });
        if (!s) delete nc.s;
        delete nc._ast; delete nc._f;
        this.put(this.si, r, c, nc.v == null && nc.f == null && !nc.s && !nc.note ? null : nc);
      }
    });
    OL.emit('ribbon-state');
  };

  /* ================= structure ================= */
  function adjRange(rg, axis, at, n) {
    const K1 = axis === 'row' ? 'r1' : 'c1', K2 = axis === 'row' ? 'r2' : 'c2';
    const o = Object.assign({}, rg);
    if (n > 0) { if (o[K1] >= at) o[K1] += n; if (o[K2] >= at) o[K2] += n; return o; }
    const d = -n, end = at + d;
    const a = o[K1] >= end ? o[K1] - d : o[K1] >= at ? at : o[K1];
    const b = o[K2] >= end ? o[K2] - d : o[K2] >= at ? at - 1 : o[K2];
    if (b < a) return null;
    o[K1] = a; o[K2] = b;
    return o;
  }
  function shiftMap(map, at, n) {
    const out = new Map();
    map.forEach((v, k) => { if (n < 0 && k >= at && k < at - n) return; out.set(k >= at ? k + n : k, v); });
    return out;
  }
  function shiftSet(set, at, n) { const out = new Set(); set.forEach((k) => { if (n < 0 && k >= at && k < at - n) return; out.add(k >= at ? k + n : k); }); return out; }
  P.shiftStruct = function (axis, at, n) {
    if (this.editing) this.commitEdit();
    this.tx(() => {
      const sh = this.sh;
      const out = new Map();
      for (const [k, cell] of sh.cells) {
        let r = Math.floor(k / KC), c = k - r * KC;
        const v = axis === 'row' ? r : c;
        if (n < 0 && v >= at && v < at - n) continue;
        if (v >= at) { if (axis === 'row') r += n; else c += n; }
        out.set(r * KC + c, cell);
      }
      sh.cells = out; sh._ext = null;
      this.sheets.forEach((s2) => {
        for (const [k, cell] of s2.cells) {
          if (cell && cell.f != null) { const nf = F().adjust(cell.f, s2.name, sh.name, axis, at, n); if (nf !== cell.f) s2.cells.set(k, Object.assign({}, cell, { f: nf, _ast: undefined, _f: undefined })); }
        }
      });
      if (axis === 'row') { sh.rowH = shiftMap(sh.rowH, at, n); sh.hiddenR = shiftSet(sh.hiddenR, at, n); sh.fHidden = shiftSet(sh.fHidden, at, n); }
      else { sh.colW = shiftMap(sh.colW, at, n); sh.hiddenC = shiftSet(sh.hiddenC, at, n); }
      sh.merges = sh.merges.map((m) => adjRange(m, axis, at, n)).filter((m) => m && (m.r1 !== m.r2 || m.c1 !== m.c2));
      sh.cf = sh.cf.map((c) => { const r = adjRange(c.range, axis, at, n); return r ? Object.assign({}, c, { range: r }) : null; }).filter(Boolean);
      if (sh.filter) { const r = adjRange(sh.filter, axis, at, n); sh.filter = r ? Object.assign({}, sh.filter, r) : null; }
      sh.charts.forEach((ch) => { const r = adjRange(ch.range, axis, at, n); if (r) ch.range = r; const k = axis === 'row' ? 'r' : 'c'; if (ch[k] >= at) ch[k] = Math.max(0, ch[k] + n); });
      sh.images.forEach((im) => { const k = axis === 'row' ? 'r' : 'c'; if (im[k] >= at) im[k] = Math.max(0, im[k] + n); });
      const dv = new Map();
      sh.dv.forEach((d, k) => { let r = Math.floor(k / KC), c = k - r * KC; const v = axis === 'row' ? r : c; if (n < 0 && v >= at && v < at - n) return; if (v >= at) { if (axis === 'row') r += n; else c += n; } dv.set(r * KC + c, d); });
      sh.dv = dv;
    }, true);
  };
  P.insertRows = function (above) { const b = this.selBounds(); const n = b.r2 - b.r1 + 1; this.shiftStruct('row', above === false ? b.r2 + 1 : b.r1, this.sel.full === 'row' ? n : 1); };
  P.insertCols = function (left) { const b = this.selBounds(); const n = b.c2 - b.c1 + 1; this.shiftStruct('col', left === false ? b.c2 + 1 : b.c1, this.sel.full === 'col' ? n : 1); };
  P.deleteRows = function () { const s = this.sel; this.shiftStruct('row', s.r1, -(Math.min(s.r2, this.sh.extent().rows + 1000) - s.r1 + 1)); this.selectCell(s.r1, s.ac); };
  P.deleteCols = function () { const s = this.sel; this.shiftStruct('col', s.c1, -(Math.min(s.c2, this.sh.extent().cols + 100) - s.c1 + 1)); this.selectCell(s.ar, s.c1); };
  P.hideRowsCols = function (axis, hide) {
    const s = this.sel;
    this.tx(() => {
      if (axis === 'row') { if (hide) for (let r = s.r1; r <= s.r2; r++) this.sh.hiddenR.add(r); else { const lo = Math.max(0, s.r1 - 1), hi = s.r2 + 1; for (let r = lo; r <= hi; r++) this.sh.hiddenR.delete(r); } }
      else { if (hide) for (let c = s.c1; c <= s.c2; c++) this.sh.hiddenC.add(c); else { const lo = Math.max(0, s.c1 - 1), hi = s.c2 + 1; for (let c = lo; c <= hi; c++) this.sh.hiddenC.delete(c); } }
    }, true);
  };
  P.sizeDialog = async function (axis) {
    const s = this.sel;
    const cur = axis === 'col' ? this.colW(s.ac) : this.rowH(s.ar);
    const v = await OL.prompt(axis === 'col' ? '열 너비' : '행 높이', axis === 'col' ? '너비 (픽셀)' : '높이 (포인트)', axis === 'col' ? Math.round(cur) : Math.round(cur * 0.75 * 10) / 10, { type: 'number' });
    if (v == null || !(+v > 0)) return;
    const px = axis === 'col' ? +v : Math.round((+v * 96) / 72);
    this.tx(() => { if (axis === 'col') for (let c = s.c1; c <= Math.min(s.c2, s.c1 + 500); c++) this.sh.colW.set(c, px); else for (let r = s.r1; r <= Math.min(s.r2, s.r1 + 5000); r++) this.sh.rowH.set(r, px); }, true);
  };
  P.autoFitCols = function (cols) {
    const sh = this.sh, ext = sh.extent();
    const z = this.zoom;
    this.tx(() => {
      cols.forEach((c) => {
        let w = 20;
        for (let r = 0; r < Math.min(ext.rows, 5000); r++) {
          const cell = sh.get(r, c);
          if (!cell || sh.mergeAt(r, c)) continue;
          const d = this.display(cell);
          if (!d.t) continue;
          const font = this.fontOf(cell.s).replace(/[\d.]+px/, ((cell.s && cell.s.size) || 11) * PTPX + 'px');
          const lines = d.t.split('\n');
          lines.forEach((l) => { w = Math.max(w, OL.xlTextWidth(l, font) + 12); });
        }
        sh.colW.set(c, Math.min(600, Math.ceil(w)));
      });
    }, true);
    this.zoom = z;
  };
  P.autoFitRows = function (rows) {
    const sh = this.sh;
    this.tx(() => {
      rows.forEach((r) => {
        let hh = 0;
        const ext = sh.extent();
        for (let c = 0; c < ext.cols; c++) {
          const cell = sh.get(r, c);
          if (!cell) continue;
          const size = ((cell.s && cell.s.size) || 11) * PTPX;
          let lines = 1;
          const d = this.display(cell);
          if (cell.s && cell.s.wrap && d.t) {
            const font = this.fontOf(cell.s).replace(/[\d.]+px/, size + 'px');
            const cw = Math.max(10, this.colW(c) - 6);
            lines = d.t.split('\n').reduce((n, l) => n + Math.max(1, Math.ceil(OL.xlTextWidth(l, font) / cw)), 0);
          } else if (d.t.includes('\n')) lines = d.t.split('\n').length;
          hh = Math.max(hh, Math.ceil(lines * size * 1.32 + 5));
        }
        if (!hh || Math.abs(hh - sh.defH) < 2) sh.rowH.delete(r); else sh.rowH.set(r, Math.max(sh.defH, hh));
      });
    }, true);
  };

  /* ================= auto sum / fill ================= */
  P.autoSum = function (fn) {
    fn = fn || 'SUM';
    const s = this.sel, sh = this.sh;
    const isNum = (r, c) => { const x = sh.get(r, c); const v = x ? this.valueOf(x) : null; return typeof v === 'number'; };
    if (s.r1 !== s.r2 || s.c1 !== s.c2) {
      const b = this.selBounds();
      this.tx(() => {
        if (b.r2 > b.r1) for (let c = b.c1; c <= b.c2; c++) this.setInput(b.r2 + 1, c, `=${fn}(${F().rangeAddr(b.r1, c, b.r2, c)})`);
        else this.setInput(b.r1, b.c2 + 1, `=${fn}(${F().rangeAddr(b.r1, b.c1, b.r2, b.c2)})`);
      });
      return;
    }
    let r = s.ar - 1, ref = null;
    if (r >= 0 && isNum(r, s.ac)) { while (r - 1 >= 0 && (isNum(r - 1, s.ac) || !sh.get(r - 1, s.ac) && false)) r--; ref = F().rangeAddr(r, s.ac, s.ar - 1, s.ac); }
    else { let c = s.ac - 1; if (c >= 0 && isNum(s.ar, c)) { while (c - 1 >= 0 && isNum(s.ar, c - 1)) c--; ref = F().rangeAddr(s.ar, c, s.ar, s.ac - 1); } }
    this.beginEdit('edit', `=${fn}(${ref || ''})`);
    if (!ref) { const L = this.ed.value.length - 1; this.ed.setSelectionRange(L, L); this.editing.pointing = null; }
  };
  const LISTS = [['일', '월', '화', '수', '목', '금', '토'], ['일요일', '월요일', '화요일', '수요일', '목요일', '금요일', '토요일'], ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'], ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'], ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'], ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'], ['갑', '을', '병', '정', '무', '기', '경', '신', '임', '계'], ['자', '축', '인', '묘', '진', '사', '오', '미', '신', '유', '술', '해']];
  P.series = function (cells) {
    const n = cells.length;
    const vals = cells.map((x) => (x && x.f == null ? x.v : null));
    if (cells.some((x) => x && x.f != null)) return null;
    if (vals.every((v) => typeof v === 'number')) {
      const isDate = cells.some((x) => x && x.s && x.s.nf && /[ymd]/i.test(x.s.nf));
      if (n === 1) return isDate ? (k) => vals[0] + k : null;
      const step = (vals[n - 1] - vals[0]) / (n - 1);
      return (k) => Math.round((vals[0] + step * k) * 1e10) / 1e10;
    }
    if (vals.every((v) => typeof v === 'string')) {
      for (const L of LISTS) {
        if (vals.every((v) => L.includes(v))) {
          const i0 = L.indexOf(vals[0]);
          const step = n > 1 ? (L.indexOf(vals[1]) - i0 + L.length) % L.length || 1 : 1;
          return (k) => L[(((i0 + step * k) % L.length) + L.length) % L.length];
        }
      }
      const ms = vals.map((v) => /^(.*?)(\d+)(\D*)$/.exec(v));
      if (ms.every(Boolean) && ms.every((m) => m[1] === ms[0][1] && m[3] === ms[0][3])) {
        const nums = ms.map((m) => +m[2]);
        const step = n > 1 ? (nums[n - 1] - nums[0]) / (n - 1) : 1;
        const pad = ms[0][2].length > 1 && ms[0][2].startsWith('0') ? ms[0][2].length : 0;
        return (k) => { const x = Math.round(nums[0] + step * k); return ms[0][1] + (pad ? String(Math.max(0, x)).padStart(pad, '0') : Math.max(0, x)) + ms[0][3]; };
      }
    }
    return null;
  };
  P.doFill = function (src, dst, dir, copyOnly) {
    const sh = this.sh;
    const vertical = dir === 'down' || dir === 'up';
    this.tx(() => {
      const lanes = vertical ? range(src.c1, src.c2) : range(src.r1, src.r2);
      lanes.forEach((lane) => {
        const idx = vertical ? range(src.r1, src.r2) : range(src.c1, src.c2);
        const cells = idx.map((i) => (vertical ? sh.get(i, lane) : sh.get(lane, i)) || null);
        const ser = copyOnly ? null : this.series(cells);
        const n = cells.length;
        const targets = vertical ? (dir === 'down' ? range(src.r2 + 1, dst.r2) : range(dst.r1, src.r1 - 1)) : (dir === 'right' ? range(src.c2 + 1, dst.c2) : range(dst.c1, src.c1 - 1));
        targets.forEach((t) => {
          const k = t - (vertical ? src.r1 : src.c1);
          const bi = ((k % n) + n) % n;
          const base = cells[bi];
          const r = vertical ? t : lane, c = vertical ? lane : t;
          if (!base) { this.put(this.si, r, c, null); return; }
          const nc = Object.assign({}, base);
          delete nc._ast; delete nc._f; delete nc.note;
          if (base.f != null) nc.f = F().shift(base.f, vertical ? t - idx[bi] : 0, vertical ? 0 : t - idx[bi]);
          else if (ser) nc.v = ser(k);
          this.put(this.si, r, c, nc);
        });
      });
    });
  };
  P.startFill = function (e) {
    const rect = this.canvas.getBoundingClientRect();
    const src = this.selBounds();
    let dst = null, dir = null;
    const mv = (ev) => {
      const ht = this.hit(OL.clamp(ev.clientX - rect.left, this.RW + 1, this.canvas.clientWidth - 2), OL.clamp(ev.clientY - rect.top, this.CH + 1, this.canvas.clientHeight - 2));
      const dDown = ht.r - src.r2, dUp = src.r1 - ht.r, dRight = ht.c - src.c2, dLeft = src.c1 - ht.c;
      const best = Math.max(dDown, dUp, dRight, dLeft);
      if (best <= 0) { dst = null; this.fillPreview = null; this.renderSoon(); return; }
      if (best === dDown) { dir = 'down'; dst = { r1: src.r1, c1: src.c1, r2: ht.r, c2: src.c2 }; }
      else if (best === dUp) { dir = 'up'; dst = { r1: ht.r, c1: src.c1, r2: src.r2, c2: src.c2 }; }
      else if (best === dRight) { dir = 'right'; dst = { r1: src.r1, c1: src.c1, r2: src.r2, c2: ht.c }; }
      else { dir = 'left'; dst = { r1: src.r1, c1: ht.c, r2: src.r2, c2: src.c2 }; }
      this.fillPreview = dst;
      this.renderSoon();
    };
    const up = (ev) => {
      document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up);
      this._drag = false; this.fillPreview = null;
      if (dst) { this.doFill(src, dst, dir, ev.ctrlKey); this.selectRange(this.sel.ar, this.sel.ac, dst.r1, dst.c1, dst.r2, dst.c2); }
      this.renderSoon(); this.focus();
    };
    this._drag = true;
    document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
  };
  P.fillDir = function (dir) {
    const b = this.selBounds();
    if (dir === 'down' && b.r2 > b.r1) this.doFill({ r1: b.r1, c1: b.c1, r2: b.r1, c2: b.c2 }, b, 'down', true);
    else if (dir === 'right' && b.c2 > b.c1) this.doFill({ r1: b.r1, c1: b.c1, r2: b.r2, c2: b.c1 }, b, 'right', true);
    else if (dir === 'down' && b.r1 > 0) this.doFill({ r1: b.r1 - 1, c1: b.c1, r2: b.r1 - 1, c2: b.c2 }, { r1: b.r1 - 1, c1: b.c1, r2: b.r2, c2: b.c2 }, 'down', true);
    else if (dir === 'right' && b.c1 > 0) this.doFill({ r1: b.r1, c1: b.c1 - 1, r2: b.r2, c2: b.c1 - 1 }, { r1: b.r1, c1: b.c1 - 1, r2: b.r2, c2: b.c2 }, 'right', true);
  };

  /* ================= sort / filter / duplicates ================= */
  function cmpVals(a, b) {
    const ea = a == null || a === '', eb = b == null || b === '';
    if (ea && eb) return 0;
    if (ea) return 1;
    if (eb) return -1;
    const ta = typeof a === 'number' ? 0 : typeof a === 'string' ? 1 : 2, tb = typeof b === 'number' ? 0 : typeof b === 'string' ? 1 : 2;
    if (ta !== tb) return ta - tb;
    if (ta === 0) return a - b;
    if (ta === 1) return a.localeCompare(b, 'ko', { numeric: true, sensitivity: 'base' });
    return String(a).localeCompare(String(b));
  }
  P.guessHeader = function (rg) {
    if (rg.r2 <= rg.r1) return false;
    let texts = 0, nonEmpty = 0, belowNums = 0;
    for (let c = rg.c1; c <= rg.c2; c++) {
      const v = this.valueOf(this.sh.get(rg.r1, c));
      if (v != null && v !== '') { nonEmpty++; if (typeof v === 'string') texts++; }
      const w = this.valueOf(this.sh.get(rg.r1 + 1, c));
      if (typeof w === 'number') belowNums++;
    }
    const first = this.sh.get(rg.r1, rg.c1);
    if (first && first.s && (first.s.b || first.s.fill)) return true;
    return nonEmpty > 0 && texts === nonEmpty && (belowNums > 0 || texts >= Math.ceil((rg.c2 - rg.c1 + 1) / 2));
  };
  P.sortRange = function (rg, keys, header) {
    const sh = this.sh;
    const r0 = rg.r1 + (header ? 1 : 0);
    if (r0 > rg.r2) return;
    if (sh.merges.some((m) => !(m.r2 < r0 || m.r1 > rg.r2 || m.c2 < rg.c1 || m.c1 > rg.c2))) { OL.toast('병합된 셀이 있는 범위는 정렬할 수 없습니다. 병합을 해제한 뒤 정렬하세요.', 'warn'); return; }
    const rows = [];
    for (let r = r0; r <= rg.r2; r++) {
      const cells = range(rg.c1, rg.c2).map((c) => sh.get(r, c) || null);
      rows.push({ r, cells, keys: keys.map((k) => this.valueOf(sh.get(r, k.c))) });
    }
    rows.sort((a, b) => { for (let i = 0; i < keys.length; i++) { const d = cmpVals(a.keys[i], b.keys[i]); if (d) return keys[i].desc && !(a.keys[i] == null || b.keys[i] == null || a.keys[i] === '' || b.keys[i] === '') ? -d : d; } return a.r - b.r; });
    this.tx(() => {
      rows.forEach((row, i) => {
        const dest = r0 + i;
        row.cells.forEach((cell, j) => {
          if (!cell) { this.put(this.si, dest, rg.c1 + j, null); return; }
          const nc = Object.assign({}, cell);
          delete nc._ast; delete nc._f;
          if (cell.f != null && dest !== row.r) nc.f = F().shift(cell.f, dest - row.r, 0);
          this.put(this.si, dest, rg.c1 + j, nc);
        });
      });
    });
  };
  P.quickSort = function (desc) {
    let rg = this.workRange();
    const header = this.sh.filter && this.sh.filter.r1 === rg.r1 ? true : this.guessHeader(rg);
    this.sortRange(rg, [{ c: this.sel.ac, desc }], header);
  };
  P.sortDialog = async function () {
    const rg = this.workRange();
    const header = this.guessHeader(rg);
    const colOpts = (hdr) => range(rg.c1, rg.c2).map((c) => ({ value: c, label: hdr ? (this.text(rg.r1, c) || '열 ' + F().colName(c)) : '열 ' + F().colName(c) }));
    const body = h('div', { class: 'form' });
    const hdrBox = h('input', { type: 'checkbox', checked: header });
    body.appendChild(h('div', { class: 'hint', text: `정렬 범위: ${F().rangeAddr(rg.r1, rg.c1, rg.r2, rg.c2)}` }));
    body.appendChild(h('label', { class: 'check' }, hdrBox, h('span', { text: '첫 행은 머리글' })));
    const rows = [];
    const mkRow = (i) => {
      const sel = h('select', { class: 'input' }, h('option', { value: '', text: i === 0 ? '(열 선택)' : '(없음)' }), colOpts(hdrBox.checked).map((o) => h('option', { value: o.value, text: o.label })));
      if (i === 0) sel.value = String(this.sel.ac);
      const ord = h('select', { class: 'input' }, h('option', { value: 'asc', text: '오름차순 (가→하, 1→9)' }), h('option', { value: 'desc', text: '내림차순 (하→가, 9→1)' }));
      rows.push({ sel, ord });
      return h('div', { class: 'field inline' }, h('span', { text: i === 0 ? '정렬 기준' : '다음 기준' }), sel, ord);
    };
    for (let i = 0; i < 3; i++) body.appendChild(mkRow(i));
    hdrBox.addEventListener('change', () => rows.forEach((x) => { const v = x.sel.value; x.sel.innerHTML = ''; x.sel.appendChild(h('option', { value: '', text: '(없음)' })); colOpts(hdrBox.checked).forEach((o) => x.sel.appendChild(h('option', { value: o.value, text: o.label }))); x.sel.value = v; }));
    const ok = await OL.modal({ title: '정렬', body, width: 520, buttons: [{ label: '취소', value: false }, { label: '정렬', value: true, primary: true }] });
    if (!ok) return;
    const keys = rows.filter((x) => x.sel.value !== '').map((x) => ({ c: +x.sel.value, desc: x.ord.value === 'desc' }));
    if (keys.length) this.sortRange(rg, keys, hdrBox.checked);
  };
  P.toggleFilter = function () {
    const sh = this.sh;
    if (sh.filter) { this.tx(() => { sh.filter = null; sh.fHidden = new Set(); }, true); return; }
    const rg = this.workRange();
    if (rg.r1 === rg.r2) { OL.toast('필터를 적용할 표(머리글 + 데이터)를 선택하세요.', 'warn'); return; }
    this.tx(() => { sh.filter = { ...rg, crit: {} }; }, true);
  };
  P.applyFilter = function () {
    const sh = this.sh, f = sh.filter;
    sh.fHidden = new Set();
    if (!f) return;
    const crit = f.crit || {};
    const cols = Object.keys(crit).map(Number);
    if (!cols.length) return;
    for (let r = f.r1 + 1; r <= f.r2; r++) {
      for (const c of cols) {
        const set = crit[c];
        const t = this.text(r, c).trim();
        if (!set.has(t)) { sh.fHidden.add(r); break; }
      }
    }
  };
  P.extendFilterRange = function () {
    const f = this.sh.filter;
    if (!f) return;
    let r = f.r2;
    while (r < f.r2 + 100000) { let any = false; for (let c = f.c1; c <= f.c2; c++) { const x = this.sh.get(r + 1, c); if (x && (x.v != null || x.f != null)) { any = true; break; } } if (!any) break; r++; }
    f.r2 = r;
  };
  P.filterMenu = function (c, anchor) {
    const sh = this.sh;
    this.extendFilterRange();
    const f = sh.filter;
    const counts = new Map();
    for (let r = f.r1 + 1; r <= f.r2; r++) { const t = this.text(r, c).trim(); counts.set(t, (counts.get(t) || 0) + 1); }
    const vals = Array.from(counts.keys()).sort((a, b) => { if (a === '') return 1; if (b === '') return -1; const na = parseFloat(a.replace(/,/g, '')), nb = parseFloat(b.replace(/,/g, '')); if (!isNaN(na) && !isNaN(nb)) return na - nb; return a.localeCompare(b, 'ko', { numeric: true }); });
    const cur = f.crit && f.crit[c];
    const panel = h('div', { class: 'fpanel' });
    const sortA = h('button', { class: 'menu-item', html: OL.icon('sortasc') + '<span>오름차순 정렬</span>' });
    const sortD = h('button', { class: 'menu-item', html: OL.icon('sortdesc') + '<span>내림차순 정렬</span>' });
    const clear = h('button', { class: 'menu-item' + (cur ? '' : ' disabled'), html: OL.icon('eraser') + '<span>이 열의 필터 지우기</span>' });
    const search = h('input', { class: 'input', placeholder: '검색' });
    const list = h('div', { class: 'flist' });
    const all = h('input', { type: 'checkbox', checked: !cur || cur.size === vals.length });
    list.appendChild(h('label', { class: 'check' }, all, h('span', { text: '(모두 선택)' })));
    const boxes = vals.map((v) => {
      const b = h('input', { type: 'checkbox', checked: !cur || cur.has(v) });
      const row = h('label', { class: 'check', dataset: { v: v.toLowerCase() } }, b, h('span', { text: v === '' ? '(빈 셀)' : v }), h('em', { text: String(counts.get(v)) }));
      list.appendChild(row);
      return { v, b, row };
    });
    all.addEventListener('change', () => boxes.forEach((x) => { if (!x.row.hidden) x.b.checked = all.checked; }));
    search.addEventListener('input', () => { const q = search.value.trim().toLowerCase(); boxes.forEach((x) => { x.row.hidden = q && !x.row.dataset.v.includes(q); if (q) x.b.checked = !x.row.hidden; }); });
    const ok = h('button', { class: 'btn primary sm', text: '확인' });
    const cancel = h('button', { class: 'btn sm', text: '취소' });
    panel.append(sortA, sortD, h('div', { class: 'menu-sep' }), clear, search, list, h('div', { class: 'fbtns' }, cancel, ok));
    const close = () => OL.closeMenus();
    sortA.onclick = () => { close(); this.sortRange(f, [{ c }], true); };
    sortD.onclick = () => { close(); this.sortRange(f, [{ c, desc: true }], true); };
    clear.onclick = () => { close(); this.tx(() => { delete f.crit[c]; this.applyFilter(); }, true); };
    cancel.onclick = close;
    ok.onclick = () => {
      close();
      const chosen = new Set(boxes.filter((x) => x.b.checked).map((x) => x.v));
      this.tx(() => { if (chosen.size === vals.length) delete f.crit[c]; else f.crit[c] = chosen; this.applyFilter(); }, true);
    };
    OL.menu([{ node: panel }], anchor, { cls: 'fmenu' });
    setTimeout(() => search.focus(), 30);
  };
  P.reapplyFilter = function () { if (!this.sh.filter) return; this.tx(() => { this.extendFilterRange(); this.applyFilter(); }, true); };
  P.clearFilters = function () { if (!this.sh.filter) return; this.tx(() => { this.sh.filter.crit = {}; this.sh.fHidden = new Set(); }, true); };
  P.removeDuplicates = async function () {
    const rg = this.workRange();
    const header = this.guessHeader(rg);
    const body = h('div', { class: 'form' });
    const hdrBox = h('input', { type: 'checkbox', checked: header });
    body.appendChild(h('div', { class: 'hint', text: `범위: ${F().rangeAddr(rg.r1, rg.c1, rg.r2, rg.c2)} — 체크한 열의 값이 모두 같은 행을 중복으로 봅니다.` }));
    body.appendChild(h('label', { class: 'check' }, hdrBox, h('span', { text: '첫 행은 머리글' })));
    const boxes = range(rg.c1, rg.c2).map((c) => { const b = h('input', { type: 'checkbox', checked: true }); body.appendChild(h('label', { class: 'check' }, b, h('span', { text: (header ? this.text(rg.r1, c) : '') || '열 ' + F().colName(c) }))); return { c, b }; });
    const ok = await OL.modal({ title: '중복된 항목 제거', body, width: 440, buttons: [{ label: '취소', value: false }, { label: '제거', value: true, primary: true }] });
    if (!ok) return;
    const keyCols = boxes.filter((x) => x.b.checked).map((x) => x.c);
    if (!keyCols.length) return;
    const r0 = rg.r1 + (hdrBox.checked ? 1 : 0);
    const seen = new Set(), keep = [];
    for (let r = r0; r <= rg.r2; r++) { const k = keyCols.map((c) => this.text(r, c).trim().toLowerCase()).join('\u0001'); if (seen.has(k)) continue; seen.add(k); keep.push(r); }
    const removed = rg.r2 - r0 + 1 - keep.length;
    if (!removed) { OL.toast('중복된 항목이 없습니다.', 'info'); return; }
    this.tx(() => {
      const snapRows = keep.map((r) => range(rg.c1, rg.c2).map((c) => this.sh.get(r, c) || null));
      for (let r = r0; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) this.put(this.si, r, c, null);
      snapRows.forEach((row, i) => row.forEach((cell, j) => { if (cell) { const nc = Object.assign({}, cell); delete nc._ast; delete nc._f; if (cell.f != null) nc.f = F().shift(cell.f, r0 + i - keep[i], 0); this.put(this.si, r0 + i, rg.c1 + j, nc); } }));
    });
    OL.toast(`중복 ${removed}행을 제거했습니다. 고유한 값 ${keep.length}개가 남았습니다.`, 'ok');
  };

  /* ================= freeze ================= */
  P.setFreeze = function (mode) {
    const s = this.sel;
    this.tx(() => {
      if (mode === 'none') this.sh.freeze = { r: 0, c: 0 };
      else if (mode === 'row') this.sh.freeze = { r: 1, c: 0 };
      else if (mode === 'col') this.sh.freeze = { r: 0, c: 1 };
      else this.sh.freeze = { r: s.ar, c: s.ac };
    }, true);
    this.scroller.scrollTop = 0; this.scroller.scrollLeft = 0;
  };

  /* ================= conditional formatting ================= */
  P.cfPrep = function () {
    if (this.cfStats) return;
    this.cfStats = new Map();
    const sh = this.sh;
    sh.cf.forEach((rule) => {
      if (!/^(top|bottom|aboveavg|belowavg|dup|unique|bar|scale2|scale3)$/.test(rule.type)) return;
      const nums = [], cnt = new Map();
      const rg = rule.range, ext = sh.extent();
      for (let r = rg.r1; r <= Math.min(rg.r2, ext.rows); r++) for (let c = rg.c1; c <= Math.min(rg.c2, ext.cols); c++) {
        const cell = sh.get(r, c);
        if (!cell) continue;
        const v = this.valueOf(cell);
        if (typeof v === 'number') nums.push(v);
        if (v != null && v !== '') { const k = String(this.display(cell).t).toLowerCase(); cnt.set(k, (cnt.get(k) || 0) + 1); }
      }
      nums.sort((a, b) => a - b);
      const st = { min: nums[0], max: nums[nums.length - 1], avg: nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0, nums, cnt, mid: nums.length ? nums[Math.floor((nums.length - 1) / 2)] : 0 };
      if (rule.type === 'top' || rule.type === 'bottom') {
        const n = rule.pct ? Math.max(1, Math.floor((nums.length * rule.v1) / 100)) : rule.v1 || 10;
        st.th = rule.type === 'top' ? nums[Math.max(0, nums.length - n)] : nums[Math.min(nums.length - 1, n - 1)];
      }
      this.cfStats.set(rule.id, st);
    });
  };
  function mix(a, b, t) { const p = (x) => [parseInt(x.slice(1, 3), 16), parseInt(x.slice(3, 5), 16), parseInt(x.slice(5, 7), 16)]; const A = p(a), B = p(b); return '#' + A.map((v, i) => Math.round(v + (B[i] - v) * t).toString(16).padStart(2, '0')).join(''); }
  P.cfFor = function (r, c, cell) {
    const rules = this.sh.cf;
    if (!rules.length || !cell) return null;
    let out = null;
    const v = this.valueOf(cell);
    for (const rule of rules) {
      const rg = rule.range;
      if (r < rg.r1 || r > rg.r2 || c < rg.c1 || c > rg.c2) continue;
      let hit = false;
      const st = this.cfStats && this.cfStats.get(rule.id);
      const num = typeof v === 'number';
      switch (rule.type) {
        case 'gt': hit = num && v > rule.v1; break;
        case 'lt': hit = num && v < rule.v1; break;
        case 'ge': hit = num && v >= rule.v1; break;
        case 'le': hit = num && v <= rule.v1; break;
        case 'eq': hit = num ? v === +rule.v1 : String(v ?? '').toLowerCase() === String(rule.v1).toLowerCase(); break;
        case 'ne': hit = num ? v !== +rule.v1 : String(v ?? '').toLowerCase() !== String(rule.v1).toLowerCase(); break;
        case 'between': hit = num && v >= Math.min(rule.v1, rule.v2) && v <= Math.max(rule.v1, rule.v2); break;
        case 'nbetween': hit = num && !(v >= Math.min(rule.v1, rule.v2) && v <= Math.max(rule.v1, rule.v2)); break;
        case 'text': hit = v != null && String(this.display(cell).t).toLowerCase().includes(String(rule.v1).toLowerCase()); break;
        case 'top': hit = num && st && st.th != null && v >= st.th; break;
        case 'bottom': hit = num && st && st.th != null && v <= st.th; break;
        case 'aboveavg': hit = num && st && v > st.avg; break;
        case 'belowavg': hit = num && st && v < st.avg; break;
        case 'dup': hit = v != null && v !== '' && st && st.cnt.get(String(this.display(cell).t).toLowerCase()) > 1; break;
        case 'unique': hit = v != null && v !== '' && st && st.cnt.get(String(this.display(cell).t).toLowerCase()) === 1; break;
        case 'bar': if (num && st && st.max != null) { out = out || {}; if (out.bar == null) { const lo = Math.min(0, st.min), span = st.max - lo || 1; out.bar = Math.max(0, (v - lo) / span); out.barColor = rule.color || '#638ec6'; } } continue;
        case 'scale2': case 'scale3': if (num && st && st.max != null) { out = out || {}; if (!out.fill) { const cs = rule.colors; if (rule.type === 'scale2' || cs.length < 3) { const t = st.max === st.min ? 0.5 : (v - st.min) / (st.max - st.min); out.fill = mix(cs[0], cs[1] || cs[0], t); } else { const mid = st.mid; if (v <= mid) out.fill = mix(cs[0], cs[1], mid === st.min ? 1 : (v - st.min) / (mid - st.min)); else out.fill = mix(cs[1], cs[2], st.max === mid ? 1 : (v - mid) / (st.max - mid)); } } } continue;
      }
      if (hit && rule.style) {
        out = out || {};
        if (rule.style.fill && !out.fill) out.fill = rule.style.fill;
        if (rule.style.color && !out.color) out.color = rule.style.color;
        if (rule.style.b) out.b = 1;
      }
    }
    return out;
  };
  P.cfDialog = async function (preset) {
    const rg = this.selBounds();
    const types = [
      { value: 'gt', label: '셀 값이 다음보다 큼' }, { value: 'lt', label: '셀 값이 다음보다 작음' }, { value: 'between', label: '셀 값이 다음 사이에 있음' }, { value: 'eq', label: '셀 값이 다음과 같음' },
      { value: 'text', label: '다음 텍스트를 포함' }, { value: 'dup', label: '중복 값' }, { value: 'unique', label: '고유 값' }, { value: 'top', label: '상위 N개 항목' }, { value: 'bottom', label: '하위 N개 항목' },
      { value: 'aboveavg', label: '평균 초과' }, { value: 'belowavg', label: '평균 미만' }, { value: 'bar', label: '데이터 막대' }, { value: 'scale2', label: '2가지 색조 (빨강→초록)' }, { value: 'scale3', label: '3가지 색조 (빨강→노랑→초록)' },
    ];
    const body = h('div', { class: 'form' });
    body.appendChild(h('div', { class: 'hint', text: `적용 범위: ${F().rangeAddr(rg.r1, rg.c1, rg.r2, rg.c2)}` }));
    const typeSel = h('select', { class: 'input' }, types.map((t) => h('option', { value: t.value, text: t.label })));
    if (preset) typeSel.value = preset;
    const v1 = h('input', { class: 'input', placeholder: '값' });
    const v2 = h('input', { class: 'input', placeholder: '두 번째 값' });
    const styleSel = h('select', { class: 'input' }, Object.keys(OL.xl.CF_STYLE).map((k) => h('option', { value: k, text: OL.xl.CF_STYLE[k].label })));
    const barCol = h('input', { type: 'color', class: 'input color', value: '#638ec6' });
    const f1 = h('label', { class: 'field' }, h('span', { text: '규칙' }), typeSel);
    const f2 = h('label', { class: 'field' }, h('span', { text: '값' }), v1);
    const f3 = h('label', { class: 'field' }, h('span', { text: '그리고' }), v2);
    const f4 = h('label', { class: 'field' }, h('span', { text: '서식' }), styleSel);
    const f5 = h('label', { class: 'field' }, h('span', { text: '막대 색' }), barCol);
    body.append(f1, f2, f3, f4, f5);
    const sync = () => {
      const t = typeSel.value;
      f2.hidden = !/^(gt|lt|between|eq|text|top|bottom)$/.test(t);
      f3.hidden = t !== 'between';
      f4.hidden = /^(bar|scale2|scale3)$/.test(t);
      f5.hidden = t !== 'bar';
      v1.placeholder = t === 'top' || t === 'bottom' ? '개수 (예: 10)' : t === 'text' ? '포함할 텍스트' : '값';
      if ((t === 'top' || t === 'bottom') && !v1.value) v1.value = '10';
    };
    typeSel.addEventListener('change', sync); sync();
    const ok = await OL.modal({ title: '조건부 서식 — 새 규칙', body, width: 460, buttons: [{ label: '취소', value: false }, { label: '적용', value: true, primary: true }] });
    if (!ok) return;
    const t = typeSel.value;
    const num = (x) => { const n = parseFloat(String(x).replace(/,/g, '')); return isNaN(n) ? x : n; };
    const st = OL.xl.CF_STYLE[styleSel.value];
    const rule = { id: OL.uid('cf'), range: rg, type: t, v1: num(v1.value), v2: num(v2.value), style: { fill: st.fill, color: st.color, b: st.b } };
    if (t === 'bar') { rule.color = barCol.value; delete rule.style; }
    if (t === 'scale2') { rule.colors = ['#f8696b', '#63be7b']; delete rule.style; }
    if (t === 'scale3') { rule.colors = ['#f8696b', '#ffeb84', '#63be7b']; delete rule.style; }
    this.tx(() => this.sh.cf.push(rule), true);
  };
  P.cfManage = async function () {
    const sh = this.sh;
    const body = h('div', { class: 'cflist' });
    const NAMES = { gt: '>', lt: '<', ge: '≥', le: '≤', eq: '=', ne: '≠', between: '사이', nbetween: '사이 아님', text: '텍스트 포함', dup: '중복 값', unique: '고유 값', top: '상위', bottom: '하위', aboveavg: '평균 초과', belowavg: '평균 미만', bar: '데이터 막대', scale2: '2색조', scale3: '3색조' };
    let list = sh.cf.slice();
    const draw = () => {
      body.innerHTML = '';
      if (!list.length) { body.appendChild(h('div', { class: 'hint', text: '이 시트에는 조건부 서식 규칙이 없습니다.' })); return; }
      list.forEach((r, i) => body.appendChild(h('div', { class: 'cfrow' },
        h('span', { class: 'cfsw', style: { background: (r.style && r.style.fill) || r.color || (r.colors && `linear-gradient(90deg,${r.colors.join(',')})`) || '#fff', color: (r.style && r.style.color) || '#000' }, text: 'Aa' }),
        h('span', { text: `${NAMES[r.type] || r.type}${r.v1 != null && r.v1 !== '' && !/^(dup|unique|bar|scale|above|below)/.test(r.type) ? ' ' + r.v1 + (r.type === 'between' ? ' ~ ' + r.v2 : '') : ''}` }),
        h('code', { text: F().rangeAddr(r.range.r1, r.range.c1, r.range.r2, r.range.c2) }),
        h('button', { class: 'icon-btn', title: '삭제', html: OL.icon('trash'), onclick: () => { list.splice(i, 1); draw(); } }))));
    };
    draw();
    const ok = await OL.modal({ title: '조건부 서식 규칙 관리', body, width: 520, buttons: [{ label: '취소', value: false }, { label: '적용', value: true, primary: true }] });
    if (ok) this.tx(() => { sh.cf = list; }, true);
  };
  P.cfClear = function (scope) {
    const rg = this.selBounds();
    this.tx(() => { this.sh.cf = scope === 'sheet' ? [] : this.sh.cf.filter((c) => c.range.r2 < rg.r1 || c.range.r1 > rg.r2 || c.range.c2 < rg.c1 || c.range.c1 > rg.c2); }, true);
  };

  /* ================= data validation ================= */
  P.dvList = function (d) {
    if (d.list) return d.list;
    if (d.src) {
      const t = F().tokenize(d.src)[0];
      if (t && t.t === 'ref') {
        const si = t.sheet ? this.sheets.findIndex((s) => s.name === t.sheet) : this.si;
        if (si < 0) return [];
        const out = [];
        for (let r = t.r1; r <= (t.r2 ?? t.r1); r++) for (let c = t.c1; c <= (t.c2 ?? t.c1); c++) { const x = this.text(r, c, this.sheets[si]); if (x) out.push(x); }
        return out;
      }
    }
    return [];
  };
  P.dvMenu = async function (anchor) {
    const d = this.sh.dv.get(this.sel.ar * KC + this.sel.ac);
    if (!d) return;
    const items = this.dvList(d);
    const v = await OL.menu(items.map((x) => ({ label: x, value: x })).concat([{ sep: true }, { label: '(지우기)', value: '\u0000' }]), anchor);
    if (v == null) return;
    this.tx(() => this.setInput(this.sel.ar, this.sel.ac, v === '\u0000' ? '' : v));
    this.focus();
  };
  P.dvDialog = async function () {
    const b = this.selBounds();
    const cur = this.sh.dv.get(this.sel.ar * KC + this.sel.ac);
    const r = await OL.form('데이터 유효성 — 드롭다운 목록', [
      { id: 'list', label: '목록 항목 (쉼표로 구분)', value: cur && cur.list ? cur.list.join(',') : '', placeholder: '예: 진행 중,완료,보류' },
      { id: 'src', label: '또는 원본 범위', value: cur && cur.src ? '=' + cur.src : '', placeholder: '예: =$H$2:$H$10', hint: '목록 항목을 적으면 원본 범위보다 우선합니다.' },
      { id: 'remove', label: '선택 영역의 유효성 검사 지우기', type: 'checkbox', value: false },
    ]);
    if (!r) return;
    this.tx(() => {
      for (let rr = b.r1; rr <= b.r2; rr++) for (let c = b.c1; c <= b.c2; c++) {
        const k = rr * KC + c;
        if (r.remove || (!r.list.trim() && !r.src.trim())) this.sh.dv.delete(k);
        else this.sh.dv.set(k, r.list.trim() ? { list: r.list.split(',').map((x) => x.trim()).filter(Boolean) } : { src: r.src.replace(/^=/, '').trim() });
      }
    }, true);
  };

  /* ================= notes & links ================= */
  P.editNote = async function () {
    const s = this.sel, cell = this.sh.get(s.ar, s.ac) || {};
    const r = await OL.form('메모', [{ id: 'note', label: `${F().addr(s.ar, s.ac)} 셀 메모`, type: 'textarea', value: cell.note || '', rows: 5 }]);
    if (!r) return;
    this.tx(() => { const nc = Object.assign({}, cell); if (r.note.trim()) nc.note = r.note; else delete nc.note; delete nc._ast; delete nc._f; this.put(this.si, s.ar, s.ac, nc.v == null && nc.f == null && !nc.s && !nc.note ? null : nc); });
  };
  P.editLink = async function () {
    const s = this.sel, cell = this.sh.get(s.ar, s.ac) || {};
    const r = await OL.form('하이퍼링크', [{ id: 'url', label: '주소 (URL)', value: cell.link || 'https://' }, { id: 'text', label: '표시할 텍스트', value: cell.v != null ? String(cell.v) : '' }]);
    if (!r) return;
    let url = r.url.trim();
    if (url && url !== 'https://' && !/^(https?:|mailto:)/i.test(url)) url = 'https://' + url;
    this.tx(() => {
      const nc = Object.assign({}, cell);
      delete nc._ast; delete nc._f;
      if (!url || url === 'https://') delete nc.link; else { nc.link = url; nc.v = r.text || url; delete nc.f; }
      this.put(this.si, s.ar, s.ac, nc);
    });
  };

  /* ================= floating objects (charts, images) ================= */
  P.anchorFor = function (x, y) {
    const g = this.geo();
    const c = this.colAt(x), r = this.rowAt(y);
    return { r, c, dx: Math.max(0, x - g.colX[c]), dy: Math.max(0, y - g.rowY[r]) };
  };
  P.objXY = function (o) { const g = this.geo(); return { x: g.colX[Math.min(o.c, this.VC)] + (o.dx || 0), y: g.rowY[Math.min(o.r, this.VR)] + (o.dy || 0) }; };
  P.chartData = function (ch, sh) {
    sh = sh || this.sh;
    const rg = ch.range;
    const val = (r, c) => { const x = sh.get(r, c); return x ? (x.f != null ? x.cv : x.v) : null; };
    const txt = (r, c) => this.display(sh.get(r, c)).t;
    let hdr = false;
    if (rg.r2 > rg.r1) { let t = 0, n = 0; for (let c = rg.c1; c <= rg.c2; c++) { const v = val(rg.r1, c); if (v != null && v !== '') { n++; if (typeof v === 'string') t++; } } hdr = n > 0 && (t === n || (t >= n - 1 && val(rg.r1, rg.c1) == null)); }
    const r0 = rg.r1 + (hdr ? 1 : 0);
    let catCol = false;
    if (rg.c2 > rg.c1) { let t = 0, n = 0; for (let r = r0; r <= rg.r2; r++) { const v = val(r, rg.c1); if (v != null && v !== '') { n++; if (typeof v === 'string') t++; } } catCol = n > 0 && t >= n / 2; const nf = (sh.get(r0, rg.c1) || {}).s; if (nf && nf.nf && /[ymd]/i.test(nf.nf)) catCol = true; }
    const labels = [];
    for (let r = r0; r <= rg.r2; r++) labels.push(catCol ? txt(r, rg.c1) : String(r - r0 + 1));
    const datasets = [];
    for (let c = rg.c1 + (catCol ? 1 : 0); c <= rg.c2; c++) {
      const data = [];
      for (let r = r0; r <= rg.r2; r++) { const v = val(r, c); data.push(typeof v === 'number' ? v : null); }
      if (!data.some((v) => v != null)) continue;
      datasets.push({ label: hdr ? txt(rg.r1, c) || '계열' + (datasets.length + 1) : '계열 ' + (datasets.length + 1), data });
    }
    return { labels, datasets };
  };
  P.chartConfig = function (ch, sh, forExport) {
    const d = this.chartData(ch, sh);
    const t = ch.type;
    const pie = t === 'pie' || t === 'doughnut';
    const ds = d.datasets.map((s, i) => {
      const col = CHART_COLORS[i % CHART_COLORS.length];
      const o = { label: s.label, data: t === 'scatter' ? s.data.map((y, j) => ({ x: parseFloat(d.labels[j]) || j + 1, y })) : s.data };
      if (pie) { o.backgroundColor = s.data.map((_, j) => CHART_COLORS[j % CHART_COLORS.length]); o.borderColor = '#fff'; }
      else if (t === 'line' || t === 'scatter') { o.borderColor = col; o.backgroundColor = col; o.tension = 0.25; o.pointRadius = t === 'scatter' ? 4 : 3; if (t === 'scatter') o.showLine = false; }
      else if (t === 'area') { o.borderColor = col; o.backgroundColor = col + '55'; o.fill = 'origin'; o.tension = 0.25; }
      else { o.backgroundColor = col; o.borderColor = col; }
      return o;
    });
    const type = t === 'col' || t === 'bar' || t === 'colstack' ? 'bar' : t === 'area' ? 'line' : t;
    const opts = {
      responsive: !forExport, maintainAspectRatio: false, animation: false,
      plugins: { title: { display: !!ch.title, text: ch.title || '', font: { size: 15, family: "'맑은 고딕','Malgun Gothic',sans-serif" } }, legend: { display: ch.legend !== 'none' && (d.datasets.length > 1 || pie), position: ch.legend && ch.legend !== 'none' ? ch.legend : 'bottom', labels: { font: { family: "'맑은 고딕','Malgun Gothic',sans-serif" } } } },
    };
    if (!pie) {
      opts.scales = { x: { stacked: t === 'colstack', ticks: { font: { family: "'맑은 고딕','Malgun Gothic',sans-serif" } } }, y: { stacked: t === 'colstack', beginAtZero: true, ticks: { callback: (v) => (Math.abs(v) >= 1000 ? Number(v).toLocaleString() : v) } } };
      if (t === 'bar') { opts.indexAxis = 'y'; opts.scales = { x: { beginAtZero: true }, y: {} }; }
      if (t === 'scatter') opts.scales.x = { type: 'linear' };
    }
    return { type, data: { labels: t === 'scatter' ? undefined : d.labels, datasets: ds }, options: opts, plugins: [{ id: 'bg', beforeDraw: (c) => { const x = c.ctx; x.save(); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.restore(); } }] };
  };
  P.syncObjects = function () {
    const sh = this.sh;
    const want = new Set(sh.charts.map((c) => c.id).concat(sh.images.map((i) => i.id)));
    this.chartObjs.forEach((o, id) => { if (!want.has(id) || o.sheet !== sh) { try { o.chart && o.chart.destroy(); } catch (e) {} o.el.remove(); if (o.url) URL.revokeObjectURL(o.url); this.chartObjs.delete(id); } });
    sh.images.forEach((im) => {
      if (this.chartObjs.has(im.id)) return;
      const url = URL.createObjectURL(new Blob([im.bytes], { type: im.mime }));
      const el = h('div', { class: 'xl-obj image', dataset: { id: im.id, kind: 'image' } }, h('img', { src: url, draggable: 'false' }), h('i', { class: 'rs' }));
      this.objs.appendChild(el);
      this.chartObjs.set(im.id, { el, sheet: sh, url, kind: 'image' });
    });
    if (sh.charts.length && !window.Chart) { OL.need('chart').then(() => { this.syncObjects(); this.renderSoon(); }); return; }
    sh.charts.forEach((ch) => {
      let o = this.chartObjs.get(ch.id);
      if (!o) {
        const canvas = h('canvas');
        const el = h('div', { class: 'xl-obj chart', dataset: { id: ch.id, kind: 'chart' } }, h('div', { class: 'cwrap' }, canvas), h('i', { class: 'rs' }));
        this.objs.appendChild(el);
        o = { el, sheet: sh, kind: 'chart', canvas };
        this.chartObjs.set(ch.id, o);
        try { o.chart = new Chart(canvas, this.chartConfig(ch, sh)); } catch (e) { console.warn(e); }
      } else if (o.chart) {
        const cfg = this.chartConfig(ch, sh);
        if (o.chart.config.type !== cfg.type) { o.chart.destroy(); o.chart = new Chart(o.canvas, cfg); }
        else { o.chart.data = cfg.data; o.chart.options = cfg.options; o.chart.update('none'); }
      }
    });
    this.renderSoon();
  };
  P.placeObjects = function (sx, sy) {
    const sh = this.sh, z = this.zoom, g = this.geo();
    const fr = sh.freeze.r, fc = sh.freeze.c;
    const FW = g.colX[fc] * z, FH = g.rowY[fr] * z;
    const list = sh.charts.concat(sh.images);
    list.forEach((ob) => {
      const o = this.chartObjs.get(ob.id);
      if (!o) return;
      const p = this.objXY(ob);
      const x = ob.c < fc ? p.x * z : FW + (p.x - g.colX[fc]) * z - sx;
      const y = ob.r < fr ? p.y * z : FH + (p.y - g.rowY[fr]) * z - sy;
      o.el.style.cssText = `left:${x}px;top:${y}px;width:${ob.w * z}px;height:${ob.h * z}px`;
      o.el.classList.toggle('sel', this.selObj === ob.id);
    });
  };
  P.findObj = function (id) { return this.sh.charts.find((c) => c.id === id) || this.sh.images.find((c) => c.id === id); };
  P.deselectObj = function () { if (this.selObj) { this.selObj = null; this.renderSoon(); OL.emit('ribbon-state'); } };
  P.onObjMouseDown = function (e) {
    const el = e.target.closest('.xl-obj');
    if (!el || e.button !== 0) return;
    e.preventDefault(); e.stopPropagation();
    if (this.editing) this.commitEdit();
    const id = el.dataset.id;
    const ob = this.findObj(id);
    if (!ob) return;
    this.selObj = id;
    this.renderSoon(); OL.emit('ribbon-state');
    this.focus();
    const resize = e.target.classList.contains('rs');
    const sx = e.clientX, sy = e.clientY, p0 = this.objXY(ob), w0 = ob.w, h0 = ob.h, z = this.zoom;
    let moved = false, nx = p0.x, ny = p0.y, nw = w0, nh = h0;
    const mv = (ev) => {
      const dx = (ev.clientX - sx) / z, dy = (ev.clientY - sy) / z;
      if (Math.abs(dx) + Math.abs(dy) > 2) moved = true;
      if (resize) { nw = Math.max(60, w0 + dx); nh = Math.max(40, h0 + dy); if (ev.shiftKey) nh = (nw * h0) / w0; el.style.width = nw * z + 'px'; el.style.height = nh * z + 'px'; }
      else { nx = Math.max(0, p0.x + dx); ny = Math.max(0, p0.y + dy); el.style.transform = `translate(${(nx - p0.x) * z}px,${(ny - p0.y) * z}px)`; }
    };
    const up = () => {
      document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up);
      el.style.transform = '';
      if (!moved) return;
      this.tx(() => {
        const o2 = this.findObj(id);
        if (resize) { o2.w = Math.round(nw); o2.h = Math.round(nh); }
        else Object.assign(o2, this.anchorFor(nx, ny));
      }, true);
      this.selObj = id;
    };
    document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up);
  };
  P.deleteObj = function (id) {
    this.tx(() => { this.sh.charts = this.sh.charts.filter((c) => c.id !== id); this.sh.images = this.sh.images.filter((c) => c.id !== id); }, true);
    this.selObj = null;
  };
  P.objMenu = async function (el, e) {
    const id = el.dataset.id, isChart = el.dataset.kind === 'chart';
    this.selObj = id; this.renderSoon();
    const v = await OL.menu([
      isChart ? { label: '차트 편집…', value: 'edit', icon: 'chart' } : null,
      isChart ? { label: '그림(PNG)으로 저장', value: 'png', icon: 'image' } : null,
      { label: '문서(Word)로 보내기', value: 'word', icon: 'sendword' }, { label: '프레젠테이션으로 보내기', value: 'ppt', icon: 'sendppt' },
      { sep: true }, { label: '삭제', value: 'del', icon: 'trash' },
    ], { x: e.clientX, y: e.clientY });
    if (!v) return;
    if (v === 'edit') this.editChart(id);
    else if (v === 'del') this.deleteObj(id);
    else if (v === 'png') { const ch = this.findObj(id); const bytes = await this.chartPNG(ch, this.sh); OL.fileio.exportFile(new Blob([bytes], { type: 'image/png' }), (ch.title || '차트') + '.png', 'png', 'PNG 그림'); }
    else if (v === 'word' || v === 'ppt') {
      const ob = this.findObj(id);
      const img = isChart ? { bytes: await this.chartPNG(ob, this.sh), mime: 'image/png' } : { bytes: ob.bytes, mime: ob.mime };
      OL.bridge.sendImage(img.bytes, img.mime, ob.w, ob.h, v);
    }
  };
  P.chartPNG = async function (ch, sh, scale) {
    await OL.need('chart');
    scale = scale || 2;
    const host = h('div', { style: { position: 'absolute', left: '-20000px', top: '0', width: ch.w + 'px', height: ch.h + 'px' } });
    const canvas = h('canvas', { width: ch.w * scale, height: ch.h * scale, style: { width: ch.w + 'px', height: ch.h + 'px' } });
    host.appendChild(canvas);
    document.body.appendChild(host);
    const cfg = this.chartConfig(ch, sh, true);
    cfg.options.devicePixelRatio = scale;
    const chart = new Chart(canvas, cfg);
    const url = chart.toBase64Image('image/png');
    chart.destroy(); host.remove();
    return OL.dataURLToBytes(url).bytes;
  };
  P.insertChart = async function (type) {
    await OL.need('chart');
    const rg = this.workRange();
    let nums = 0;
    for (let r = rg.r1; r <= rg.r2 && nums === 0; r++) for (let c = rg.c1; c <= rg.c2; c++) { if (typeof this.valueOf(this.sh.get(r, c)) === 'number') { nums++; break; } }
    if (!nums) { OL.toast('차트로 만들 숫자 데이터(머리글 포함)를 먼저 선택하세요.', 'warn'); return; }
    const g = this.geo();
    const pos = this.anchorFor(g.colX[Math.max(Math.min(rg.c2 + 1, this.VC), this.sh.freeze.c)] + 24, g.rowY[Math.max(rg.r1, this.sh.freeze.r)] + 4);
    const ch = Object.assign({ id: OL.uid('ch'), type: type || 'col', title: '', range: rg, w: 480, h: 288, legend: 'bottom' }, pos);
    this.tx(() => this.sh.charts.push(ch), true);
    this.selObj = ch.id;
    this.renderSoon();
  };
  P.editChart = async function (id) {
    const ch = this.findObj(id);
    if (!ch) return;
    const r = await OL.form('차트 편집', [
      { id: 'type', label: '차트 종류', type: 'select', value: ch.type, options: CHART_TYPES },
      { id: 'title', label: '차트 제목', value: ch.title || '' },
      { id: 'range', label: '데이터 범위', value: F().rangeAddr(ch.range.r1, ch.range.c1, ch.range.r2, ch.range.c2) },
      { id: 'legend', label: '범례', type: 'select', value: ch.legend || 'bottom', options: [{ value: 'bottom', label: '아래' }, { value: 'right', label: '오른쪽' }, { value: 'top', label: '위' }, { value: 'none', label: '표시 안 함' }] },
    ]);
    if (!r) return;
    const p = F().parseRangeAddr(r.range.toUpperCase().replace(/\$/g, ''));
    this.tx(() => { const c = this.findObj(id); c.type = r.type; c.title = r.title; c.legend = r.legend; if (p) c.range = p; }, true);
  };
  P.insertImage = async function (blob) {
    const im = blob ? await OL.normalizeImage(blob) : await OL.readImageFile();
    if (!im) return;
    let w = im.w, hh = im.h;
    if (w > 640) { hh = Math.round((hh * 640) / w); w = 640; }
    const g = this.geo();
    const pos = this.anchorFor(g.colX[this.sel.ac], g.rowY[this.sel.ar]);
    const ob = Object.assign({ id: OL.uid('img'), bytes: im.bytes, mime: im.mime, w, h: hh }, pos);
    this.tx(() => this.sh.images.push(ob), true);
    this.selObj = ob.id;
  };

  /* ================= dialogs ================= */
  P.formatDialog = async function () {
    const cur = this.activeStyle().nf || 'General';
    const cell = this.sh.get(this.sel.ar, this.sel.ac);
    const sample = cell ? this.valueOf(cell) : 1234.5;
    const body = h('div', { class: 'fmtdlg' });
    const list = h('div', { class: 'fmtlist' });
    const code = h('input', { class: 'input', value: cur, spellcheck: 'false' });
    const prev = h('div', { class: 'fmtprev' });
    const show = () => { let t; try { t = typeof sample === 'number' ? (code.value === 'General' ? OL.xlGeneral(sample) : SSF.format(code.value, sample)) : String(sample ?? ''); } catch (e) { t = '(잘못된 형식)'; } prev.textContent = '미리 보기: ' + t; };
    NUM_FORMATS.forEach((f) => list.appendChild(h('button', { class: 'fmtitem' + (f.nf === cur ? ' on' : ''), text: f.label, onclick: (e) => { OL.$$('.fmtitem', list).forEach((x) => x.classList.remove('on')); e.currentTarget.classList.add('on'); code.value = f.nf; show(); } })));
    code.addEventListener('input', show);
    body.append(list, h('div', { class: 'fmtright' }, h('label', { class: 'field' }, h('span', { text: '형식 코드' }), code), prev, h('div', { class: 'hint', text: '예: #,##0 · 0.00% · yyyy-mm-dd · "₩"#,##0 · 0"개"' })));
    show();
    const ok = await OL.modal({ title: '셀 서식 — 표시 형식', body, width: 560, buttons: [{ label: '취소', value: false }, { label: '확인', value: true, primary: true }] });
    if (ok) this.setNumFmt(code.value.trim() || 'General');
  };
  P.functionDialog = async function () {
    const body = h('div', { class: 'fndlg' });
    const search = h('input', { class: 'input', placeholder: '함수 이름이나 설명 검색 (예: 합계, VLOOKUP)' });
    const cats = h('div', { class: 'fncats' });
    const list = h('div', { class: 'fnlist' });
    const desc = h('div', { class: 'fndesc' });
    let chosen = null, cat = '자주 쓰는 함수';
    const draw = () => {
      const q = search.value.trim().toUpperCase();
      const names = q ? Object.keys(FUNCS).filter((n) => n.includes(q) || FUNCS[n][1].includes(search.value.trim())) : FUNC_CATS[cat];
      list.innerHTML = '';
      names.forEach((n, i) => list.appendChild(h('button', { class: 'fnitem' + (i === 0 ? ' on' : ''), onclick: (e) => { OL.$$('.fnitem', list).forEach((x) => x.classList.remove('on')); e.currentTarget.classList.add('on'); pick(n); }, ondblclick: () => { pick(n); m.close(true); } }, h('b', { text: n }), h('span', { text: FUNCS[n][1] }))));
      if (names[0]) pick(names[0]); else { chosen = null; desc.textContent = '결과 없음'; }
    };
    const pick = (n) => { chosen = n; desc.innerHTML = `<code>${OL.esc(FUNCS[n][0])}</code><p>${OL.esc(FUNCS[n][1])}</p>`; };
    Object.keys(FUNC_CATS).forEach((c, i) => cats.appendChild(h('button', { class: 'seg-b' + (i === 0 ? ' active' : ''), text: c, onclick: (e) => { cat = c; search.value = ''; OL.$$('.seg-b', cats).forEach((x) => x.classList.remove('active')); e.currentTarget.classList.add('active'); draw(); } })));
    search.addEventListener('input', draw);
    body.append(search, cats, list, desc);
    let m;
    const p = OL.modal({ title: '함수 삽입', body, width: 620, onOpen: (api) => { m = api; draw(); }, buttons: [{ label: '취소', value: false }, { label: '삽입', value: true, primary: true }] });
    const ok = await p;
    if (!ok || !chosen) return;
    const curText = this.editing ? this.ed.value : '';
    if (this.editing && curText.startsWith('=')) {
      const pos = this.ed.selectionStart;
      this.ed.value = curText.slice(0, pos) + chosen + '(' + curText.slice(pos);
      this.ed.focus(); this.ed.setSelectionRange(pos + chosen.length + 1, pos + chosen.length + 1);
      this.onEdInput();
    } else this.beginEdit('edit', '=' + chosen + '(');
  };
  P.tableStyle = function (color) {
    const rg = this.workRange();
    if (rg.r1 === rg.r2 && rg.c1 === rg.c2) { OL.toast('표 서식을 적용할 범위를 선택하세요.', 'warn'); return; }
    const base = color || '#4472c4';
    const light = OL.shade(base, 0.82), line = OL.shade(base, 0.45);
    this.tx(() => {
      for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
        const cell = this.sh.get(r, c) || {};
        const head = r === rg.r1;
        const p = head ? { fill: base, color: '#ffffff', b: 1, h: 'center', bt: 'thin ' + base, bb: 'thin ' + base, bl: 'thin ' + base, br: 'thin ' + base } : { fill: (r - rg.r1) % 2 === 0 ? light : undefined, color: undefined, bt: 'thin ' + line, bb: 'thin ' + line, bl: 'thin ' + line, br: 'thin ' + line };
        const nc = Object.assign({}, cell, { s: OL.xl.patchStyle(cell.s, p) });
        delete nc._ast; delete nc._f;
        this.put(this.si, r, c, nc);
      }
      if (!this.sh.filter) { this.markMeta(); this.sh.filter = { ...rg, crit: {} }; }
    });
  };

  /* ================= context menu ================= */
  P.onContext = async function (e) {
    e.preventDefault();
    if (this.editing) return;
    const rect = this.canvas.getBoundingClientRect();
    const px = e.clientX - rect.left, py = e.clientY - rect.top;
    const at = { x: e.clientX, y: e.clientY };
    if (py < this.CH && px > this.RW) {
      const v = await OL.menu([{ label: '잘라내기', value: 'cut', icon: 'cut' }, { label: '복사', value: 'copy', icon: 'copy' }, { label: '붙여넣기', value: 'paste', icon: 'paste' }, { sep: true }, { label: '열 삽입', value: 'ins', icon: 'inscol' }, { label: '열 삭제', value: 'del', icon: 'delcol' }, { label: '내용 지우기', value: 'clear' }, { sep: true }, { label: '열 너비…', value: 'w' }, { label: '열 너비 자동 맞춤', value: 'fit' }, { label: '숨기기', value: 'hide' }, { label: '숨기기 취소', value: 'unhide' }], at);
      ({ cut: () => this.clipCmd(true), copy: () => this.clipCmd(false), paste: () => this.pasteFromMenu(), ins: () => this.insertCols(), del: () => this.deleteCols(), clear: () => this.clearSel('contents'), w: () => this.sizeDialog('col'), fit: () => this.autoFitCols(range(this.sel.c1, this.sel.c2)), hide: () => this.hideRowsCols('col', true), unhide: () => this.hideRowsCols('col', false) }[v] || (() => {}))();
      return;
    }
    if (px < this.RW && py > this.CH) {
      const v = await OL.menu([{ label: '잘라내기', value: 'cut', icon: 'cut' }, { label: '복사', value: 'copy', icon: 'copy' }, { label: '붙여넣기', value: 'paste', icon: 'paste' }, { sep: true }, { label: '행 삽입', value: 'ins', icon: 'insrow' }, { label: '행 삭제', value: 'del', icon: 'delrow' }, { label: '내용 지우기', value: 'clear' }, { sep: true }, { label: '행 높이…', value: 'h' }, { label: '행 높이 자동 맞춤', value: 'fit' }, { label: '숨기기', value: 'hide' }, { label: '숨기기 취소', value: 'unhide' }], at);
      ({ cut: () => this.clipCmd(true), copy: () => this.clipCmd(false), paste: () => this.pasteFromMenu(), ins: () => this.insertRows(), del: () => this.deleteRows(), clear: () => this.clearSel('contents'), h: () => this.sizeDialog('row'), fit: () => this.autoFitRows(range(this.sel.r1, Math.min(this.sel.r2, this.sh.extent().rows))), hide: () => this.hideRowsCols('row', true), unhide: () => this.hideRowsCols('row', false) }[v] || (() => {}))();
      return;
    }
    const cell = this.sh.get(this.sel.ar, this.sel.ac);
    const v = await OL.menu([
      { label: '잘라내기', value: 'cut', icon: 'cut', shortcut: 'Ctrl+X' }, { label: '복사', value: 'copy', icon: 'copy', shortcut: 'Ctrl+C' }, { label: '붙여넣기', value: 'paste', icon: 'paste', shortcut: 'Ctrl+V' }, { label: '값만 붙여넣기', value: 'pasteval', disabled: !this.clip },
      { sep: true },
      { label: '삽입', icon: 'insrow', submenu: [{ label: '행 (위에)', value: 'insr' }, { label: '열 (왼쪽에)', value: 'insc' }] },
      { label: '삭제', icon: 'delrow', submenu: [{ label: '행', value: 'delr' }, { label: '열', value: 'delc' }] },
      { label: '내용 지우기', value: 'clear', icon: 'eraser', shortcut: 'Delete' },
      { sep: true },
      { label: '정렬', icon: 'sort', submenu: [{ label: '오름차순', value: 'sa' }, { label: '내림차순', value: 'sd' }, { label: '사용자 지정 정렬…', value: 'sc' }] },
      { label: this.sh.filter ? '필터 해제' : '필터', value: 'filter', icon: 'filter' },
      { sep: true },
      { label: '셀 서식…', value: 'fmt', shortcut: 'Ctrl+1' },
      { label: cell && cell.note ? '메모 편집' : '메모 삽입', value: 'note', icon: 'notes' },
      cell && cell.note ? { label: '메모 삭제', value: 'delnote' } : null,
      { label: cell && cell.link ? '링크 편집' : '링크', value: 'link', icon: 'link' },
      { label: '드롭다운 목록…', value: 'dv' },
      { sep: true },
      { label: '문서(Word)로 보내기', value: 'toword', icon: 'sendword' }, { label: '프레젠테이션으로 보내기', value: 'toppt', icon: 'sendppt' },
    ], at);
    const run = {
      cut: () => this.clipCmd(true), copy: () => this.clipCmd(false), paste: () => this.pasteFromMenu(), pasteval: () => this.pasteFromMenu(true),
      insr: () => this.insertRows(), insc: () => this.insertCols(), delr: () => this.deleteRows(), delc: () => this.deleteCols(), clear: () => this.clearSel('contents'),
      sa: () => this.quickSort(false), sd: () => this.quickSort(true), sc: () => this.sortDialog(), filter: () => this.toggleFilter(), fmt: () => this.formatDialog(),
      note: () => this.editNote(), delnote: () => { const c = this.sh.get(this.sel.ar, this.sel.ac); this.tx(() => { const nc = Object.assign({}, c); delete nc.note; this.put(this.si, this.sel.ar, this.sel.ac, nc.v == null && nc.f == null && !nc.s ? null : nc); }); },
      link: () => this.editLink(), dv: () => this.dvDialog(), toword: () => OL.bridge.excelToWord(this), toppt: () => OL.bridge.excelToPpt(this),
    }[v];
    if (run) run();
  };
  P.clipCmd = function (cut) {
    this.focus();
    const ok = document.execCommand(cut ? 'cut' : 'copy');
    if (!ok) { const dt = new DataTransfer(); this.copy(dt, cut); }
  };

  /* ================= find provider ================= */
  Object.defineProperty(P, 'finder', {
    get() {
      const self = this;
      return {
        selectedText: () => '',
        focus: () => self.focus(),
        search(q, o) {
          const re = OL.ui.findRegex(q, o);
          const out = [];
          for (const [k, cell] of self.sh.cells) {
            if (!cell) continue;
            const t = self.display(cell).t;
            re.lastIndex = 0;
            const hit = re.test(t) || (cell.f != null && ((re.lastIndex = 0), re.test('=' + cell.f)));
            if (hit) { const r = Math.floor(k / KC); out.push({ r, c: k - r * KC }); }
          }
          out.sort((a, b) => a.r - b.r || a.c - b.c);
          self._find = out; self._findQ = { q, o };
          return out.length;
        },
        go(i) { const m = self._find && self._find[i]; if (m) self.selectCell(m.r, m.c); },
        replace(i, t) {
          const m = self._find && self._find[i];
          if (!m) return 0;
          const cell = self.sh.get(m.r, m.c);
          const raw = self.rawInput(cell);
          const re = OL.ui.findRegex(self._findQ.q, self._findQ.o);
          self.tx(() => self.setInput(m.r, m.c, raw.replace(re, t.replace(/\$/g, '$$$$'))));
          return 1;
        },
        replaceAll(q, t, o) {
          const n = this.search(q, o);
          if (!n) return 0;
          const re = OL.ui.findRegex(q, o);
          self.tx(() => self._find.forEach((m) => { const raw = self.rawInput(self.sh.get(m.r, m.c)); self.setInput(m.r, m.c, raw.replace(re, t.replace(/\$/g, '$$$$'))); }));
          return n;
        },
        clear() { self._find = null; },
      };
    },
  });

  /* ================= status ================= */
  P.status = function () {
    const s = this.sel;
    if (this.editing) return ['입력 중'];
    if (s.r1 === s.r2 && s.c1 === s.c2) return [this.painter ? '서식 복사: 붙일 셀을 선택하세요' : '준비'];
    const b = this.selBounds();
    let cnt = 0, ncnt = 0, sum = 0, total = 0;
    for (let r = b.r1; r <= b.r2 && total < 300000; r++) {
      if (this.sh.fHidden.has(r)) continue;
      for (let c = b.c1; c <= b.c2; c++) {
        total++;
        const x = this.sh.get(r, c);
        if (!x) continue;
        const v = this.valueOf(x);
        if (v == null || v === '') continue;
        cnt++;
        if (typeof v === 'number') { ncnt++; sum += v; }
      }
    }
    const fmt = (v) => (Math.abs(v) >= 1e15 ? v.toExponential(4) : (Math.round(v * 1e6) / 1e6).toLocaleString('ko-KR', { maximumFractionDigits: 6 }));
    const out = [];
    if (ncnt) out.push('평균: ' + fmt(sum / ncnt));
    out.push('개수: ' + cnt.toLocaleString());
    if (ncnt) out.push('합계: ' + fmt(sum));
    return out;
  };

  /* ================= print pagination ================= */
  P.printPages = function (o) {
    o = Object.assign({ orient: 'portrait', fit: 'width', grid: false, selection: false, paper: 'A4' }, o || {});
    const sh = this.sh;
    let rg;
    if (o.selection) rg = this.selBounds();
    else {
      const e = sh.dataExtent();
      let rows = e.rows, cols = e.cols;
      sh.merges.forEach((m) => { rows = Math.max(rows, m.r2 + 1); cols = Math.max(cols, m.c2 + 1); });
      for (const [k, cell] of sh.cells) { if (cell && cell.s && (cell.s.fill || cell.s.bt || cell.s.bb)) { const r = Math.floor(k / KC); rows = Math.max(rows, r + 1); cols = Math.max(cols, k - r * KC + 1); } }
      sh.charts.concat(sh.images).forEach((ob) => { const p = this.objXY(ob); rows = Math.max(rows, this.rowAt(p.y + ob.h) + 1); cols = Math.max(cols, this.colAt(p.x + ob.w) + 1); });
      rg = { r1: 0, c1: 0, r2: Math.max(0, rows - 1), c2: Math.max(0, cols - 1) };
    }
    const papers = { A4: [210, 297], A3: [297, 420], B5: [182, 257], Letter: [215.9, 279.4] };
    let [pw, ph] = papers[o.paper] || papers.A4;
    if (o.orient === 'landscape') [pw, ph] = [ph, pw];
    const MM = 96 / 25.4;
    const mx = 15, my = 18;
    const cw = (pw - 2 * mx) * MM, chh = (ph - 2 * my) * MM - 6;
    const cols = range(rg.c1, rg.c2).filter((c) => this.colW(c) > 0);
    const rows = range(rg.r1, rg.r2).filter((r) => this.rowH(r) > 0);
    const totW = cols.reduce((a, c) => a + this.colW(c), 0), totH = rows.reduce((a, r) => a + this.rowH(r), 0);
    let scale = 1;
    if (o.fit === 'width') scale = Math.min(1, cw / totW);
    else if (o.fit === 'page') scale = Math.min(1, cw / totW, chh / totH);
    const titleRows = sh.freeze.r > 0 && !o.selection ? rows.filter((r) => r < sh.freeze.r) : [];
    const titleH = titleRows.reduce((a, r) => a + this.rowH(r), 0) * scale;
    const colGroups = [];
    let cur = [], acc = 0;
    cols.forEach((c) => { const w = this.colW(c) * scale; if (cur.length && acc + w > cw + 0.5) { colGroups.push(cur); cur = []; acc = 0; } cur.push(c); acc += w; });
    if (cur.length) colGroups.push(cur);
    const rowGroups = [];
    cur = []; acc = 0;
    rows.forEach((r) => { const hh = this.rowH(r) * scale; const lim = rowGroups.length && titleRows.length && !titleRows.includes(r) ? chh - titleH : chh; if (cur.length && acc + hh > lim + 0.5) { rowGroups.push(cur); cur = []; acc = 0; } cur.push(r); acc += hh; });
    if (cur.length) rowGroups.push(cur);
    if (!rowGroups.length) rowGroups.push([0]);
    if (!colGroups.length) colGroups.push([0]);
    const pages = [];
    colGroups.forEach((cg) => rowGroups.forEach((rg2, gi) => {
      const rr = gi > 0 && titleRows.length ? titleRows.concat(rg2.filter((r) => !titleRows.includes(r))) : rg2;
      pages.push(this.pageTable(rr, cg, scale, o.grid, gi > 0 ? new Set(titleRows) : null));
    }));
    const css = `@page{size:${pw}mm ${ph}mm;margin:${my}mm ${mx}mm;@bottom-center{content:counter(page) " / " counter(pages);font-size:9pt;color:#555}}
body{margin:0;font-family:'맑은 고딕','Malgun Gothic',sans-serif;-webkit-print-color-adjust:exact;print-color-adjust:exact}
.xp{break-after:page;overflow:hidden}.xp:last-child{break-after:auto}
.xp table{border-collapse:collapse;table-layout:fixed;font-size:${11 * PTPX}px}
.xp td{padding:0 3px;overflow:hidden;white-space:nowrap;vertical-align:bottom;line-height:1.2}
.xp td.w{white-space:pre-wrap;word-break:break-all}
.xp td.o{overflow:visible}
.xp td.g{border:1px solid #d4d4d4}`;
    return { kind: 'pages', pages, css, paper: { w: pw, h: ph, mx, my }, scale };
  };
  P.pageTable = function (rows, cols, scale, grid, skipObjRows) {
    const sh = this.sh;
    const rset = new Set(rows), cset = new Set(cols);
    const xo = new Map(), yo = new Map();
    let ax = 0, ay = 0;
    cols.forEach((c) => { xo.set(c, ax); ax += this.colW(c); });
    rows.forEach((r) => { yo.set(r, ay); ay += this.rowH(r); });
    let objHTML = '';
    sh.charts.concat(sh.images).forEach((ob) => {
      if (!yo.has(ob.r) || !xo.has(ob.c) || (skipObjRows && skipObjRows.has(ob.r))) return;
      let src = null;
      if (ob.bytes) src = `data:${ob.mime || 'image/png'};base64,${OL.bytesToBase64(ob.bytes)}`;
      else { const o = this.chartObjs.get(ob.id); try { if (o && o.chart) src = o.chart.toBase64Image('image/png'); } catch (e) { src = null; } }
      if (src) objHTML += `<img src="${src}" alt="" style="position:absolute;left:${xo.get(ob.c) + (ob.dx || 0)}px;top:${yo.get(ob.r) + (ob.dy || 0)}px;width:${ob.w}px;height:${ob.h}px">`;
    });
    const nextEmpty = (r, c) => { const i = cols.indexOf(c); const n = cols[i + 1]; if (n == null) return false; const x = sh.get(r, n); return !(x && ((x.f != null ? x.cv : x.v) != null && (x.f != null ? x.cv : x.v) !== '')) && !sh.mergeAt(r, n); };
    let html = `<div class="xp"><div style="zoom:${scale};position:relative;width:${ax}px"><table style="width:${ax}px"><colgroup>${cols.map((c) => `<col style="width:${this.colW(c)}px">`).join('')}</colgroup>`;
    const covered = new Set();
    rows.forEach((r) => {
      html += `<tr style="height:${this.rowH(r)}px">`;
      cols.forEach((c) => {
        if (covered.has(r * KC + c)) return;
        const m = sh.mergeAt(r, c);
        let rs = 1, cs = 1;
        if (m) {
          if (!(m.r1 === r && m.c1 === c) && !(rows[0] === r && m.r1 < r && m.c1 === c) && !(cols[0] === c && m.c1 < c && m.r1 === r)) { if (!(m.r1 < rows[0] || m.c1 < cols[0])) return; }
          const rr = rows.filter((x) => x >= r && x <= m.r2), cc = cols.filter((x) => x >= c && x <= m.c2);
          rs = rr.length; cs = cc.length;
          rr.forEach((x) => cc.forEach((y) => covered.add(x * KC + y)));
        }
        const cell = sh.get(m ? m.r1 : r, m ? m.c1 : c);
        const s = (cell && cell.s) || {};
        const d = this.display(cell);
        const cf = this.cfFor(r, c, cell);
        let st = '';
        const fill = (cf && cf.fill) || s.fill;
        if (fill) st += `background:${fill};`;
        if (s.font) st += `font-family:${OL.fontStack(s.font)};`;
        if (s.size) st += `font-size:${s.size * PTPX}px;`;
        if (s.b || (cf && cf.b)) st += 'font-weight:bold;';
        if (s.i) st += 'font-style:italic;';
        if (s.u || s.s) st += `text-decoration:${s.u ? 'underline' : ''} ${s.s ? 'line-through' : ''};`;
        const col = (cf && cf.color) || s.color;
        if (col) st += `color:${col};`;
        const ha = s.h || (d.a === 'r' ? 'right' : d.a === 'c' ? 'center' : 'left');
        st += `text-align:${ha === 'justify' ? 'justify' : ha};vertical-align:${s.v === 'middle' ? 'middle' : s.v || 'bottom'};`;
        const bc = (v) => this.bcss(v);
        if (s.bt) st += 'border-top:' + bc(s.bt) + ';';
        if (s.bb) st += 'border-bottom:' + bc(s.bb) + ';';
        if (s.bl) st += 'border-left:' + bc(s.bl) + ';';
        if (s.br) st += 'border-right:' + bc(s.br) + ';';
        const ov = !s.wrap && !m && d.t && ha === 'left' && typeof this.valueOf(cell) === 'string' && nextEmpty(r, c);
        const cls = [s.wrap ? 'w' : '', grid ? 'g' : '', ov ? 'o' : ''].filter(Boolean).join(' ');
        html += `<td${rs > 1 ? ` rowspan="${rs}"` : ''}${cs > 1 ? ` colspan="${cs}"` : ''}${cls ? ` class="${cls}"` : ''} style="${st}">${OL.esc(d.t).replace(/\n/g, '<br>')}</td>`;
      });
      html += '</tr>';
    });
    return html + '</table>' + objHTML + '</div></div>';
  };
  P.printJob = function () { return { kind: 'excel', editor: this, title: this.tab.title }; };

  /* ================= load / save / recovery ================= */
  P.load = async function (data, name) {
    const ext = OL.extOf(name || '');
    await OL.need('excel');
    if (!data) { this.sheets = [new OL.xl.Sheet('Sheet1')]; this.si = 0; }
    else if (ext === 'csv') {
      const bytes = new Uint8Array(data);
      let text;
      try { text = new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch (e) { text = new TextDecoder('euc-kr').decode(bytes); }
      text = text.replace(/^﻿/, '');
      const rows = OL.xl.parseCSV(text);
      const sh = new OL.xl.Sheet(OL.baseName(name).slice(0, 31) || 'Sheet1');
      this.sheets = [sh]; this.si = 0;
      rows.forEach((row, r) => row.forEach((v, c) => { if (v !== '') this.setInput(r, c, v, 0); }));
    } else {
      const res = await OL.xl.loadXlsx(data);
      this.sheets = res.sheets; this.si = res.active || 0;
      if (this.sheets[this.si].state !== 'visible') this.si = Math.max(0, this.sheets.findIndex((s) => s.state === 'visible'));
      if (res.warnings.length) this.importWarn = `이 파일의 ${res.warnings.join('·')}은(는) 이 앱에서 편집할 수 없어 저장하면 빠질 수 있습니다. 원본을 지키려면 '다른 이름으로 저장'을 쓰세요.`;
      this.sheets.forEach((sh) => { if (sh.filter && Object.keys(sh.filter.crit || {}).length === 0) { sh.fHidden = new Set(); } });
    }
    this.undoStack = []; this.redoStack = [];
    this.invalidateGeo();
    this.recalc();
    this.sel = { ar: this.sh.freeze.r, ac: this.sh.freeze.c, r1: this.sh.freeze.r, c1: this.sh.freeze.c, r2: this.sh.freeze.r, c2: this.sh.freeze.c };
    this.renderTabs();
    this.syncObjects();
    this.renderSoon();
  };
  P.toBlob = async function (fmt) {
    if (this.editing) this.commitEdit();
    if (fmt === 'csv') return new Blob([OL.xl.toCSV(this.sh, (r, c) => this.text(r, c))], { type: 'text/csv;charset=utf-8' });
    const snaps = [];
    for (let i = 0; i < this.sheets.length; i++) {
      const sh = this.sheets[i];
      snaps[i] = [];
      for (const ch of sh.charts) { try { snaps[i].push({ id: ch.id, bytes: await this.chartPNG(ch, sh, 2) }); } catch (e) { console.warn(e); } }
    }
    return OL.xl.saveXlsx(this.sheets, this.si, snaps);
  };
  P.serialize = function () {
    const enc = (cell) => { const o = {}; if (cell.v !== undefined) o.v = cell.v instanceof OL.F.FErr ? { err: cell.v.code } : cell.v; if (cell.f != null) o.f = cell.f; if (cell.s) o.s = cell.s; if (cell.note) o.note = cell.note; if (cell.link) o.link = cell.link; return o; };
    return {
      v: 1, si: this.si,
      sheets: this.sheets.map((sh) => ({
        name: sh.name, cells: Array.from(sh.cells.entries()).map(([k, c]) => [k, enc(c)]), colW: Array.from(sh.colW.entries()), rowH: Array.from(sh.rowH.entries()),
        hiddenR: Array.from(sh.hiddenR), hiddenC: Array.from(sh.hiddenC), fHidden: Array.from(sh.fHidden), merges: sh.merges, freeze: sh.freeze,
        filter: sh.filter ? { ...sh.filter, crit: Object.fromEntries(Object.entries(sh.filter.crit || {}).map(([k, v]) => [k, Array.from(v)])) } : null,
        cf: sh.cf, charts: sh.charts, images: sh.images, dv: Array.from(sh.dv.entries()), showGrid: sh.showGrid, tabColor: sh.tabColor, state: sh.state, defW: sh.defW, defH: sh.defH,
      })),
    };
  };
  P.deserialize = async function (s) {
    await OL.need('excel');
    this.sheets = s.sheets.map((o) => {
      const sh = new OL.xl.Sheet(o.name);
      o.cells.forEach(([k, c]) => { const cell = Object.assign({}, c); if (c.v && typeof c.v === 'object' && c.v.err) cell.v = new OL.F.FErr(c.v.err); if (c.s) cell.s = OL.xl.intern(c.s); sh.cells.set(k, cell); });
      sh.colW = new Map(o.colW); sh.rowH = new Map(o.rowH); sh.hiddenR = new Set(o.hiddenR); sh.hiddenC = new Set(o.hiddenC); sh.fHidden = new Set(o.fHidden);
      sh.merges = o.merges || []; sh.freeze = o.freeze || { r: 0, c: 0 };
      sh.filter = o.filter ? { ...o.filter, crit: Object.fromEntries(Object.entries(o.filter.crit || {}).map(([k, v]) => [k, new Set(v)])) } : null;
      sh.cf = o.cf || []; sh.charts = o.charts || []; sh.images = o.images || []; sh.dv = new Map(o.dv || []);
      sh.showGrid = o.showGrid !== false; sh.tabColor = o.tabColor; sh.state = o.state || 'visible'; sh.defW = o.defW || 64; sh.defH = o.defH || 20;
      return sh;
    });
    this.si = Math.min(s.si || 0, this.sheets.length - 1);
    this.invalidateGeo(); this.recalc(); this.renderTabs(); this.syncObjects(); this.renderSoon();
  };

  /* ================= ribbon ================= */
  P.state = function () {
    const st = {};
    const s = this.activeStyle();
    st.font = s.font || '맑은 고딕';
    st.size = String(s.size || 11);
    st.bold = !!s.b; st.italic = !!s.i; st.underline = !!s.u; st.strike = !!s.s;
    const cell = this.sh.get(this.sel.ar, this.sel.ac);
    const d = this.display(cell);
    const ha = s.h || '';
    st.alignleft = ha === 'left'; st.aligncenter = ha === 'center'; st.alignright = ha === 'right';
    st.valigntop = s.v === 'top'; st.valignmiddle = s.v === 'middle'; st.valignbottom = !s.v || s.v === 'bottom';
    st.wrap = !!s.wrap;
    st.merge = !!this.sh.mergeAt(this.sel.ar, this.sel.ac);
    const nf = s.nf || 'General';
    const known = NUM_FORMATS.find((f) => f.nf === nf);
    st.numfmt = known ? known.label : nf === 'General' ? '일반' : '사용자 지정';
    st.filter = !!this.sh.filter;
    st.grid = this.sh.showGrid;
    st.painter = !!this.painter;
    st.undo = { disabled: !this.undoStack.length };
    st.redo = { disabled: !this.redoStack.length };
    st.objsel = { disabled: !this.selObj };
    return st;
  };
  P.ribbon = function () {
    const E = this;
    const borderMenu = [
      { label: '아래쪽 테두리', value: 'bottom' }, { label: '위쪽 테두리', value: 'top' }, { label: '왼쪽 테두리', value: 'left' }, { label: '오른쪽 테두리', value: 'right' }, { sep: true },
      { label: '테두리 없음', value: 'none' }, { label: '모든 테두리', value: 'all', icon: 'borders' }, { label: '바깥쪽 테두리', value: 'outer' }, { label: '굵은 바깥쪽 테두리', value: 'thick' }, { label: '안쪽 테두리', value: 'inside' }, { sep: true },
      { label: '아래쪽 이중 테두리', value: 'bottomDouble' }, { label: '굵은 아래쪽 테두리', value: 'bottomThick' },
    ];
    const sortMenu = [{ label: '오름차순 정렬', value: 'asc', icon: 'sortasc' }, { label: '내림차순 정렬', value: 'desc', icon: 'sortdesc' }, { label: '사용자 지정 정렬…', value: 'custom', icon: 'sort' }, { sep: true }, { label: '필터 켜기/끄기', value: 'filter', icon: 'filter', shortcut: 'Ctrl+Shift+L' }, { label: '필터 지우기', value: 'fclear' }, { label: '다시 적용', value: 'freapply' }];
    const runSort = (v) => ({ asc: () => E.quickSort(false), desc: () => E.quickSort(true), custom: () => E.sortDialog(), filter: () => E.toggleFilter(), fclear: () => E.clearFilters(), freapply: () => E.reapplyFilter() }[v] || (() => {}))();
    const cfMenu = [{ header: '셀 강조 규칙' }, { label: '보다 큼…', value: 'gt' }, { label: '보다 작음…', value: 'lt' }, { label: '사이…', value: 'between' }, { label: '같음…', value: 'eq' }, { label: '텍스트 포함…', value: 'text' }, { label: '중복 값…', value: 'dup' }, { sep: true }, { header: '상위/하위 규칙' }, { label: '상위 10개 항목…', value: 'top' }, { label: '하위 10개 항목…', value: 'bottom' }, { label: '평균 초과…', value: 'aboveavg' }, { sep: true }, { label: '데이터 막대', value: 'bar' }, { label: '색조', value: 'scale3' }, { sep: true }, { label: '규칙 관리…', value: 'manage' }, { label: '선택 영역의 규칙 지우기', value: 'clearsel' }, { label: '시트 전체 규칙 지우기', value: 'clearsheet' }];
    const runCF = (v) => { if (v === 'manage') E.cfManage(); else if (v === 'clearsel') E.cfClear('sel'); else if (v === 'clearsheet') E.cfClear('sheet'); else E.cfDialog(v); };
    const fnMenu = (cat) => () => FUNC_CATS[cat].map((n) => ({ label: n, value: n, shortcut: FUNCS[n][1] }));
    const insertFn = (n) => { if (E.editing && E.ed.value.startsWith('=')) { const p = E.ed.selectionStart; E.ed.value = E.ed.value.slice(0, p) + n + '(' + E.ed.value.slice(p); E.ed.focus(); E.ed.setSelectionRange(p + n.length + 1, p + n.length + 1); E.onEdInput(); } else E.beginEdit('edit', '=' + n + '('); };
    return {
      tabs: [
        {
          id: 'home', label: '홈', groups: [
            { label: '클립보드', items: [
              { t: 'big', icon: 'paste', label: '붙여넣기', title: '붙여넣기 (Ctrl+V)', menu: [{ label: '붙여넣기', value: 'p' }, { label: '값만 붙여넣기', value: 'v', disabled: !E.clip }], onMenu: (v) => E.pasteFromMenu(v === 'v') },
              { t: 'col', items: [{ t: 'btn', icon: 'cut', title: '잘라내기 (Ctrl+X)', cmd: () => E.clipCmd(true) }, { t: 'btn', icon: 'copy', title: '복사 (Ctrl+C)', cmd: () => E.clipCmd(false) }, { t: 'btn', id: 'painter', icon: 'eraser', title: '서식 복사 — 선택한 셀의 서식을 다른 셀에 붙입니다', cmd: () => E.startPainter() }] },
            ] },
            { label: '글꼴', items: [{ t: 'col', items: [
              { t: 'row', items: [
                { t: 'select', id: 'font', title: '글꼴', width: 118, options: OL.FONTS, onChange: (v) => E.applyStyle({ font: v === '맑은 고딕' ? undefined : v }) },
                { t: 'select', id: 'size', title: '글꼴 크기', width: 50, options: OL.SIZES.map(String), onChange: (v) => { const n = parseFloat(v); if (n > 0) E.applyStyle({ size: n === 11 ? undefined : n }, { autoRow: true }); } },
              ] },
              { t: 'row', items: [
                { t: 'btn', id: 'bold', icon: 'bold', title: '굵게 (Ctrl+B)', cmd: () => E.toggleStyle('b') },
                { t: 'btn', id: 'italic', icon: 'italic', title: '기울임꼴 (Ctrl+I)', cmd: () => E.toggleStyle('i') },
                { t: 'btn', id: 'underline', icon: 'underline', title: '밑줄 (Ctrl+U)', cmd: () => E.toggleStyle('u') },
                { t: 'btn', id: 'strike', icon: 'strike', title: '취소선 (Ctrl+5)', cmd: () => E.toggleStyle('s') },
                { t: 'split', icon: 'borders', title: '테두리', cmd: () => E.setBorders('all'), menu: borderMenu, onMenu: (v) => E.setBorders(v) },
                { t: 'color', id: 'fill', icon: 'fill', title: '채우기 색', color: '#ffff00', allowNone: true, noneLabel: '채우기 없음', onPick: (c) => E.applyStyle({ fill: c === 'none' ? undefined : c }) },
                { t: 'color', id: 'fore', icon: 'fontcolor', title: '글꼴 색', color: '#c00000', autoLabel: '자동(검정)', onPick: (c) => E.applyStyle({ color: c === 'auto' ? undefined : c }) },
              ] },
            ] }] },
            { label: '맞춤', items: [{ t: 'col', items: [
              { t: 'row', items: [
                { t: 'btn', id: 'valigntop', icon: 'valigntop', title: '위쪽 맞춤', cmd: () => E.setVAlign('top') },
                { t: 'btn', id: 'valignmiddle', icon: 'valignmiddle', title: '가운데 맞춤 (세로)', cmd: () => E.setVAlign('middle') },
                { t: 'btn', id: 'valignbottom', icon: 'valignbottom', title: '아래쪽 맞춤', cmd: () => E.setVAlign('bottom') },
                { t: 'btn', id: 'wrap', icon: 'wrap', title: '텍스트 줄 바꿈', cmd: () => { const on = !E.activeStyle().wrap; E.applyStyle({ wrap: on ? 1 : undefined }, { autoRow: true }); } },
              ] },
              { t: 'row', items: [
                { t: 'btn', id: 'alignleft', icon: 'alignleft', title: '왼쪽 맞춤', cmd: () => E.setAlign('left') },
                { t: 'btn', id: 'aligncenter', icon: 'aligncenter', title: '가운데 맞춤', cmd: () => E.setAlign('center') },
                { t: 'btn', id: 'alignright', icon: 'alignright', title: '오른쪽 맞춤', cmd: () => E.setAlign('right') },
                { t: 'split', id: 'merge', icon: 'merge', title: '병합하고 가운데 맞춤', cmd: () => (E.sh.mergeAt(E.sel.ar, E.sel.ac) ? E.merge('unmerge') : E.merge('center')), menu: [{ label: '병합하고 가운데 맞춤', value: 'center' }, { label: '전체 병합 (행별로)', value: 'across' }, { label: '셀 병합', value: 'merge' }, { label: '셀 분할 (병합 해제)', value: 'unmerge' }], onMenu: (v) => E.merge(v) },
              ] },
            ] }] },
            { label: '표시 형식', items: [{ t: 'col', items: [
              { t: 'row', items: [{ t: 'select', id: 'numfmt', title: '표시 형식', width: 120, options: NUM_FORMATS.map((f) => f.label), onChange: (v) => { const f = NUM_FORMATS.find((x) => x.label === v); if (f) E.setNumFmt(f.nf); } }] },
              { t: 'row', items: [
                { t: 'btn', icon: 'currency', title: '통화 (₩)', cmd: () => E.setNumFmt('"₩"#,##0') },
                { t: 'btn', icon: 'percent', title: '백분율', cmd: () => E.setNumFmt('0%') },
                { t: 'btn', icon: 'comma', title: '쉼표 스타일 (#,##0)', cmd: () => E.setNumFmt('#,##0') },
                { t: 'btn', icon: 'decinc', title: '자릿수 늘림', cmd: () => E.changeDecimals(1) },
                { t: 'btn', icon: 'decdec', title: '자릿수 줄임', cmd: () => E.changeDecimals(-1) },
              ] },
            ] }] },
            { label: '스타일', items: [
              { t: 'big', icon: 'condformat', label: '조건부 서식', menu: cfMenu, onMenu: runCF },
              { t: 'big', icon: 'table', label: '표 서식', menu: [{ label: '파랑', value: '#4472c4', swatch: '#4472c4' }, { label: '주황', value: '#ed7d31', swatch: '#ed7d31' }, { label: '초록', value: '#70ad47', swatch: '#70ad47' }, { label: '회색', value: '#7f7f7f', swatch: '#7f7f7f' }, { label: '남색', value: '#1f3864', swatch: '#1f3864' }], onMenu: (v) => E.tableStyle(v) },
            ] },
            { label: '셀', items: [{ t: 'col', items: [
              { t: 'btn', icon: 'insrow', label: '삽입', menu: [{ label: '행 삽입 (위)', value: 'r' }, { label: '행 삽입 (아래)', value: 'rb' }, { label: '열 삽입 (왼쪽)', value: 'c' }, { label: '열 삽입 (오른쪽)', value: 'cr' }, { label: '시트 삽입', value: 's' }], onMenu: (v) => ({ r: () => E.insertRows(), rb: () => E.insertRows(false), c: () => E.insertCols(), cr: () => E.insertCols(false), s: () => E.addSheet(E.si) }[v]()) },
              { t: 'btn', icon: 'delrow', label: '삭제', menu: [{ label: '행 삭제', value: 'r' }, { label: '열 삭제', value: 'c' }, { label: '시트 삭제', value: 's' }], onMenu: (v) => ({ r: () => E.deleteRows(), c: () => E.deleteCols(), s: () => E.deleteSheet(E.si) }[v]()) },
              { t: 'btn', icon: 'settings', label: '서식', menu: [{ label: '행 높이…', value: 'rh' }, { label: '행 높이 자동 맞춤', value: 'rf' }, { label: '열 너비…', value: 'cw' }, { label: '열 너비 자동 맞춤', value: 'cf' }, { sep: true }, { label: '행 숨기기', value: 'hr' }, { label: '행 숨기기 취소', value: 'ur' }, { label: '열 숨기기', value: 'hc' }, { label: '열 숨기기 취소', value: 'uc' }, { sep: true }, { label: '시트 이름 바꾸기', value: 'rn' }, { label: '셀 서식… (Ctrl+1)', value: 'fmt' }], onMenu: (v) => ({ rh: () => E.sizeDialog('row'), rf: () => E.autoFitRows(range(E.sel.r1, Math.min(E.sel.r2, E.sh.extent().rows))), cw: () => E.sizeDialog('col'), cf: () => E.autoFitCols(range(E.sel.c1, Math.min(E.sel.c2, E.sh.extent().cols + 1))), hr: () => E.hideRowsCols('row', true), ur: () => E.hideRowsCols('row', false), hc: () => E.hideRowsCols('col', true), uc: () => E.hideRowsCols('col', false), rn: () => E.renameSheet(E.si), fmt: () => E.formatDialog() }[v]()) },
            ] }] },
            { label: '편집', items: [{ t: 'col', items: [
              { t: 'split', icon: 'sum', label: '자동 합계', cmd: () => E.autoSum('SUM'), menu: [{ label: '합계', value: 'SUM' }, { label: '평균', value: 'AVERAGE' }, { label: '숫자 개수', value: 'COUNT' }, { label: '최대값', value: 'MAX' }, { label: '최소값', value: 'MIN' }], onMenu: (v) => E.autoSum(v) },
              { t: 'btn', icon: 'eraser', label: '지우기', menu: [{ label: '모두 지우기', value: 'all' }, { label: '서식 지우기', value: 'formats' }, { label: '내용 지우기', value: 'contents' }], onMenu: (v) => E.clearSel(v) },
              { t: 'btn', icon: 'sort', label: '정렬·필터', menu: sortMenu, onMenu: runSort },
            ] }, { t: 'col', items: [
              { t: 'btn', icon: 'find', label: '찾기', cmd: () => OL.app.openFind(false) },
              { t: 'btn', icon: 'replace', label: '바꾸기', cmd: () => OL.app.openFind(true) },
              { t: 'btn', icon: 'insrow', label: '채우기', menu: [{ label: '아래로 (Ctrl+D)', value: 'down' }, { label: '오른쪽으로 (Ctrl+R)', value: 'right' }], onMenu: (v) => E.fillDir(v) },
            ] }] },
          ],
        },
        {
          id: 'insert', label: '삽입', groups: [
            { label: '표', items: [{ t: 'big', icon: 'table', label: '표 서식', title: '선택 범위를 머리글·줄무늬가 있는 표로 꾸밉니다', cmd: () => E.tableStyle('#4472c4') }] },
            { label: '차트', items: [
              { t: 'big', icon: 'chart', label: '세로 막대형', cmd: () => E.insertChart('col') },
              { t: 'col', items: [{ t: 'btn', icon: 'chart', label: '꺾은선형', cmd: () => E.insertChart('line') }, { t: 'btn', icon: 'ellipse', label: '원형', cmd: () => E.insertChart('pie') }, { t: 'btn', icon: 'more', label: '다른 차트', menu: CHART_TYPES, onMenu: (v) => E.insertChart(v) }] },
            ] },
            { label: '그림', items: [{ t: 'big', icon: 'image', label: '그림', cmd: () => E.insertImage() }] },
            { label: '링크·메모', items: [{ t: 'big', icon: 'link', label: '링크', cmd: () => E.editLink() }, { t: 'big', icon: 'notes', label: '메모', cmd: () => E.editNote() }] },
            { label: '기호', items: [{ t: 'col', items: [{ t: 'btn', icon: 'date', label: '오늘 날짜', title: 'Ctrl+;', cmd: () => E.tx(() => E.setInput(E.sel.ar, E.sel.ac, OL.today())) }, { t: 'btn', icon: 'fx', label: '함수', cmd: () => E.functionDialog() }] }] },
          ],
        },
        {
          id: 'formula', label: '수식', groups: [
            { label: '함수 라이브러리', items: [
              { t: 'big', icon: 'fx', label: '함수 삽입', cmd: () => E.functionDialog() },
              { t: 'big', icon: 'sum', label: '자동 합계', menu: [{ label: '합계', value: 'SUM' }, { label: '평균', value: 'AVERAGE' }, { label: '숫자 개수', value: 'COUNT' }, { label: '최대값', value: 'MAX' }, { label: '최소값', value: 'MIN' }], onMenu: (v) => E.autoSum(v) },
              { t: 'col', items: [{ t: 'btn', icon: 'function', label: '자주 쓰는', menu: fnMenu('자주 쓰는 함수'), onMenu: insertFn }, { t: 'btn', icon: 'function', label: '논리', menu: fnMenu('논리'), onMenu: insertFn }, { t: 'btn', icon: 'function', label: '텍스트', menu: fnMenu('텍스트'), onMenu: insertFn }] },
              { t: 'col', items: [{ t: 'btn', icon: 'function', label: '날짜·시간', menu: fnMenu('날짜·시간'), onMenu: insertFn }, { t: 'btn', icon: 'function', label: '찾기·참조', menu: fnMenu('찾기·참조'), onMenu: insertFn }, { t: 'btn', icon: 'function', label: '수학·통계', menu: fnMenu('수학·통계'), onMenu: insertFn }] },
            ] },
            { label: '계산', items: [{ t: 'big', icon: 'recover', label: '지금 계산', title: 'F9', cmd: () => { E.recalc(); E.renderSoon(); OL.toast('다시 계산했습니다.', { ms: 1200 }); } }] },
          ],
        },
        {
          id: 'data', label: '데이터', groups: [
            { label: '정렬 및 필터', items: [
              { t: 'col', items: [{ t: 'btn', icon: 'sortasc', label: '오름차순', cmd: () => E.quickSort(false) }, { t: 'btn', icon: 'sortdesc', label: '내림차순', cmd: () => E.quickSort(true) }] },
              { t: 'big', icon: 'sort', label: '정렬', cmd: () => E.sortDialog() },
              { t: 'big', id: 'filter', icon: 'filter', label: '필터', cmd: () => E.toggleFilter() },
              { t: 'col', items: [{ t: 'btn', icon: 'eraser', label: '지우기', cmd: () => E.clearFilters() }, { t: 'btn', icon: 'recover', label: '다시 적용', cmd: () => E.reapplyFilter() }] },
            ] },
            { label: '데이터 도구', items: [
              { t: 'big', icon: 'dedupe', label: '중복 제거', cmd: () => E.removeDuplicates() },
              { t: 'big', icon: 'chevdown', label: '드롭다운 목록', title: '데이터 유효성 — 셀에 선택 목록 만들기', cmd: () => E.dvDialog() },
            ] },
            { label: '내보내기', items: [{ t: 'big', icon: 'save', label: 'CSV로 저장', title: '현재 시트를 CSV(UTF-8)로 저장', cmd: () => OL.app.exportAs(E.tab, 'csv') }] },
          ],
        },
        {
          id: 'view', label: '보기', groups: [
            { label: '창', items: [{ t: 'big', icon: 'freeze', label: '틀 고정', menu: [{ label: '틀 고정 (현재 셀 기준)', value: 'cell' }, { label: '첫 행 고정', value: 'row' }, { label: '첫 열 고정', value: 'col' }, { label: '틀 고정 취소', value: 'none' }], onMenu: (v) => E.setFreeze(v) }] },
            { label: '표시', items: [{ t: 'big', id: 'grid', icon: 'grid', label: '눈금선', cmd: () => E.tx(() => { E.sh.showGrid = !E.sh.showGrid; }, true) }] },
            { label: '확대/축소', items: [{ t: 'big', icon: 'zoomin', label: '100%', cmd: () => { E.setZoom(1); OL.emit('status'); } }, { t: 'big', icon: 'autofit', label: '선택 영역 확대', cmd: () => { const b = E.selBounds(); const g = E.geo(); const w = g.colX[Math.min(b.c2 + 1, E.VC)] - g.colX[b.c1], hh = g.rowY[Math.min(b.r2 + 1, E.VR)] - g.rowY[b.r1]; E.setZoom(Math.min((E.canvas.clientWidth - 60) / w, (E.canvas.clientHeight - 40) / hh)); E.scrollTo(b.r1, b.c1); OL.emit('status'); } }] },
          ],
        },
        {
          id: 'link', label: '연계', cls: 'accent', groups: [
            { label: '선택 범위 보내기', items: [
              { t: 'big', icon: 'sendword', label: '문서로', title: '선택한 범위를 표로 만들어 문서(Word)에 넣습니다', cmd: () => OL.bridge.excelToWord(E) },
              { t: 'big', icon: 'sendppt', label: '슬라이드로', title: '선택한 범위를 표로 만들어 슬라이드에 넣습니다', cmd: () => OL.bridge.excelToPpt(E) },
            ] },
            { label: '차트 보내기', items: [
              { t: 'big', id: 'objsel', icon: 'chart', label: '차트를 문서로', title: '선택한 차트를 그림으로 문서에 넣습니다', cmd: async () => { const ob = E.selObj && E.findObj(E.selObj); if (!ob) return OL.toast('먼저 차트를 클릭해 선택하세요.', 'warn'); const b = ob.type ? await E.chartPNG(ob, E.sh) : ob.bytes; OL.bridge.sendImage(b, ob.mime || 'image/png', ob.w, ob.h, 'word'); } },
              { t: 'big', id: 'objsel', icon: 'chart', label: '차트를 슬라이드로', cmd: async () => { const ob = E.selObj && E.findObj(E.selObj); if (!ob) return OL.toast('먼저 차트를 클릭해 선택하세요.', 'warn'); const b = ob.type ? await E.chartPNG(ob, E.sh) : ob.bytes; OL.bridge.sendImage(b, ob.mime || 'image/png', ob.w, ob.h, 'ppt'); } },
            ] },
          ],
        },
      ],
    };
  };
  OL.xlTextWidth = (t, font) => { const c = (OL.xlTextWidth._c = OL.xlTextWidth._c || document.createElement('canvas').getContext('2d')); c.font = font; return c.measureText(t).width; };
  OL.xlNumFormats = NUM_FORMATS;
  OL.xlChartTypes = CHART_TYPES;
})();
