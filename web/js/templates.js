/* 오피스 라이트 — 업무 서식 템플릿 */
(function () {
  'use strict';
  const OL = window.OL;
  const MM = 96 / 25.4;
  const B = 'border:1px solid #000000';
  const TH = `${B};background-color:#dbe5f1`;
  const today = () => OL.today();

  /* ---------- thumbnails ---------- */
  function docThumb(accent, kind) {
    let s = `<svg viewBox="0 0 120 150" xmlns="http://www.w3.org/2000/svg"><rect x="0.5" y="0.5" width="119" height="149" rx="3" fill="#fff" stroke="#d0d5dd"/>`;
    s += `<rect x="34" y="12" width="52" height="6" rx="2" fill="${accent}"/>`;
    if (kind === 'table') { s += `<rect x="12" y="26" width="96" height="26" fill="none" stroke="#98a2b3" stroke-width=".8"/>`; for (let i = 1; i < 3; i++) s += `<line x1="12" x2="108" y1="${26 + i * 8.7}" y2="${26 + i * 8.7}" stroke="#98a2b3" stroke-width=".6"/>`; s += `<rect x="12" y="26" width="22" height="26" fill="${accent}" opacity=".15"/>`; }
    const y0 = kind === 'table' ? 60 : 28;
    for (let i = 0; i < 9; i++) { const y = y0 + i * 9; if (y > 140) break; s += i % 4 === 0 ? `<rect x="12" y="${y}" width="40" height="4" rx="1" fill="${accent}" opacity=".7"/>` : `<rect x="12" y="${y}" width="${70 + ((i * 13) % 26)}" height="3" rx="1" fill="#d0d5dd"/>`; }
    return s + '</svg>';
  }
  function sheetThumb(accent) {
    let s = `<svg viewBox="0 0 120 150" xmlns="http://www.w3.org/2000/svg"><rect x="0.5" y="0.5" width="119" height="149" rx="3" fill="#fff" stroke="#d0d5dd"/><rect x="10" y="12" width="60" height="7" rx="2" fill="${accent}"/>`;
    s += `<rect x="10" y="28" width="100" height="10" fill="${accent}"/>`;
    for (let r = 0; r < 9; r++) { const y = 38 + r * 10; s += `<rect x="10" y="${y}" width="100" height="10" fill="${r % 2 ? '#fff' : OL.shade(accent, 0.85)}" stroke="#d0d5dd" stroke-width=".5"/>`; }
    [35, 60, 85].forEach((x) => (s += `<line x1="${x}" x2="${x}" y1="28" y2="128" stroke="#d0d5dd" stroke-width=".5"/>`));
    return s + '</svg>';
  }
  function slideThumb(accent, bg) {
    return `<svg viewBox="0 0 160 100" xmlns="http://www.w3.org/2000/svg"><rect x="0.5" y="0.5" width="159" height="99" rx="3" fill="${bg || '#fff'}" stroke="#d0d5dd"/><rect x="0" y="0" width="160" height="6" fill="${accent}"/><rect x="18" y="30" width="90" height="10" rx="2" fill="${bg === '#1f2a44' ? '#fff' : '#1f2937'}"/><rect x="18" y="48" width="60" height="5" rx="2" fill="${accent}" opacity=".8"/><rect x="118" y="58" width="26" height="26" rx="4" fill="${accent}" opacity=".35"/></svg>`;
  }

  /* ---------- word templates ---------- */
  function cellRow(cells) { return '<tr>' + cells.map((c) => `<td style="${c.h ? TH : B}${c.w ? `;width:${c.w}` : ''}"${c.cs ? ` colspan="${c.cs}"` : ''}><p${c.h || c.center ? ' style="text-align:center"' : ''}>${c.h ? '<b>' + c.t + '</b>' : c.t || '<br>'}</p></td>`).join('') + '</tr>'; }
  function table(rows, width) { return `<table style="border-collapse:collapse;width:${width || '100%'}"><tbody>${rows.map(cellRow).join('')}</tbody></table>`; }
  function setWord(ed, html, o = {}) {
    ed.body.innerHTML = html;
    if (o.header != null) { ed.headerEl.innerHTML = `<p style="text-align:right"><span style="font-size:9pt;color:#7f7f7f">${o.header}</span></p>`; ed.hf.header = true; }
    if (o.pageNum) ed.hf.pageNum = { pos: 'bottom', align: 'center', fmt: o.pageNum };
    if (o.margins) { ed.page.mt = o.margins[0] * MM; ed.page.mr = o.margins[1] * MM; ed.page.mb = o.margins[2] * MM; ed.page.ml = o.margins[3] * MM; }
    ed.applyPage();
    ed.resetUndo();
  }
  const WORD = [
    {
      id: 'minutes', name: '회의록', desc: '회의 정보·안건·논의·결정·할 일', color: '#2f5fb3', kind: 'table',
      build(ed) {
        setWord(ed, `<h1 style="text-align:center">회 의 록</h1>` + table([
          [{ t: '회의명', h: 1, w: '16%' }, { t: '', cs: 3 }],
          [{ t: '일 시', h: 1 }, { t: today() + ' 10:00 ~ 11:00' }, { t: '장 소', h: 1, w: '16%' }, { t: '' }],
          [{ t: '참석자', h: 1 }, { t: '', cs: 3 }],
          [{ t: '작성자', h: 1 }, { t: '' }, { t: '작성일', h: 1 }, { t: today() }],
        ]) + `<h2>1. 회의 안건</h2><ol><li>(안건 1)</li><li>(안건 2)</li></ol><h2>2. 논의 내용</h2><ul><li>(안건 1) 논의 내용을 적습니다.</li><li>(안건 2) 논의 내용을 적습니다.</li></ul><h2>3. 결정 사항</h2><ul><li>(결정된 내용)</li></ul><h2>4. 향후 할 일</h2>` + table([
          [{ t: '할 일', h: 1, w: '46%' }, { t: '담당', h: 1, w: '18%' }, { t: '기한', h: 1, w: '18%' }, { t: '비고', h: 1 }],
          [{ t: '' }, { t: '' }, { t: '' }, { t: '' }], [{ t: '' }, { t: '' }, { t: '' }, { t: '' }], [{ t: '' }, { t: '' }, { t: '' }, { t: '' }],
        ]) + '<p><br></p><p>※ 다음 회의: </p>', { pageNum: '-n-' });
      },
    },
    {
      id: 'weekly', name: '주간 업무 보고서', desc: '실적·진행 현황·계획·이슈', color: '#1e7b4d', kind: 'table',
      build(ed) {
        setWord(ed, `<h1 style="text-align:center">주간 업무 보고서</h1>` + table([
          [{ t: '부 서', h: 1, w: '16%' }, { t: '' }, { t: '작성자', h: 1, w: '16%' }, { t: '' }],
          [{ t: '보고 기간', h: 1 }, { t: `${today()} ~ `, cs: 3 }],
        ]) + `<h2>1. 금주 주요 실적</h2>` + table([
          [{ t: '업무', h: 1, w: '30%' }, { t: '진행 내용', h: 1, w: '44%' }, { t: '진행률', h: 1, w: '12%' }, { t: '비고', h: 1 }],
          [{ t: '' }, { t: '' }, { t: '%', center: 1 }, { t: '' }], [{ t: '' }, { t: '' }, { t: '%', center: 1 }, { t: '' }], [{ t: '' }, { t: '' }, { t: '%', center: 1 }, { t: '' }],
        ]) + `<h2>2. 차주 업무 계획</h2><ul><li>(계획 1)</li><li>(계획 2)</li></ul><h2>3. 이슈 및 건의 사항</h2><ul><li>(없음)</li></ul>`, { header: '주간 업무 보고', pageNum: 'n/N' });
      },
    },
    {
      id: 'official', name: '기안문 (공문)', desc: '수신·제목·본문·붙임·결재란', color: '#7c3aed',
      build(ed) {
        setWord(ed, `<p style="text-align:center"><span style="font-size:20pt"><b>기 관 명</b></span></p><hr>
<p><b>수신</b>&nbsp;&nbsp;(수신자)</p><p><b>(경유)</b></p><p><b>제목</b>&nbsp;&nbsp;(제목을 입력하세요)</p><hr>
<p>1. 관련: (관련 근거 문서 번호, 일자)</p><p>2. 위 호와 관련하여 (본문 내용을 입력하세요).</p><p style="margin-left:18pt">가. (세부 내용)</p><p style="margin-left:18pt">나. (세부 내용)</p><p><br></p>
<p><b>붙임</b>&nbsp;&nbsp;1. (붙임 문서명) 1부.&nbsp;&nbsp;끝.</p><p><br></p><p><br></p>
<p style="text-align:center"><span style="font-size:18pt"><b>기 관 장</b></span></p><p><br></p>` + table([
          [{ t: '기안자', h: 1 }, { t: '검토자', h: 1 }, { t: '결재권자', h: 1 }],
          [{ t: '<br><br>', center: 1 }, { t: '', center: 1 }, { t: '', center: 1 }],
        ], '60%').replace('<table style="border-collapse:collapse;width:60%">', '<table style="border-collapse:collapse;width:60%;margin-left:auto">') + `<p><br></p><p><span style="font-size:9pt">시행 (부서명)-(번호) (${today()})&nbsp;&nbsp;&nbsp;접수 (    )</span></p><p><span style="font-size:9pt">우 (우편번호) (주소) / 전화 (    ) / 전송 (    ) / (이메일) / 공개</span></p>`, { margins: [30, 20, 15, 20] });
      },
    },
    {
      id: 'trip', name: '출장 보고서', desc: '출장 개요·일정별 활동·성과·경비', color: '#c2410c', kind: 'table',
      build(ed) {
        setWord(ed, `<h1 style="text-align:center">출장 보고서</h1>` + table([
          [{ t: '출장자', h: 1, w: '16%' }, { t: '' }, { t: '소 속', h: 1, w: '16%' }, { t: '' }],
          [{ t: '출장 기간', h: 1 }, { t: `${today()} ~ `, cs: 3 }],
          [{ t: '출장지', h: 1 }, { t: '', cs: 3 }],
          [{ t: '출장 목적', h: 1 }, { t: '', cs: 3 }],
        ]) + '<h2>1. 일정별 주요 활동</h2>' + table([
          [{ t: '일자', h: 1, w: '18%' }, { t: '방문처', h: 1, w: '24%' }, { t: '활동 내용', h: 1 }],
          [{ t: '' }, { t: '' }, { t: '' }], [{ t: '' }, { t: '' }, { t: '' }],
        ]) + '<h2>2. 출장 결과 및 성과</h2><ul><li>(성과 1)</li><li>(후속 조치)</li></ul><h2>3. 경비 내역</h2>' + table([
          [{ t: '항목', h: 1, w: '30%' }, { t: '금액(원)', h: 1, w: '25%' }, { t: '비고', h: 1 }],
          [{ t: '교통비' }, { t: '' }, { t: '' }], [{ t: '숙박비' }, { t: '' }, { t: '' }], [{ t: '식비' }, { t: '' }, { t: '' }], [{ t: '<b>합계</b>' }, { t: '' }, { t: '' }],
        ]) + '<p><br></p><p>붙임: 영수증 사본 1부. 끝.</p>', { pageNum: 'n' });
      },
    },
  ];

  /* ---------- excel templates ---------- */
  function XL(ed) {
    const F = OL.F;
    const api = {
      v(a, val, st) { const p = F.parseAddr(a); ed.setInput(p.r, p.c, String(val), 0); if (st) api.s(a, st); return api; },
      s(rng, st) { const p = F.parseRangeAddr(rng); for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) { const cell = ed.sh.get(r, c) || {}; ed.sh.setRaw(r, c, Object.assign({}, cell, { s: OL.xl.patchStyle(cell.s, st) })); } return api; },
      box(rng, col) { const p = F.parseRangeAddr(rng); const b = 'thin ' + (col || '#7f7f7f'); for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) { const cell = ed.sh.get(r, c) || {}; ed.sh.setRaw(r, c, Object.assign({}, cell, { s: OL.xl.patchStyle(cell.s, { bt: b, bb: b, bl: b, br: b }) })); } return api; },
      m(rng) { ed.sh.merges.push(F.parseRangeAddr(rng)); return api; },
      w(col, px) { ed.sh.colW.set(F.colIndex(col), px); return api; },
      hgt(row, px) { ed.sh.rowH.set(row - 1, px); return api; },
      dv(rng, list) { const p = F.parseRangeAddr(rng); for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) ed.sh.dv.set(r * OL.xl.KC + c, { list }); return api; },
      cf(rng, type, v1, style, extra) { ed.sh.cf.push(Object.assign({ id: OL.uid('cf'), range: F.parseRangeAddr(rng), type, v1, style }, extra || {})); return api; },
    };
    return api;
  }
  function finishXL(ed) { ed.invalidateGeo(); ed.recalc(); ed.renderTabs(); ed.syncObjects(); ed.renderSoon(); ed.undoStack = []; }
  const NAVY = '#1f3864', LIGHT = '#dbe5f1';
  const EXCEL = [
    {
      id: 'quote', name: '견적서', desc: '품목·수량·단가 자동 계산, 부가세·합계', color: NAVY,
      build(ed) {
        ed.sh.name = '견적서';
        const x = XL(ed);
        ['A', 'B', 'C', 'D', 'E', 'F'].forEach((c, i) => x.w(c, [44, 200, 110, 70, 110, 130][i]));
        x.v('A1', '견 적 서', { size: 22, b: 1, h: 'center', v: 'middle' }).m('A1:F1').hgt(1, 48);
        x.v('A3', '견적일자', { b: 1, fill: LIGHT }).m('A3:B3').v('C3', today()).m('C3:D3');
        x.v('A4', '유효기간', { b: 1, fill: LIGHT }).m('A4:B4').v('C4', '견적일로부터 30일').m('C4:D4');
        x.v('A5', '수   신', { b: 1, fill: LIGHT }).m('A5:B5').v('C5', '(고객사) 귀하').m('C5:D5');
        x.v('E3', '상호', { b: 1, fill: LIGHT }).v('F3', '(우리 회사)').v('E4', '대표자', { b: 1, fill: LIGHT }).v('F4', '').v('E5', '연락처', { b: 1, fill: LIGHT }).v('F5', '');
        x.box('A3:F5');
        x.v('A7', '합계 금액 (부가세 포함)', { b: 1, size: 12, fill: NAVY, color: '#ffffff', h: 'center', v: 'middle' }).m('A7:C7').hgt(7, 30);
        x.v('D7', '=F23', { b: 1, size: 14, nf: '"₩"#,##0', h: 'center', v: 'middle', fill: '#fff2cc' }).m('D7:F7').box('A7:F7', NAVY);
        ['No', '품명', '규격', '수량', '단가', '금액'].forEach((t, i) => x.v('ABCDEF'[i] + '9', t, { b: 1, fill: NAVY, color: '#ffffff', h: 'center' }));
        for (let r = 10; r <= 20; r++) { x.v('A' + r, r - 9, { h: 'center' }); x.v('F' + r, `=IF(D${r}="","",D${r}*E${r})`, { nf: '#,##0' }); x.s(`D${r}:E${r}`, { nf: '#,##0' }); }
        x.v('B10', '(품목명)').v('C10', 'EA').v('D10', '1').v('E10', '100000');
        x.box('A9:F20');
        x.v('E21', '공급가액', { b: 1, fill: LIGHT, h: 'center' }).v('F21', '=SUM(F10:F20)', { nf: '#,##0' });
        x.v('E22', '부가세(10%)', { b: 1, fill: LIGHT, h: 'center' }).v('F22', '=ROUND(F21*0.1,0)', { nf: '#,##0' });
        x.v('E23', '합계', { b: 1, fill: '#fff2cc', h: 'center' }).v('F23', '=F21+F22', { nf: '#,##0', b: 1 });
        x.box('E21:F23');
        x.v('A25', '※ 비고: 위와 같이 견적합니다.', { color: '#595959' });
        finishXL(ed);
      },
    },
    {
      id: 'todo', name: '업무 일지·할 일 관리', desc: '상태·우선순위 드롭다운, 완료 색 표시, 필터', color: '#1e7b4d',
      build(ed) {
        ed.sh.name = '업무 일지';
        const x = XL(ed);
        const head = ['날짜', '업무', '담당', '우선순위', '상태', '마감일', '비고'];
        [96, 260, 80, 80, 80, 96, 200].forEach((w, i) => x.w('ABCDEFG'[i], w));
        x.v('A1', '업무 일지', { size: 18, b: 1 }).hgt(1, 34);
        head.forEach((t, i) => x.v('ABCDEFG'[i] + '3', t, { b: 1, fill: '#1e7b4d', color: '#ffffff', h: 'center' }));
        const rows = [[today(), '(업무 내용)', '(이름)', '높음', '진행 중', today(), ''], [today(), '', '', '보통', '대기', '', ''], [today(), '', '', '낮음', '완료', '', '']];
        rows.forEach((r, i) => r.forEach((v, j) => { if (v) x.v('ABCDEFG'[j] + (4 + i), v); }));
        x.s('A4:A40', { nf: 'yyyy-mm-dd', h: 'center' }).s('F4:F40', { nf: 'yyyy-mm-dd', h: 'center' }).s('C4:E40', { h: 'center' });
        x.box('A3:G40', '#bfbfbf');
        x.dv('D4:D40', ['높음', '보통', '낮음']).dv('E4:E40', ['대기', '진행 중', '완료', '보류']);
        x.cf('E4:E40', 'eq', '완료', { fill: '#c6efce', color: '#006100' }).cf('E4:E40', 'eq', '보류', { fill: '#ffeb9c', color: '#9c5700' }).cf('D4:D40', 'eq', '높음', { color: '#c00000', b: 1 });
        ed.sh.freeze = { r: 3, c: 0 };
        ed.sh.filter = { r1: 2, c1: 0, r2: 39, c2: 6, crit: {} };
        finishXL(ed);
      },
    },
    {
      id: 'expense', name: '경비 정산서', desc: '구분 드롭다운, 구분별 합계(SUMIF), 원형 차트', color: '#c2410c',
      build(ed) {
        ed.sh.name = '경비 정산';
        const x = XL(ed);
        [96, 96, 240, 110, 96, 160, 24, 96, 110].forEach((w, i) => x.w('ABCDEFGHI'[i], w));
        x.v('A1', '경비 정산서', { size: 18, b: 1 }).hgt(1, 34);
        x.v('A2', '작성자: (이름)    소속: (부서)    정산 기간: ' + today().slice(0, 7), { color: '#595959' });
        ['일자', '구분', '내용', '금액', '결제수단', '비고'].forEach((t, i) => x.v('ABCDEF'[i] + '4', t, { b: 1, fill: '#c2410c', color: '#ffffff', h: 'center' }));
        const data = [['교통비', 'KTX 왕복', 118000, '법인카드'], ['식대', '고객 미팅 점심', 64000, '법인카드'], ['숙박비', '호텔 1박', 98000, '법인카드'], ['교통비', '택시', 15400, '개인카드'], ['사무용품', '프린터 토너', 45000, '법인카드']];
        data.forEach((d, i) => { const r = 5 + i; x.v('A' + r, today()).v('B' + r, d[0]).v('C' + r, d[1]).v('D' + r, d[2]).v('E' + r, d[3]); });
        x.s('A5:A24', { nf: 'yyyy-mm-dd', h: 'center' }).s('D5:D24', { nf: '#,##0' }).s('B5:B24', { h: 'center' }).s('E5:E24', { h: 'center' });
        x.dv('B5:B24', ['교통비', '식대', '숙박비', '사무용품', '접대비', '기타']).dv('E5:E24', ['법인카드', '개인카드', '현금', '계좌이체']);
        x.v('C25', '합계', { b: 1, h: 'center', fill: '#fbe5d6' }).v('D25', '=SUM(D5:D24)', { b: 1, nf: '#,##0', fill: '#fbe5d6' });
        x.box('A4:F25', '#bfbfbf');
        x.v('H4', '구분', { b: 1, fill: '#7f7f7f', color: '#ffffff', h: 'center' }).v('I4', '합계', { b: 1, fill: '#7f7f7f', color: '#ffffff', h: 'center' });
        ['교통비', '식대', '숙박비', '사무용품', '접대비', '기타'].forEach((k, i) => { x.v('H' + (5 + i), k, { h: 'center' }).v('I' + (5 + i), `=SUMIF($B$5:$B$24,H${5 + i},$D$5:$D$24)`, { nf: '#,##0' }); });
        x.box('H4:I10', '#bfbfbf');
        ed.sh.charts.push({ id: OL.uid('ch'), type: 'pie', title: '구분별 경비', range: OL.F.parseRangeAddr('H4:I10'), r: 11, c: 7, dx: 0, dy: 10, w: 330, h: 240, legend: 'right' });
        ed.sh.freeze = { r: 4, c: 0 };
        finishXL(ed);
      },
    },
    {
      id: 'monthly', name: '월별 실적표', desc: '목표·실적·달성률, 데이터 막대와 차트', color: '#2f5fb3',
      build(ed) {
        ed.sh.name = '월별 실적';
        const x = XL(ed);
        [70, 110, 110, 90, 110].forEach((w, i) => x.w('ABCDE'[i], w));
        x.v('A1', '월별 실적표 (' + new Date().getFullYear() + ')', { size: 18, b: 1 }).hgt(1, 34);
        ['월', '목표', '실적', '달성률', '전월 대비'].forEach((t, i) => x.v('ABCDE'[i] + '3', t, { b: 1, fill: '#2f5fb3', color: '#ffffff', h: 'center' }));
        const goal = [100, 100, 110, 110, 120, 120, 120, 130, 130, 140, 140, 150], act = [92, 105, 108, 121, 115, 131, 0, 0, 0, 0, 0, 0];
        for (let m = 1; m <= 12; m++) {
          const r = 3 + m;
          x.v('A' + r, m + '월', { h: 'center' }).v('B' + r, goal[m - 1] * 100000, { nf: '#,##0' });
          if (act[m - 1]) x.v('C' + r, act[m - 1] * 100000, { nf: '#,##0' }); else x.s('C' + r, { nf: '#,##0' });
          x.v('D' + r, `=IF(C${r}="","",C${r}/B${r})`, { nf: '0.0%', h: 'center' });
          if (m > 1) x.v('E' + r, `=IF(OR(C${r}="",C${r - 1}=""),"",C${r}-C${r - 1})`, { nf: '#,##0;[Red]-#,##0' });
        }
        x.v('A16', '합계', { b: 1, h: 'center', fill: LIGHT }).v('B16', '=SUM(B4:B15)', { b: 1, nf: '#,##0', fill: LIGHT }).v('C16', '=SUM(C4:C15)', { b: 1, nf: '#,##0', fill: LIGHT }).v('D16', '=C16/SUMIF(C4:C15,"<>",B4:B15)', { b: 1, nf: '0.0%', h: 'center', fill: LIGHT }).s('E16', { fill: LIGHT });
        x.box('A3:E16', '#bfbfbf');
        x.cf('D4:D15', 'bar', null, null, { color: '#5b9bd5' }).cf('D4:D15', 'lt', 1, { color: '#c00000' });
        ed.sh.charts.push({ id: OL.uid('ch'), type: 'col', title: '목표 대비 실적', range: OL.F.parseRangeAddr('A3:C15'), r: 2, c: 6, dx: 0, dy: 0, w: 520, h: 300, legend: 'bottom' });
        ed.sh.freeze = { r: 3, c: 0 };
        finishXL(ed);
      },
    },
  ];

  /* ---------- ppt templates ---------- */
  function deck(ed, theme, slides) {
    const PP = OL.pp;
    ed.model = PP.newPres(1280, 720);
    ed.model.themeInfo = theme;
    ed.model.theme.accent = [theme.accent].concat(ed.model.theme.accent.slice(1));
    ed.cur = 0;
    slides.forEach((s) => {
      ed.model.slides.push({ id: OL.uid('s'), els: [], notes: s.notes || '', bg: { color: theme.bg } });
      ed.cur = ed.model.slides.length - 1;
      const sl = ed.model.slides[ed.cur];
      sl.els = ed.makeLayout(s.layout);
      const ph = sl.els.filter((e) => e.ph);
      (s.texts || []).forEach((t, i) => {
        const el = ph[i];
        if (!el || t == null) return;
        const base = el.paras[0];
        const ro = Object.assign({}, base.runs[0] || {});
        const lines = Array.isArray(t) ? t : [t];
        el.paras = lines.map((line) => { const lvl = typeof line === 'object' ? line.lvl || 0 : 0; const txt = typeof line === 'object' ? line.t : line; return Object.assign({}, base, { runs: [Object.assign({}, ro, { t: txt, size: lvl ? (ro.size || 20) - 2 : ro.size })], lvl, bullet: base.bullet ? { char: lvl ? '–' : '•' } : undefined }); });
      });
      if (s.extra) s.extra(sl, ed);
    });
    ed.cur = 0;
    ed.sel = [];
    ed._thumbsBuilt = false;
    ed.renderSoon();
  }
  const shapeBox = (x, y, w, h, fill, text, shape, color) => ({ id: OL.uid('e'), type: 'shape', shape: shape || 'roundRect', x, y, w, h, fill, line: null, valign: 'middle', pad: [9.6, 4.8, 9.6, 4.8], paras: [OL.pp.para(text, { align: 'center' }, { size: 20, b: 1, color: color || '#ffffff' })] });
  const PPT = [
    {
      id: 'report', name: '업무 보고', desc: '표지·목차·실적·성과·계획·마무리', color: '#1f2a44', bg: '#1f2a44',
      build(ed) {
        const th = OL.ppRender.THEMES[1];
        deck(ed, th, [
          { layout: 'title', texts: ['2026년 업무 보고', '(부서명) · (이름) · ' + OL.today('long')] },
          { layout: 'content', texts: ['목차', ['추진 실적', '주요 성과', '향후 계획', '건의 사항']] },
          { layout: 'content', texts: ['추진 실적', ['(실적 1) — 핵심 수치와 함께', '(실적 2)', { t: '세부 내용', lvl: 1 }, '(실적 3)']], notes: '실적은 숫자 중심으로 짧게 설명합니다.' },
          { layout: 'two', texts: ['주요 성과', ['정량 성과', { t: '매출/건수 등', lvl: 1 }], ['정성 성과', { t: '프로세스 개선 등', lvl: 1 }]] },
          { layout: 'titleOnly', texts: ['향후 계획'], extra: (sl, e) => { const keep = e.cur; e.cur = e.model.slides.indexOf(sl); e.insertTable(4, 3, [[{ text: '과제' }, { text: '일정' }, { text: '담당' }], [{ text: '(과제 1)' }, { text: '1분기' }, { text: '' }], [{ text: '(과제 2)' }, { text: '2분기' }, { text: '' }], [{ text: '(과제 3)' }, { text: '하반기' }, { text: '' }]]); e.cur = keep; } },
          { layout: 'section', texts: ['감사합니다', '질의응답'] },
        ]);
      },
    },
    {
      id: 'proposal', name: '제안서', desc: '배경·제안 내용(프로세스)·효과·일정·예산', color: '#2563eb', bg: '#eef6ff',
      build(ed) {
        const th = OL.ppRender.THEMES[6];
        deck(ed, th, [
          { layout: 'title', texts: ['(프로젝트명) 제안서', '(제안사) · ' + OL.today('long')] },
          { layout: 'content', texts: ['제안 배경', ['현재 상황과 문제점', '해결이 필요한 이유', '기회 요인']] },
          { layout: 'titleOnly', texts: ['제안 내용'], extra: (sl) => { const y = 300, w = 300, hh = 150; [['1. 현황 분석', 80], ['2. 개선 실행', 490], ['3. 성과 측정', 900]].forEach(([t, x], i) => { sl.els.push(shapeBox(x, y, w, hh, i === 1 ? '#2563eb' : '#0b4a8b', t)); if (i < 2) sl.els.push({ id: OL.uid('e'), type: 'shape', shape: 'rightArrow', x: x + w + 20, y: y + 50, w: 70, h: 50, fill: '#93c5fd', line: null, paras: [OL.pp.para('', { align: 'center' }, { size: 12 })] }); }); } },
          { layout: 'content', texts: ['기대 효과', ['비용 절감', '업무 시간 단축', '고객 만족도 향상']] },
          { layout: 'titleOnly', texts: ['추진 일정 및 예산'], extra: (sl, e) => { const keep = e.cur; e.cur = e.model.slides.indexOf(sl); e.insertTable(4, 3, [[{ text: '단계' }, { text: '기간' }, { text: '예산(만원)' }], [{ text: '분석' }, { text: '1개월' }, { text: '' }], [{ text: '구축' }, { text: '2개월' }, { text: '' }], [{ text: '안정화' }, { text: '1개월' }, { text: '' }]]); e.cur = keep; } },
          { layout: 'section', texts: ['Q&A', '문의: (연락처)'] },
        ]);
      },
    },
    {
      id: 'meeting', name: '회의 안건', desc: '오늘의 안건·안건별 슬라이드·결정 사항', color: '#1e7b4d', bg: '#ffffff',
      build(ed) {
        const th = OL.ppRender.THEMES[3];
        deck(ed, th, [
          { layout: 'title', texts: ['(회의명)', OL.today('long') + ' · (장소)'] },
          { layout: 'content', texts: ['오늘의 안건', ['안건 1: (제목)', '안건 2: (제목)', '안건 3: (제목)']], extra: (sl) => { const b = sl.els[1]; b.paras.forEach((p) => (p.bullet = { num: 'arabicPeriod', start: 1 })); } },
          { layout: 'content', texts: ['안건 1. (제목)', ['현황', '논의 사항', '결정 필요 사항']] },
          { layout: 'compare', texts: ['안건 2. (제목)', '안 A', ['장점', '단점'], '안 B', ['장점', '단점']] },
          { layout: 'content', texts: ['결정 사항 및 할 일', ['(결정 1) — 담당 / 기한', '(결정 2) — 담당 / 기한']] },
        ]);
      },
    },
  ];

  OL.templates = []
    .concat(WORD.map((t) => ({ type: 'word', id: t.id, name: t.name, desc: t.desc, thumb: docThumb(t.color, t.kind), build: async (ed) => t.build(ed) })))
    .concat(EXCEL.map((t) => ({ type: 'excel', id: t.id, name: t.name, desc: t.desc, thumb: sheetThumb(t.color), build: async (ed) => { await OL.need('excel'); t.build(ed); } })))
    .concat(PPT.map((t) => ({ type: 'ppt', id: t.id, name: t.name, desc: t.desc, thumb: slideThumb(t.color, t.bg), build: async (ed) => { t.build(ed); } })));
})();
