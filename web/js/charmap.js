/* 오피스 라이트 — 특수 문자 창
 * KS X 1001(CP949) 기호 영역을 분류별로 보여 준다. 여기 있는 글자는 모두 지식재산처 전자문서(.HLT)에 그대로 저장된다.
 * 분류: 자주 쓰는 문자(명세서용 단위·기호 + 최근 사용), 기호, 전각 영숫자·한글 자모, 선·단위, 원·괄호 문자, 일본 문자, 그리스·러시아·로마
 */
(function () {
  'use strict';
  const OL = (window.OL = window.OL || {});
  const h = OL.h;
  const CATS = [
    { id: 'fav', label: '자주 쓰는 문자' },
    { id: 'sym', label: '기호', rows: [0xa1, 0xa2] },
    { id: 'full', label: '전각 영숫자·한글 자모', rows: [0xa3, 0xa4] },
    { id: 'unit', label: '선·단위', rows: [0xa7, 0xa6] },
    { id: 'circ', label: '원·괄호 문자', rows: [0xa8, 0xa9] },
    { id: 'jp', label: '일본 문자', rows: [0xaa, 0xab] },
    { id: 'gr', label: '그리스·러시아·로마', rows: [0xa5, 0xac] },
  ];
  // 명세서에 자주 쓰는 단위·기호 (모두 CP949에 있는 글자)
  const PATENT = [
    ['단위', '㎛ ㎚ ㎜ ㎝ ㎞ ㎟ ㎠ ㎡ ㎢ ㎣ ㎤ ㎥ ㎕ ㎖ ㎗ ℓ ㎘ ㏄ ㎍ ㎎ ㎏ ㎐ ㎑ ㎒ ㎓ ㎾ ㎽ ㎼ ㎸ ㎹ ㎶ ㎷ ㎃ ㎂ ㎁ ㏀ ㏁ ㎪ ㎫ ㎩ ㎰ ㎱ ㎲ ㎳ ㎧ ㎨ ㏃ ㏖ ㏅ ㏊ ㏈'],
    ['기호', '℃ ° ′ ″ ± × ÷ · ≤ ≥ ≠ ≒ ≡ ∼ ∝ ∞ √ ∫ ∬ ∮ ∑ ∏ ∂ ∇ ∈ ∋ ⊂ ⊃ ∪ ∩ ∧ ∨ ∀ ∃ ∴ ∵ ‰ Å ∠ ⊥ ⌒'],
    ['화살표·도형', '→ ← ↑ ↓ ↔ ↕ ⇒ ⇔ ○ ● ◎ □ ■ △ ▲ ▽ ▼ ◇ ◆ ※ ☆ ★'],
    ['그리스', 'α β γ δ ε ζ η θ ι κ λ μ ν ξ ο π ρ σ τ υ φ χ ψ ω Α Β Γ Δ Θ Λ Π Σ Φ Ψ Ω'],
    ['첨자·번호', '¹ ² ³ ⁴ ⁿ ₁ ₂ ₃ ₄ ½ ⅓ ⅔ ¼ ¾ ① ② ③ ④ ⑤ ⑥ ⑦ ⑧ ⑨ ⑩ ⑪ ⑫ ⑬ ⑭ ⑮ ⑴ ⑵ ⑶ ⑷ ⑸ ⅰ ⅱ ⅲ ⅳ ⅴ Ⅰ Ⅱ Ⅲ Ⅳ Ⅴ'],
    ['괄호', '「 」 『 』 【 】 〔 〕 〈 〉 《 》 ［ ］ ｛ ｝'],
  ];
  const cache = {};
  let dec = null;
  function rowChars(lead) {
    if (cache[lead]) return cache[lead];
    if (!dec) dec = new TextDecoder('euc-kr');
    const out = [];
    const b = new Uint8Array(2);
    for (let t = 0xa1; t <= 0xfe; t++) {
      b[0] = lead; b[1] = t;
      const c = dec.decode(b);
      if (c.length === 1 && c !== '\uFFFD' && c.trim()) out.push(c);
    }
    return (cache[lead] = out);
  }
  function cp949Code(c) {
    if (!dec) dec = new TextDecoder('euc-kr');
    for (let a = 0xa1; a <= 0xac; a++) { const i = rowChars(a).indexOf(c); if (i >= 0) { const b = new Uint8Array([a, 0]); for (let t = 0xa1; t <= 0xfe; t++) { b[1] = t; if (dec.decode(b) === c) return (a.toString(16) + t.toString(16)).toUpperCase(); } } }
    return '';
  }
  const recent = () => { try { return JSON.parse(OL.settings.get('recentChars', '[]')) || []; } catch (e) { return []; } };
  const pushRecent = (c) => { const r = recent().filter((x) => x !== c); r.unshift(c); OL.settings.set('recentChars', JSON.stringify(r.slice(0, 30))); };

  /** open the window; onPick(char) inserts the character (the window stays open for more) */
  function open(onPick, o) {
    o = o || {};
    let cat = OL.settings.get('charmapCat', 'fav');
    const tabs = h('div', { class: 'cm-tabs', role: 'tablist' });
    const grid = h('div', { class: 'cm-grid' });
    const big = h('div', { class: 'cm-big' });
    const info = h('div', { class: 'cm-info' });
    const recentRow = h('div', { class: 'cm-recent' });
    const show = (c) => {
      big.textContent = c || '';
      if (!c) { info.textContent = '글자를 누르면 문서에 들어갑니다.'; return; }
      const u = 'U+' + c.codePointAt(0).toString(16).toUpperCase().padStart(4, '0');
      const k = cp949Code(c);
      info.textContent = `${u}${k ? ' · KS X 1001 ' + k : ''} · HLT에 저장 가능`;
    };
    const btn = (c) => h('button', { class: 'cm-ch', text: c, title: c, onmouseenter: () => show(c), onfocus: () => show(c), onclick: () => { pushRecent(c); onPick(c); drawRecent(); } });
    const drawRecent = () => {
      recentRow.innerHTML = '';
      const r = recent();
      recentRow.appendChild(h('span', { class: 'cm-lbl', text: '최근' }));
      if (!r.length) recentRow.appendChild(h('span', { class: 'cm-empty', text: '아직 없음' }));
      r.forEach((c) => recentRow.appendChild(btn(c)));
    };
    const draw = () => {
      OL.settings.set('charmapCat', cat);
      tabs.querySelectorAll('button').forEach((b) => b.classList.toggle('on', b.dataset.id === cat));
      grid.innerHTML = '';
      const C = CATS.find((x) => x.id === cat) || CATS[0];
      if (C.id === 'fav') {
        PATENT.forEach(([name, list]) => {
          grid.appendChild(h('div', { class: 'cm-sec', text: name }));
          list.split(/\s+/).filter(Boolean).forEach((c) => grid.appendChild(btn(c)));
        });
      } else C.rows.forEach((r) => rowChars(r).forEach((c) => grid.appendChild(btn(c))));
      grid.scrollTop = 0;
    };
    CATS.forEach((c) => tabs.appendChild(h('button', { text: c.label, 'data-id': c.id, role: 'tab', onclick: () => { cat = c.id; draw(); } })));
    const body = h('div', { class: 'charmap' },
      h('div', { class: 'cm-main' }, tabs, grid),
      h('div', { class: 'cm-side' }, big, info, h('div', { class: 'cm-tip', text: o.tip || '이 창의 글자는 모두 KS X 1001(완성형) 글자라 .HLT·.hwpx·.docx 어디에나 그대로 저장됩니다. 화학식·수식의 숫자는 [위 첨자 x²]·[아래 첨자 x₂] 단추나 Ctrl+Shift+= / Ctrl+= 로 올리고 내리세요.' })),
      recentRow);
    draw(); drawRecent(); show('');
    return OL.modal({ title: '특수 문자', body, width: 760, cls: 'cm-modal', buttons: [{ label: '닫기', value: null, primary: true }] });
  }

  OL.charmap = { open, rowChars };
})();
