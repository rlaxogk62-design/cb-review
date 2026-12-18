/* ㉗ 상환 스케줄 화면 — 계산은 loan.py (DART를 부르지 않는다). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 차입 조건 → 잔액 막대 · 보고기간말 표(분개·회사 장부 대조) · 회차별 상환표 · 유효이자율 상각표 → 수식 엑셀.
 * app.js의 $, esc, fmt, toast, api, saveFile을 쓴다.
 */
'use strict';
(function () {
  const box = $('#loanTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const S = { r: null, st: null, u: 1, book: {}, open: null, all: false, rules: '' };
  const sel = (k, opts) => `<select data-k="${k}"><option value="">고르세요</option>${opts.map(([v, n]) => `<option value="${v}">${n}</option>`).join('')}</select>`;

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">차입금 · 이자비용 재계산</div>
    <h1>차입 조건에서 이자비용과 유동성 대체까지</h1>
    <p>조건을 넣으면 <b>회차별 상환표</b>와 <b>유효이자율 상각표</b>를 만들고, 보고기간말마다 이자비용·미지급이자·1년 안에 갚을 원금과 분개를 냅니다.
      회사 장부 숫자를 옆에 넣으면 차이가 바로 나옵니다. 입력은 어디에도 저장하지 않습니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card" id="lnForm">
    <div class="lngrid">
      <label>원금 (원)<input data-k="amt" inputmode="decimal" placeholder="예: 1,000,000,000"></label>
      <label>부대비용·할인액 (원, 없으면 비움)<input data-k="cost" inputmode="decimal" placeholder="수수료, 인지대, 할인 발행액"></label>
      <label>차입일<input data-k="start" type="date"></label>
      <label>만기일<input data-k="end" type="date"></label>
      <label>이율 (연 %)<input data-k="rate" inputmode="decimal" placeholder="예: 5.25"></label>
      <label>일수 계산${sel('basis', [['a365', '실제일수 ÷ 365'], ['act', '실제일수 ÷ 그해 일수 (윤년 366)'], ['a360', '실제일수 ÷ 360'], ['e360', '30일 ÷ 360일'], ['mon', '월할 (개월 수 ÷ 12)']])}</label>
      <label>이자 지급 주기${sel('freq', [['1', '매월'], ['3', '3개월'], ['6', '6개월'], ['12', '1년'], ['0', '만기에 한 번']])}</label>
      <label data-if="pay">지급일${sel('pday', [['same', '차입일(첫 지급일)과 같은 날짜'], ['eom', '매월 말일']])}</label>
      <label data-if="pay">첫 이자 지급일 (비우면 차입일에서 한 주기 뒤)<input data-k="first" type="date"></label>
      <label>상환 방식${sel('method', [['bullet', '만기 일시상환'], ['equal', '원금 균등분할'], ['annuity', '원리금 균등분할'], ['typed', '상환표 직접 입력']])}</label>
      <label data-if="split">거치 기간 (개월, 없으면 0)<input data-k="grace" inputmode="numeric" placeholder="예: 12"></label>
      <label data-if="equal">원금 상환 주기${sel('pfreq', [['1', '매월'], ['3', '3개월'], ['6', '6개월'], ['12', '1년']])}</label>
      <label data-if="split">만기에 남겨 갚는 금액 (원, 없으면 비움)<input data-k="balloon" inputmode="decimal"></label>
      <label>결산월${sel('fy', Array.from({ length: 12 }, (_, i) => [i + 1, `${i + 1}월`]))}</label>
      <label>끝수 처리<select data-k="round"><option value="r">원 미만 반올림</option><option value="d">원 미만 버림</option><option value="n">그대로 둠</option></select></label>
      <label>차입금 이름 (엑셀 파일 이름에 씀)<input data-k="name" maxlength="40" placeholder="비워도 됩니다"></label>
    </div>
    <div class="lnwide">
      <label data-if="typed">날짜별 원금 상환액 — 한 줄에 하나<textarea data-k="plan" rows="4" placeholder="2026-03-31 100,000,000&#10;2026-09-30 150,000,000"></textarea></label>
      <label>이율 변경 — 바뀌는 날과 새 이율 (없으면 비움)<textarea data-k="steps" rows="2" placeholder="2026-01-01 5.75"></textarea></label>
    </div>
    <div class="scbar"><button id="lnRun" class="primary alt">상환표 만들기</button><button id="lnXlsx" disabled>수식 엑셀</button><button id="lnEx">지어낸 예시 넣기</button></div>
    <div class="note">빈 칸을 짐작해 채우지 않습니다. 빠진 조건이 있으면 멈추고 어느 칸인지 알립니다.</div>
  </div>
  <details class="card lsrules" id="lnRules" open><summary><span class="kicker">기준</span><span>계산 방식과 이 화면이 하지 않는 것</span></summary><div id="lnRulesBody"></div></details>
  <div id="lnOut" class="hidden"></div>`;

  function rulesDraw(o) {
    if (S.rules === JSON.stringify(o)) return;
    S.rules = JSON.stringify(o);
    const t = (h, rows) => `<div class="scroll"><table class="lsrule kfrule"><tr class="h"><th>${h}</th><th>계산</th></tr>${rows.map((r) => `<tr><td><b>${esc(r.name)}</b></td><td>${esc(r.say)}</td></tr>`).join('')}</table></div>`;
    $('#lnRulesBody').innerHTML = `${t('상환 방식', o.method)}${t('일수 계산', o.basis)}<ul class="kfhow">${o.how.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>
      <details><summary>이 화면이 하지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).loan;
  if (pre) rulesDraw(pre);
  api('/api/loan/rules').then(rulesDraw).catch(() => { if (!pre) $('#lnRulesBody').textContent = '기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.'; });

  const won = (v) => (v == null ? '' : Math.abs(v) < 0.5 ? '0' : `${v < 0 ? '−' : ''}${fmt(Math.abs(v))}`);
  const tw = (v) => (v == null ? '' : S.u === 1 ? won(v) : Math.abs(v / S.u) < (S.u === 1e6 ? 0.05 : 0.5) ? '0' : `${v < 0 ? '−' : ''}${fmt(Math.abs(v) / S.u, S.u === 1e6 ? 1 : 0)}`);   // 표의 단위
  const uname = () => ({ 1: '원', 1000: '천원', 1000000: '백만원' })[S.u];
  const pct = (v, d) => `${(v * 100).toFixed(d)}%`;
  const field = (k) => box.querySelector(`[data-k="${k}"]`);

  function shown() {
    const m = field('method').value, f = field('freq').value;
    const on = { pay: f !== '0', split: m === 'equal' || m === 'annuity', equal: m === 'equal', typed: m === 'typed' };
    box.querySelectorAll('[data-if]').forEach((e) => e.classList.toggle('hidden', !on[e.dataset.if]));
  }
  shown();
  const state = () => {
    const o = {};
    box.querySelectorAll('[data-k]').forEach((e) => { if (!e.closest('.hidden')) o[e.dataset.k] = e.value; });
    return Object.assign(o, { book: S.book });
  };

  /* 잔액 막대 — 보고기간말마다 1년 안에 갚을 원금(짙은 색)과 그 뒤 원금(옅은 색) */
  function bars() {
    const r = S.r, top = r.c.amt;
    return `<div class="lnbars">${[{ d: r.c.start, bal: top, cur: 0, non: top, born: true }].concat(r.fy).map((o) => `<div class="lnbar"><span>${esc(o.d)}${o.born ? '<small>차입일</small>' : ''}</span>
      <div title="${esc(o.born ? `차입 ${won(o.bal)}원` : `원금 ${won(o.bal)}원 — 1년 안 ${won(o.cur)}원 · 그 뒤 ${won(o.non)}원`)}">${o.born ? `<i class="all" style="width:${(o.bal / top) * 100}%"></i>` : `<i class="cur" style="width:${(o.cur / top) * 100}%"></i><i style="width:${(o.non / top) * 100}%"></i>`}</div><b>${tw(o.bal)}</b></div>`).join('')}</div>
      <p class="note lnkey"><span class="all">빌린 원금</span><span class="cur">1년 안에 갚을 원금 (유동)</span><span>그 뒤 원금 (비유동)</span></p>`;
  }

  const BOOK = [['exp', '이자비용'], ['accr', '미지급이자'], ['ca', '차입금 장부금액'], ['cur', '유동성 대체 금액']];
  function detail(o) {
    const b = S.book[o.d] || {};
    return `<div class="lndet"><div><h3 class="lnh">분개 <small class="muted">그 보고기간 한 해치를 묶음</small></h3>${o.entry.length ? `<table class="lnje">${o.entry.map(([t, ls]) => ls.map(([s, a, v], i) => `<tr${i ? '' : ' class="ln1"'}><td>${i ? '' : esc(t)}</td><td class="${s === '차' ? 'dr' : 'cr'}">${esc(s)}) ${esc(a)}</td><td>${s === '차' ? won(v) : ''}</td><td>${s === '대' ? won(v) : ''}</td></tr>`).join('')).join('')}</table>` : '<p class="note">이 기간에는 분개가 없습니다.</p>'}</div>
      <div><h3 class="lnh">회사 장부와 대조 <small class="muted">넣은 칸만 견줌, 원</small></h3><table class="lnbook"><tr><th></th><th>회사</th><th>계산</th><th>차이</th></tr>${BOOK.map(([k, n]) => { const c = o.book[k]; return `<tr><td>${n}</td><td><input data-b="${o.d}:${k}" inputmode="decimal" value="${esc(b[k] || '')}"></td><td>${won(o[k])}</td><td class="${c && Math.abs(c[1]) >= 1 ? 'warnc' : ''}">${c ? (Math.abs(c[1]) < 1 ? '같음' : won(c[1])) : ''}</td></tr>`; }).join('')}</table>
      <button data-cmp="1">차이 계산</button></div></div>`;
  }

  function fyCard() {
    const r = S.r, H = [['exp', '이자비용'], ['con', '계약 이자'], ['am', '할인차금 상각'], ['accr', '기말 미지급이자'], ['bal', '원금 잔액'], ['ca', '장부금액'], ['cur', '유동 (1년 안)'], ['non', '비유동']].filter(([k]) => r.eir != null || !['am', 'ca', 'con'].includes(k));
    return `<div class="card"><div class="cardhead"><span>보고기간말마다의 금액</span><span class="muted">${uname()} · 날짜를 누르면 분개와 회사 장부 대조</span></div>
      <div class="scroll"><table class="bktable kftab lntab"><tr><th class="l">보고기간말</th>${H.map(([, n]) => `<th>${n}</th>`).join('')}</tr>
      ${r.fy.map((o) => { const on = S.open === o.d, off = Object.values(o.book).filter((c) => Math.abs(c[1]) >= 1).length; return `<tr><td class="l"><button class="kfcell${on ? ' on' : ''}" data-d="${o.d}">${esc(o.d)}</button>${off ? `<small class="warnc">회사와 다른 칸 ${off}개</small>` : ''}</td>${H.map(([k]) => `<td>${tw(o[k])}</td>`).join('')}</tr>${on ? `<tr class="bkdetail"><td colspan="${1 + H.length}">${detail(o)}</td></tr>` : ''}`; }).join('')}
      <tr class="kfmain"><td class="l">계</td>${H.map(([k]) => `<td>${['exp', 'con', 'am'].includes(k) ? tw(r.fy.reduce((s, o) => s + o[k], 0)) : ''}</td>`).join('')}</tr></table></div></div>`;
  }

  function rowsCard() {
    const r = S.r, cut = !S.all && r.rows.length > 30, list = cut ? r.rows.slice(0, 24).concat(r.rows.slice(-3)) : r.rows;
    const split = r.rows.some((x) => x.paid == null);
    return `<div class="card"><div class="cardhead"><span>회차별 상환표</span><span class="muted">${uname()}</span></div><div class="scroll"><table class="bktable kftab lntab"><tr><th>회차</th><th class="l">지급일</th><th>일수</th><th>이율</th><th>기초 잔액</th><th>이자</th><th>원금</th><th>지급 합계</th><th>기말 잔액</th></tr>
      ${list.map((x, i) => `${cut && i === 24 ? `<tr><td colspan="9" class="lnmore"><button data-all="1">가운데 ${r.rows.length - 27}줄 더 보기</button></td></tr>` : ''}<tr${x.paid == null ? ' class="lnpart"' : ''}><td>${x.no || ''}</td><td class="l" title="${esc(x.a)} ~ ${esc(x.b)}">${esc(x.b)}</td><td>${x.days}</td><td>${pct(x.rate, 3).replace(/0%$/, '%')}</td><td>${tw(x.open)}</td><td>${x.paid == null ? `<small title="지급일 전에 잔액이나 이율이 바뀌어 나눈 줄 — 다음 지급일 이자에 들어갑니다">${tw(x.int)} 쌓임</small>` : tw(x.paid)}</td><td>${x.prin ? tw(x.prin) : ''}</td><td>${x.paid == null && !x.prin ? '' : tw((x.paid || 0) + x.prin)}</td><td>${tw(x.close)}</td></tr>`).join('')}
      <tr class="kfmain"><td></td><td class="l">계</td><td></td><td></td><td></td><td>${tw(r.tot.int)}</td><td>${tw(r.tot.prin)}</td><td>${tw(r.tot.int + r.tot.prin)}</td><td></td></tr></table></div>
      ${split ? '<p class="note">회차가 비어 있는 줄은 이율이나 잔액이 바뀌는 날에서 나눈 줄입니다. 쌓인 이자는 다음 지급일에 함께 냅니다.</p>' : ''}</div>`;
  }

  function amCard() {
    const r = S.r;
    if (r.eir == null) return '';
    const cut = !S.all && r.am.length > 30, list = cut ? r.am.slice(0, 24).concat(r.am.slice(-3)) : r.am;
    return `<details class="card lnam"><summary><span class="kicker">상각표</span><span>유효이자율 ${pct(r.eir, 4)} — 날짜마다 장부금액이 원금에 가까워지는 과정</span></summary><div class="scroll"><table class="bktable kftab lntab"><tr><th class="l">날짜</th><th>일수</th><th>기초 장부금액</th><th>유효이자</th><th>지급액</th><th>기말 장부금액</th><th>할인차금 잔액</th></tr>
      <tr><td class="l">${esc(r.c.start)}</td><td></td><td></td><td></td><td></td><td>${tw(r.c.amt - r.c.cost)}</td><td>${tw(r.c.cost)}</td></tr>
      ${list.map((x, i) => `${cut && i === 24 ? `<tr><td colspan="7" class="lnmore"><button data-all="1">가운데 ${r.am.length - 27}줄 더 보기</button></td></tr>` : ''}<tr><td class="l">${esc(x.d)}</td><td>${x.days}</td><td>${tw(x.open)}</td><td>${tw(x.int)}</td><td>${tw(x.pay)}</td><td>${tw(x.close)}</td><td>${tw(x.bal - x.close)}</td></tr>`).join('')}</table></div></details>`;
  }

  function draw() {
    const r = S.r, c = r.c, out = $('#lnOut');
    const tile = (n, v, s) => `<div><span>${n}</span><b>${v}</b><small>${s}</small></div>`;
    out.classList.remove('hidden');
    $('#lnXlsx').disabled = false;
    out.innerHTML = `<div class="card"><div class="cardhead"><span>${esc(c.name || '차입금')} 요약</span><span class="muted">${esc(c.start)} ~ ${esc(c.end)} · ${esc(r.words.method)} · ${esc(r.words.basis)}</span></div>
      <div class="lntiles">${tile('낼 이자 합계', `${won(r.tot.int)}원`, `회차 ${r.rows.filter((x) => x.paid != null).length}번`)}${r.pay != null ? tile('매회 내는 금액', `${won(r.pay)}원`, `원리금 ${r.n}회`) : r.each != null ? tile('매회 갚는 원금', `${won(r.each)}원`, `${r.n}회 분할`) : ''}${tile('유효이자율', r.eir == null ? '계약 이율과 같음' : `연 ${pct(r.eir, 4)}`, r.eir == null ? '부대비용·할인액을 넣지 않음' : `받은 돈 ${won(c.amt - c.cost)}원 기준`)}${r.eir != null ? tile('이자비용 합계', `${won(r.tot.exp)}원`, `이자 ${won(r.tot.int)} + 부대비용 ${won(c.cost)}`) : ''}</div>
      ${r.warn.map((w) => `<div class="alert warn">${esc(w)}</div>`).join('')}<div class="chips lnunit">${[[1, '원'], [1e3, '천원'], [1e6, '백만원']].map(([u, n]) => `<button class="chip${S.u === u ? ' on' : ''}" data-u="${u}">${n}</button>`).join('')}</div>${bars()}</div>${fyCard()}${rowsCard()}${amCard()}`;
  }

  async function run(go) {
    const b = $('#lnRun');
    if (b.disabled) return;
    b.disabled = true;
    const y = window.scrollY;
    try {
      const st = state(), r = await post('/api/loan/run', st);
      S.r = r; S.st = st;
      draw();
      $('#lnRules').open = false;
      if (go) $('#lnOut').scrollIntoView(); else window.scrollTo(0, y);
    } catch (err) { toast(err.message, true); }
    b.disabled = false;
  }

  box.addEventListener('change', (e) => { if (e.target.dataset.k) shown(); });
  box.addEventListener('input', (e) => { const d = e.target.dataset; if (d.b) { const [day, k] = d.b.split(':'); (S.book[day] = S.book[day] || {})[k] = e.target.value; } });
  box.addEventListener('keydown', (e) => { if (e.key === 'Enter' && e.target.dataset.b) run(false); });
  box.addEventListener('click', async (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    if (b.id === 'lnRun') { S.open = null; S.all = false; S.book = {}; run(true); }
    else if (b.dataset.cmp) run(false);
    else if (b.dataset.u) { S.u = Number(b.dataset.u); const y = window.scrollY; draw(); window.scrollTo(0, y); }
    else if (b.dataset.d) { S.open = S.open === b.dataset.d ? null : b.dataset.d; const y = window.scrollY; draw(); window.scrollTo(0, y); }
    else if (b.dataset.all) { S.all = true; const y = window.scrollY, am = box.querySelector('.lnam'), was = am && am.open; draw(); if (was) box.querySelector('.lnam').open = true; window.scrollTo(0, y); }
    else if (b.id === 'lnEx') {
      const ex = { amt: '1,000,000,000', cost: '12,000,000', start: '2025-03-10', end: '2028-03-10', rate: '5.4', basis: 'a365', freq: '3', pday: 'same', first: '', method: 'equal', grace: '12', pfreq: '3', balloon: '200,000,000', fy: '12', round: 'r', name: '지어낸 운전자금', plan: '', steps: '2026-09-10 5.9' };
      Object.entries(ex).forEach(([k, v]) => { field(k).value = v; });
      shown();
    } else if (b.id === 'lnXlsx') {
      try {
        const r = await fetch('/api/loan/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(Object.assign({}, S.st, { book: S.book })) });
        if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || '엑셀을 만들지 못했습니다.');
        await saveFile(r, '상환스케줄.xlsx');
      } catch (err) { toast(err.message, true); }
    }
  });
}());
