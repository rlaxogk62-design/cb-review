/* ㉑ 재무비율·듀퐁 화면 — 계산은 dupont.py(숫자는 kfin.py). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 회사 이름 → DART 주요계정(사업보고서 두 개) → 다섯 해 비율과 ROE 변화의 몫. '움직여 보기'는 이 화면 안에서만 곱한다.
 * app.js의 $, esc, fmt, toast, api, saveFile, bkFind, evLi, evClick을 쓴다.
 */
'use strict';
(function () {
  const box = $('#dupTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const S = { r: null, fs: 'CFS', mode: 'avg', yr: -1, cell: null, evs: [], sim: null, running: false, rules: '' };
  const F3 = ['npm', 'tat', 'lev'];
  const SHORT = { npm: '순이익률', tat: '총자산회전율', lev: '재무레버리지', opm: '영업이익률', ib: '이자 등 영업 밖', tb: '세금' };

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">재무 분석 · 듀퐁</div>
    <h1>ROE가 왜 움직였는지 이익률·회전율·레버리지로 나누기</h1>
    <p>회사 이름을 넣으면 사업보고서 다섯 해의 비율을 계산하고, 앞 해와 견준 <b>ROE 변화를 세 요인의 몫</b>으로 나눕니다.
      칸을 누르면 숫자를 넣은 식과 원문 근거가 나오고, 요인을 움직여 ROE가 어떻게 달라지는지도 볼 수 있습니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="bkform"><label class="grow">회사 이름 또는 종목코드<input id="dpName" placeholder="예: 회사A 또는 123456" autocomplete="off"></label></div>
    <div class="scbar"><button id="dpRun" class="primary alt">계산하기</button><button id="dpXlsx" disabled>수식 엑셀</button><span id="dpProg" class="muted"></span></div>
    <div class="note">DART 주요계정에서 사업보고서 두 개를 읽습니다 — 회사마다 2~4회 조회. 수식 엑셀은 비율마다 식이 살아 있습니다.</div>
  </div>
  <details class="card lsrules" id="dpRules" open><summary><span class="kicker">기준</span><span>비율의 식과 계산 방식</span></summary><div id="dpRulesBody"></div></details>
  <div id="dpOut" class="hidden"></div>`;

  function rulesDraw(o) {
    if (S.rules === JSON.stringify(o)) return;
    S.rules = JSON.stringify(o);
    $('#dpRulesBody').innerHTML = `<div class="scroll"><table class="lsrule kfrule"><tr class="h"><th>비율</th><th>식</th><th>뜻</th></tr>
      ${o.ratios.map((r) => `<tr><td><b>${esc(r.name)}</b></td><td>${esc(r.f)}</td><td>${esc(r.say)}</td></tr>`).join('')}</table></div>
      <ul class="kfhow">${o.how.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>
      <p class="lsrules-say"><b>읽는 것</b>: ${esc(o.read)}</p>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).dupont;
  if (pre) rulesDraw(pre);
  api('/api/dupont/rules').then(rulesDraw).catch(() => { if (!pre) $('#dpRulesBody').textContent = '기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.'; });

  const pp = (v) => { const x = Math.round(v * 1000) / 10; return `${x > 0 ? '+' : x < 0 ? '−' : ''}${Math.abs(x).toFixed(1)}%p`; };
  const show = (unit, v) => (v == null ? '—' : unit === '%' ? `${(v * 100).toFixed(1)}%` : `${v.toFixed(2)}${unit}`);
  const fsNow = () => S.r.fs[S.fs];
  const view = () => fsNow().views[S.mode];

  /* ROE 변화 — 앞 해에서 올해까지 계단 막대 */
  function steps(y) {
    if (!y.split) {
      const c = y.cells, why = ['roe', ...F3].map((k) => c[k].why).find(Boolean);
      return `<p class="muted">${esc(y.end.slice(0, 7))}의 변화는 나누지 않았습니다 — ${esc(why || '앞 해의 비율이 없거나 결산월이 바뀌었습니다')}.</p>`;
    }
    const s = y.split, bars = [{ n: '앞 해 ROE', a: 0, b: s.from, t: show('%', s.from), tot: 1 }];
    let at = s.from;
    F3.forEach((k) => { bars.push({ n: SHORT[k], a: at, b: at + s.parts[k], t: pp(s.parts[k]), d: s.parts[k] }); at += s.parts[k]; });
    bars.push({ n: `${y.end.slice(0, 7)} ROE`, a: 0, b: s.to, t: show('%', s.to), tot: 1 });
    const hi = Math.max(0, ...bars.map((b) => Math.max(b.a, b.b))), lo = Math.min(0, ...bars.map((b) => Math.min(b.a, b.b))), span = hi - lo || 1;
    const px = (v) => ((v - lo) / span) * 100;
    return `<div class="dpsteps" role="img" aria-label="${esc(bars.map((b) => `${b.n} ${b.t}`).join(', '))}">${bars.map((b) => {
      const t = px(Math.max(b.a, b.b)), m = px(Math.min(b.a, b.b));
      return `<div class="dpcol" title="${esc(`${b.n} ${b.t}`)}"><div class="dpplot"><i class="${b.tot ? 'tot' : b.d < 0 ? 'down' : 'up'}" style="bottom:${m}%;height:${Math.max(t - m, 0.8)}%"></i>
        <b style="bottom:calc(${t}% + 4px)">${b.t}</b><u style="bottom:${px(0)}%"></u></div><small>${esc(b.n)}</small></div>`;
    }).join('')}</div>${y.deep ? `<p class="note">순이익률 몫 ${pp(s.parts.npm)}을 다시 나누면: 영업이익률 ${pp(y.deep.opm)} · 이자 등 영업 밖 ${pp(y.deep.ib)} · 세금 ${pp(y.deep.tb)}
      <span class="muted">(요인을 다섯으로 나눈 몫 — 회전율 ${pp(y.deep.tat)}, 레버리지 ${pp(y.deep.lev)})</span></p>` : ''}`;
  }

  function detail(r, F, V) {
    if (!S.cell || S.cell.k !== r.k) return '';
    const i = S.cell.i, c = V.years[i].cells[r.k], ev = F.evs[i][r.k];
    const say = `${r.name} ${V.years[i].end.slice(0, 7)}: ${r.f}`;
    return `<tr class="bkdetail"><td colspan="${V.years.length + 1}"><div class="kfcalc">${esc(r.f)}${c.f ? ` = <b>${esc(c.f)}</b>` : ''}${c.v != null ? ` = <b>${show(r.unit, c.v)}</b> <span class="muted">(금액은 백만 ${F.cur === 'KRW' ? '원' : esc(F.cur)})</span>` : ''}
      ${c.why ? `<div class="warnc">${esc(c.why)}</div>` : ''}</div><ul class="lswhy">${evLi(S.evs, say, ev)}</ul></td></tr>`;
  }

  /* 움직여 보기 — 세 요인을 곱하기만 한다 */
  function simInit() {
    const last = view().years[view().years.length - 1].cells;
    S.sim = F3.every((k) => last[k].v != null) ? Object.fromEntries(F3.map((k) => [k, last[k].v])) : null;
  }
  function simRange(k) {
    const xs = view().years.map((y) => y.cells[k].v).filter((v) => v != null);
    const lo = Math.min(...xs), hi = Math.max(...xs), pad = Math.max((hi - lo) * 0.5, Math.abs(hi) * 0.25, k === 'npm' ? 0.02 : 0.1);
    return [k === 'npm' ? lo - pad : Math.max(k === 'lev' ? 1 : 0, lo - pad), hi + pad];
  }
  function simDraw() {
    const el = $('#dpSim');
    if (!S.sim) { el.innerHTML = '<p class="muted">가장 최근 해의 세 요인 가운데 계산하지 못한 것이 있어 움직여 볼 수 없습니다.</p>'; return; }
    const Y = view().years;
    el.innerHTML = `<div class="dpsim">${F3.map((k) => {
      const [a, b] = simRange(k), u = k === 'npm' ? 100 : 1;
      const ticks = Y.map((y, i) => ({ v: y.cells[k].v, t: `'${y.end.slice(2, 4)}`, i })).filter((t) => t.v != null);
      return `<div class="dpsl"><label for="dpS_${k}">${SHORT[k]}</label><div class="dprail"><input type="range" id="dpS_${k}" data-k="${k}" min="${a * u}" max="${b * u}" step="${k === 'npm' ? 0.1 : 0.01}" value="${S.sim[k] * u}">
        <div class="dpticks" aria-hidden="true">${ticks.map((t) => `<button type="button" tabindex="-1" data-set="${k}:${t.v}" style="left:${((t.v - a) / (b - a)) * 100}%" title="${esc(Y[t.i].end.slice(0, 7))} 실제 ${show(k === 'npm' ? '%' : k === 'tat' ? '회' : '배', t.v)}">${t.i === Y.length - 1 || t.i === 0 ? t.t : ''}</button>`).join('')}</div></div>
        <output id="dpO_${k}"></output></div>`;
    }).join('')}</div><div class="dpans"><span>ROE</span><b id="dpRoe"></b><span id="dpGap" class="muted"></span><button id="dpBack" class="mini">실제 값으로</button></div>
    <p class="note">눈금은 이 회사의 실제 해들입니다 (첫 해와 마지막 해만 글자로 표시). 세 요인을 서로 상관없이 움직인 계산이라 전망이 아닙니다 — 실제로는 이익률을 올리려 값을 올리면 회전율이 함께 움직입니다.</p>`;
    simCalc();
  }
  function simCalc() {
    const last = view().years[view().years.length - 1].cells, roe = F3.reduce((p, k) => p * S.sim[k], 1);
    $('#dpO_npm').textContent = show('%', S.sim.npm); $('#dpO_tat').textContent = show('회', S.sim.tat); $('#dpO_lev').textContent = show('배', S.sim.lev);
    $('#dpRoe').textContent = show('%', roe);
    $('#dpGap').textContent = last.roe.v == null ? '' : `가장 최근 해 실제 ${show('%', last.roe.v)}와 ${pp(roe - last.roe.v)} 차이`;
  }

  function draw() {
    const r = S.r, out = $('#dpOut');
    out.classList.remove('hidden');
    S.evs = [];
    if (!r.fs[S.fs]) S.fs = r.fs.CFS ? 'CFS' : 'OFS';
    $('#dpXlsx').disabled = !r.fs[S.fs];
    const notes = r.notes.map((n) => `<div class="alert warn">${esc(n)}</div>`).join('');
    if (!r.fs[S.fs]) { out.innerHTML = `<div class="card"><div class="cardhead">${esc(r.corp.corp_name || '')}</div>${notes}</div>`; return; }
    const F = fsNow(), V = view(), n = V.years.length;
    if (S.yr < 0 || S.yr >= n) S.yr = n - 1;
    const R = r.ratios, half = { roe: '수익성', debt: '안정성' };
    out.innerHTML = `<div class="card">
      <div class="cardhead"><span>${esc(r.corp.corp_name)}</span><span class="muted">${esc(r.corp.stock_code || '비상장')}</span></div>${notes}
      <div class="kfopts"><div class="chips">${Object.keys(r.fs).map((k) => `<button class="chip${k === S.fs ? ' on' : ''}" data-fs="${k}">${r.fs[k].name}</button>`).join('')}</div>
        <div class="chips"><button class="chip${S.mode === 'avg' ? ' on' : ''}" data-mode="avg">평균 잔액</button><button class="chip${S.mode === 'end' ? ' on' : ''}" data-mode="end">기말 잔액</button></div></div>
      ${V.say ? `<p class="kfsay">${esc(V.say)}</p>` : ''}
      <h3 class="jth">ROE 변화를 세 요인으로</h3>
      <div class="chips">${V.years.map((y, i) => (i ? `<button class="chip${i === S.yr ? ' on' : ''}" data-yr="${i}">${esc(y.end.slice(0, 7))}</button>` : '')).join('')}</div>
      ${steps(V.years[S.yr])}
    </div>
    <div class="card"><div class="cardhead">비율 <span class="muted">칸을 누르면 식과 근거가 나옵니다</span></div>
      <div class="scroll"><table class="bktable kftab"><tr><th class="l">비율</th>${V.years.map((y) => `<th>${esc(y.end.slice(0, 7))}${y.short ? `<small>${y.months}개월</small>` : ''}</th>`).join('')}</tr>
      ${R.map((x) => `${half[x.k] ? `<tr class="kfgrp"><td class="l" colspan="${n + 1}">${half[x.k]}</td></tr>` : ''}<tr${x.k === 'roe' ? ' class="kfmain"' : ''}><td class="l">${esc(x.name)}<small>${esc(x.f)}</small></td>${V.years.map((y, i) => {
        const c = y.cells[x.k], on = S.cell && S.cell.k === x.k && S.cell.i === i;
        return `<td><button class="kfcell${on ? ' on' : ''}${c.v == null ? ' none' : ''}" data-cell="${x.k}:${i}" title="${esc(c.why || '식과 근거 보기')}">${show(x.unit, c.v)}</button></td>`;
      }).join('')}</tr>${detail(x, F, V)}`).join('')}</table></div>
      <details class="kfbase"><summary>계산에 쓴 금액 (백만 ${F.cur === 'KRW' ? '원' : esc(F.cur)})</summary><div class="scroll"><table class="bktable"><tr><th class="l">계정</th>${F.ends.map((e) => `<th>${esc(e.slice(0, 7))}</th>`).join('')}</tr>
      ${F.base.map((b) => `<tr><td class="l">${esc(b.name)}</td>${b.vals.map((v, i) => `<td>${v == null ? '—' : `${fmt(v / 1e6)}${b.evs[i] ? ` <button class="mini" data-ev="${S.evs.push({ ev: b.evs[i], say: `${b.name} ${F.ends[i].slice(0, 7)}` }) - 1}">근거</button>` : ''}`}</td>`).join('')}</tr>`).join('')}</table></div></details>
    </div>
    <div class="card"><div class="cardhead">움직여 보기 <span class="muted">순이익률 × 총자산회전율 × 재무레버리지</span></div><div id="dpSim"></div></div>`;
    simDraw();
  }

  box.addEventListener('click', (e) => {
    if (S.r && evClick(S.evs, e)) return;
    const b = e.target.closest('button');
    if (!b) return;
    const d = b.dataset;
    if (d.fs) { S.fs = d.fs; S.cell = null; S.yr = -1; simInit(); draw(); }
    else if (d.mode) { S.mode = d.mode; S.cell = null; simInit(); draw(); }
    else if (d.yr) { S.yr = +d.yr; draw(); }
    else if (d.cell) { const [k, i] = d.cell.split(':'); S.cell = S.cell && S.cell.k === k && S.cell.i === +i ? null : { k, i: +i }; draw(); }
    else if (d.set) { const [k, v] = d.set.split(':'); S.sim[k] = +v; simDraw(); }
    else if (b.id === 'dpBack') { simInit(); simDraw(); }
    else if (b.id === 'dpRun') run();
    else if (b.id === 'dpXlsx') xlsx();
  });
  box.addEventListener('input', (e) => {
    const k = e.target.dataset.k;
    if (k && S.sim) { S.sim[k] = +e.target.value / (k === 'npm' ? 100 : 1); simCalc(); }
  });
  $('#dpName').addEventListener('keydown', (e) => { if (e.key === 'Enter') run(); });

  async function run() {
    const name = $('#dpName').value.trim();
    if (S.running) return;
    if (!name) { toast('회사 이름이나 종목코드를 넣어 주세요.', true); return; }
    S.running = true; $('#dpRun').disabled = true; $('#dpProg').textContent = 'DART에서 읽는 중…';
    try {
      const c = await bkFind(name);
      S.r = await post('/api/dupont/run', { corp_code: c.corp_code });
      S.fs = S.r.fs.CFS ? 'CFS' : 'OFS'; S.cell = null; S.yr = -1;
      $('#dpRules').open = false;
      if (S.r.fs[S.fs]) simInit();
      draw(); $('#dpProg').textContent = '';
    } catch (err) { $('#dpProg').textContent = ''; toast(err.message, true); }
    S.running = false; $('#dpRun').disabled = false;
  }
  async function xlsx() {
    try {
      const r = await fetch('/api/dupont/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ corp_code: S.r.corp.corp_code, fs: S.fs, mode: S.mode }) });
      if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || '엑셀을 만들지 못했습니다.');
      await saveFile(r, '재무비율.xlsx');
    } catch (err) { toast(err.message, true); }
  }
}());
