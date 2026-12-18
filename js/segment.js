/* ㉓ 부문별 매출 화면 — 읽기는 segment.py. PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 회사 이름 → 최근 사업보고서의 영업부문·수익 주석 → 합이 손익계산서 매출과 맞는 표만 부문·품목·지역별로 보여 준다.
 * app.js의 $, esc, fmt, toast, api, saveFile, bkFind, evLi, evClick을 쓴다.
 */
'use strict';
(function () {
  const box = $('#segTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const S = { res: [], cc: null, kind: {}, evs: [], running: false, rules: '' };

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">재무 분석 · 영업부문 주석</div>
    <h1>매출이 어느 부문에서 늘고 줄었는지</h1>
    <p>회사 이름을 넣으면 사업보고서 주석에서 매출을 나눈 표를 찾아 부문·품목·지역별 금액과 비중, 앞 해와의 차이를 보여 줍니다.
      나눈 금액의 합이 <b>손익계산서 매출과 맞는 표만</b> 쓰고, 맞는 표가 없으면 읽지 못했다고 적습니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="bkform"><label class="grow">회사 이름 또는 종목코드<input id="sgName" placeholder="예: 회사A 또는 123456" autocomplete="off"></label></div>
    <div class="scbar"><button id="sgRun" class="primary alt">주석 읽기</button><button id="sgXlsx" disabled>수식 엑셀</button><span id="sgProg" class="muted"></span></div>
    <div class="note">사업보고서 원문 한 건을 읽습니다 (연결 주석, 연결이 없으면 별도). 앞 두 해는 결과 아래에서 더 볼 수 있습니다.</div>
  </div>
  <details class="card lsrules" id="sgRules" open><summary><span class="kicker">기준</span><span>어떤 표를 쓰고 어떤 표를 쓰지 않는지</span></summary><div id="sgRulesBody"></div></details>
  <div id="sgOut" class="hidden"></div>`;

  function rulesDraw(o) {
    if (S.rules === JSON.stringify(o)) return;
    S.rules = JSON.stringify(o);
    $('#sgRulesBody').innerHTML = `<ul class="kfhow">${o.how.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>
      <p class="lsrules-say"><b>읽는 것</b>: ${esc(o.read)}</p>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).segment;
  if (pre) rulesDraw(pre);
  api('/api/segment/rules').then(rulesDraw).catch(() => { if (!pre) $('#sgRulesBody').textContent = '기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.'; });

  const mil = (v) => (v == null ? '—' : fmt(v / 1e6));
  const pct = (v, d) => (v == null ? '—' : `${(v * 100).toFixed(d == null ? 1 : d)}%`);
  const sg = (v, f) => (v == null ? '—' : `${v > 0 ? '+' : v < 0 ? '−' : ''}${f(Math.abs(v))}`);
  const ym = (s) => (s ? s.slice(0, 7) : '');

  function bars(r, K) {
    const hi = Math.max(1, ...K.rows.flatMap((q) => q.v.map((v) => Math.abs(v || 0))));
    const one = (q, j, cls) => (q.v[j] == null ? '' : `<div class="sgrow${cls}${q.v[j] < 0 ? ' neg' : ''}" title="${esc(`${q.name} ${ym(r.ends[j])} ${mil(q.v[j])}백만원`)}"><span><i style="width:${(Math.abs(q.v[j]) / hi) * 100}%"></i></span><small>${mil(q.v[j])} · ${pct(q.share[j])}</small></div>`);
    return `<div class="sgbars">${K.rows.map((q) => `<div class="sgbar"><b>${esc(q.name)}</b><div class="sgpair">${one(q, 1, '')}${one(q, 0, ' old')}</div></div>`).join('')}</div>
      <p class="note sgkey"><span>${esc(ym(r.ends[1]))}</span>${K.sum[0] != null ? `<span class="old">${esc(ym(r.ends[0]))}</span>` : ''}<i>막대 옆 숫자는 백만원 · 매출 대비 비중</i></p>`;
  }

  function say(K) {
    const xs = K.rows.filter((q) => q.d != null);
    if (xs.length < 2) return '';
    const up = xs.reduce((a, b) => (b.d > a.d ? b : a)), dn = xs.reduce((a, b) => (b.d < a.d ? b : a));
    const t = xs.reduce((s, q) => s + q.d, 0);
    const p = [];
    if (up.d > 0) p.push(`가장 많이 는 곳은 ${up.name} (${sg(up.d, mil)}백만원${up.gr != null ? `, ${sg(up.gr, pct)}` : ''})`);
    if (dn.d < 0) p.push(`가장 많이 준 곳은 ${dn.name} (${sg(dn.d, mil)}백만원${dn.gr != null ? `, ${sg(dn.gr, pct)}` : ''})`);
    return p.length ? `<p class="kfsay">두 해 모두 있는 항목의 매출은 모두 ${sg(t, mil)}백만원 움직였습니다. ${esc(p.join(', '))}.</p>` : '';
  }

  function one(r, n) {
    const head = `<div class="cardhead"><span>${esc(r.corp.corp_name || '')} <small class="muted">${esc(ym((r.ends || [])[1]) || r.report.period || '')}</small></span><span class="muted">${esc(r.basis || '')}</span></div>`;
    if (!r.kinds.length) {
      return `<div class="card">${head}<div class="alert warn">읽지 못함 — ${esc(r.why || '맞는 표가 없습니다')}.</div>${r.memo.map((m) => `<p class="note">${esc(m)}</p>`).join('')}
        <ul class="lswhy">${r.revev ? evLi(S.evs, `손익계산서 매출 ${mil(r.rev[1])}백만원`, r.revev) : ''}${r.ev ? evLi(S.evs, '주석 자리 — 원문에서 직접 확인', r.ev) : ''}</ul></div>`;
    }
    const k = S.kind[n] && r.kinds.some((x) => x.k === S.kind[n]) ? S.kind[n] : r.kinds[0].k, K = r.kinds.find((x) => x.k === k), both = K.sum[0] != null;
    const cell = (q, j) => (q.v[j] == null ? '—' : `<button class="kfcell" data-ev="${S.evs.push({ ev: q.ev[j], say: `${q.name} ${ym(r.ends[j])}` }) - 1}" title="누르면 원문 주석의 이 숫자를 보여 줍니다">${mil(q.v[j])}</button>`);
    const rate = (q, j) => (q.op[j] == null || !q.v[j] ? '—' : pct(q.op[j] / q.v[j]));
    const op = K.hasop, extra = [['내부거래 등 조정', K.adj], ['이름 없이 남은 금액 <small>표의 합계 − 적힌 항목</small>', K.rest]].filter((x) => x[1].some((v) => v));
    return `<div class="card">${head}
      ${r.kinds.length > 1 ? `<div class="kfopts"><div class="chips">${r.kinds.map((x) => `<button class="chip${x.k === k ? ' on' : ''}" data-kind="${n}:${x.k}">${esc(x.name)}</button>`).join('')}</div></div>` : ''}
      ${K.warn ? `<div class="alert warn">${esc(K.warn)}</div>` : ''}${say(K)}${bars(r, K)}
      <div class="scroll"><table class="bktable kftab sgtab"><tr><th class="l">${esc(K.name)}</th>${both ? `<th>${esc(ym(r.ends[0]))}</th>` : ''}<th>${esc(ym(r.ends[1]))}</th>${both ? '<th>증감</th><th>증감률</th><th>비중 변화</th>' : ''}${op ? `<th>부문 이익</th><th>이익률${both ? '<small>앞 해 → 올해</small>' : ''}</th>` : ''}</tr>
      ${K.rows.map((q) => `<tr><td class="l">${esc(q.name)}</td>${both ? `<td>${cell(q, 0)}</td>` : ''}<td>${cell(q, 1)}</td>${both ? `<td>${sg(q.d, mil)}</td><td>${sg(q.gr, pct)}</td><td>${q.share[0] == null || q.share[1] == null ? '—' : `${sg(q.share[1] - q.share[0], (v) => (v * 100).toFixed(1))}%p`}</td>` : ''}${op ? `<td>${mil(q.op[1])}</td><td>${both ? `${rate(q, 0)} → ` : ''}${rate(q, 1)}</td>` : ''}</tr>`).join('')}
      ${extra.map(([nm, v]) => `<tr><td class="l">${nm}</td>${both ? `<td>${v[0] ? mil(v[0]) : '—'}</td>` : ''}<td>${v[1] ? mil(v[1]) : '—'}</td>${both ? '<td></td><td></td><td></td>' : ''}${op ? '<td></td><td></td>' : ''}</tr>`).join('')}
      <tr class="sgsum"><td class="l">합계 <small>손익계산서 매출 ${both ? `${mil(r.rev[0])} · ` : ''}${mil(r.rev[1])}</small></td>${both ? `<td>${mil(K.sum[0])}</td>` : ''}<td>${mil(K.sum[1])}</td>${both ? `<td>${sg(K.sum[1] - K.sum[0], mil)}</td><td>${K.sum[0] > 0 ? sg(K.sum[1] / K.sum[0] - 1, pct) : '—'}</td><td></td>` : ''}${op ? '<td></td><td></td>' : ''}</tr></table></div>
      ${K.memo.map((m) => `<p class="note">· ${esc(m)}</p>`).join('')}
      <ul class="lswhy">${evLi(S.evs, `${ym(r.ends[1])} ${K.name}별 매출 — ${K.note}`, K.ev[1])}${K.ev[0] ? evLi(S.evs, `${ym(r.ends[0])} ${K.name}별 매출 — ${K.note}`, K.ev[0]) : ''}${evLi(S.evs, `손익계산서 매출 ${mil(r.rev[1])}백만원`, r.revev)}</ul></div>`;
  }
  function draw() {
    const out = $('#sgOut');
    out.classList.remove('hidden'); S.evs = [];
    $('#sgXlsx').disabled = !S.res.some((r) => r.kinds.length);
    out.innerHTML = S.res.map(one).join('') + (S.res.length === 1 && S.res[0].more ? '<div class="scbar"><button id="sgMore">앞 두 해 더 보기</button><span class="muted">사업보고서를 한 건 더 읽습니다. 부문 이름이나 나누는 방식이 바뀌었으면 해마다 따로 보세요.</span></div>' : '');
  }

  async function run(back) {
    const name = $('#sgName').value.trim();
    if (S.running) return;
    if (!back && !name) { toast('회사 이름이나 종목코드를 넣어 주세요.', true); return; }
    S.running = true; $('#sgRun').disabled = true; $('#sgProg').textContent = '사업보고서 주석을 읽는 중…';
    try {
      if (!back) S.cc = null;
      const cc = S.cc || (await bkFind(name)).corp_code;
      const r = await post('/api/segment/run', { corp_code: cc, back });
      S.cc = cc; S.res = back ? [S.res[0], r] : [r];
      if (!back) { S.kind = {}; $('#sgRules').open = false; }
      draw();
    } catch (err) { toast(err.message, true); }
    $('#sgProg').textContent = ''; S.running = false; $('#sgRun').disabled = false;
  }
  box.addEventListener('click', async (e) => {
    if (S.res.length && evClick(S.evs, e)) return;
    const b = e.target.closest('button');
    if (!b) return;
    if (b.id === 'sgRun') run(0);
    else if (b.id === 'sgMore') run(1);
    else if (b.dataset.kind) { const [n, k] = b.dataset.kind.split(':'); S.kind[n] = k; draw(); }
    else if (b.id === 'sgXlsx') {
      try {
        const r = await fetch('/api/segment/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ corp_code: S.cc, back: S.res.length > 1 ? 1 : 0 }) });
        if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || '엑셀을 만들지 못했습니다.');
        await saveFile(r, '부문별매출.xlsx');
      } catch (err) { toast(err.message, true); }
    }
  });
  $('#sgName').addEventListener('keydown', (e) => { if (e.key === 'Enter') run(0); });
}());
