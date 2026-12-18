/* ㉖ 가치 비교 화면 — 계산은 multiple.py. PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 비교회사 이름들 → 한 곳씩 시가총액·실적·순차입금을 읽어 배수 → 대상 회사 숫자에 곱한 지분가치 범위를 가로 막대로, 직접 넣은 범위와 나란히.
 * app.js의 $, esc, fmt, toast, api, saveFile, bkFind, evLi, evClick을 쓴다.
 */
'use strict';
(function () {
  const box = $('#mulTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const T = [['rev', '매출액'], ['op', '영업이익'], ['ebitda', 'EBITDA'], ['ni', '당기순이익'], ['equity', '자본총계'], ['net', '순차입금'], ['shares', '보통주 수']];
  const S = { r: null, codes: [], me: '', at: '', basis: 'ltm', band: 'q', unit: 'eq', peer: {}, typed: {}, own: [{ name: '', lo: '', hi: '' }], open: null, evs: [], running: false, lost: [], rules: '' };

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">가치평가 · 시장 배수</div>
    <h1>비교회사 배수로 본 가치와 내가 낸 가치를 한 그림에</h1>
    <p>비교회사의 <b>PER·PBR·PSR·EV 배수</b>를 기준일 종가와 그날까지 나온 공시로 계산하고, 그 범위를 대상 회사 숫자에 곱해 지분가치 범위를 냅니다.
      DCF나 거래 사례에서 나온 범위를 직접 넣으면 같은 축에 나란히 놓입니다. 적정 가치를 정해 주는 화면이 아닙니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="bkform cmform">
      <label>대상 회사 (비상장이면 비워 두고 숫자를 직접)<input id="mlMe" placeholder="회사 이름 또는 종목코드" autocomplete="off"></label>
      <label class="grow">비교회사 (한 줄에 하나 또는 쉼표로, 14곳까지)<textarea id="mlPeers" rows="4" placeholder="회사B&#10;회사C&#10;123456"></textarea></label>
    </div>
    <div class="bkform"><label>기준일<input type="date" id="mlAt"></label>
      <label>실적<select id="mlBasis"><option value="ltm">최근 12개월</option><option value="fy">가장 최근 사업연도</option></select></label></div>
    <div class="scbar"><button id="mlRun" class="primary alt">배수 계산</button><button id="mlXlsx" disabled>수식 엑셀</button><span id="mlProg" class="muted"></span></div>
    <div class="note">회사 한 곳에 DART를 6~9회 조회합니다. 기준일을 비우면 가장 최근 종가입니다. 비교회사는 직접 고르셔야 합니다.</div>
  </div>
  <details class="card lsrules" id="mlRules" open><summary><span class="kicker">기준</span><span>배수의 식과 쓰는 숫자</span></summary><div id="mlRulesBody"></div></details>
  <div id="mlOut" class="hidden"></div>`;

  function rulesDraw(o) {
    if (S.rules === JSON.stringify(o)) return;
    S.rules = JSON.stringify(o);
    $('#mlRulesBody').innerHTML = `<div class="scroll"><table class="lsrule kfrule"><tr class="h"><th>배수</th><th>식</th><th>알아 둘 것</th></tr>${o.mult.map((r) => `<tr><td><b>${esc(r.name)}</b></td><td>${esc(r.f)}</td><td>${esc(r.say)}</td></tr>`).join('')}</table></div>
      <ul class="kfhow">${o.how.map((x) => `<li>${esc(x)}</li>`).join('')}</ul><p class="lsrules-say"><b>읽는 것</b>: ${esc(o.read)}</p>
      <details><summary>이 화면이 하지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).multiple;
  if (pre) rulesDraw(pre);
  api('/api/multiple/rules').then(rulesDraw).catch(() => { if (!pre) $('#mlRulesBody').textContent = '기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.'; });

  const eok = (v) => (v == null ? '—' : `${v < 0 ? '−' : ''}${fmt(Math.abs(v) / 1e8, Math.abs(v) < 1e10 ? 1 : 0)}억`);
  const mil = (v) => (v == null ? '' : fmt(v / 1e6));
  const x1 = (v) => (v == null ? '—' : `${v.toFixed(v >= 100 ? 0 : v >= 10 ? 1 : 2)}배`);
  const n0 = (s) => { const t = String(s == null ? '' : s).replace(/,/g, '').trim(); return t === '' ? null : Number(t); };

  function state() {
    const typed = {};
    T.forEach(([k]) => { const v = n0(S.typed[k]); if (v != null) typed[k] = k === 'shares' ? v : v * 1e6; });
    const peer = {};
    Object.entries(S.peer).forEach(([cc, o]) => { peer[cc] = {}; ['net', 'ebitda'].forEach((k) => { const v = n0(o[k]); if (v != null) peer[cc][k] = v * 1e6; }); });
    return { me: S.me, codes: S.codes, at: S.at, basis: S.basis, band: S.band, typed, peer,
      ranges: S.own.map((o) => ({ name: o.name, lo: n0(o.lo) == null ? null : n0(o.lo) * 1e8, hi: n0(o.hi) == null ? null : n0(o.hi) * 1e8 })) };
  }

  /* 가치 범위 막대 — 방법마다 낮음~높음, 세로 눈금은 중앙값. 지금 시가총액은 점선 */
  function field() {
    const r = S.r, sh = r.use.shares, per = S.unit === 'ps' && sh, u = (v) => (v == null ? null : per ? v / sh : v), show = (v) => (per ? `${v < 0 ? '−' : ''}${fmt(Math.abs(v))}원` : eok(v));
    const rows = r.rows.filter((x) => !x.why).map((x) => ({ n: x.name, s: `${x1(x.mult[0])} ~ ${x1(x.mult[2])} × ${x.den}`, lo: u(x.lo), mid: u(x.mid), hi: u(x.hi) }))
      .concat(r.own.map((x) => ({ n: x.name, s: '직접 넣음', lo: u(x.lo), hi: u(x.hi), own: true })));
    const cap = r.me && r.me.cap != null ? u(r.me.cap) : null, gone = r.rows.filter((x) => x.why);
    if (!rows.length) return `<div class="alert warn">그릴 범위가 없습니다 — 아래에서 대상 회사 숫자나 가치 범위를 직접 넣어 주세요.</div>${gone.map((x) => `<p class="note">${esc(x.name)}: ${esc(x.why)}</p>`).join('')}`;
    const vs = rows.flatMap((x) => [x.lo, x.hi]).concat(cap == null ? [] : [cap]), lo = Math.min(0, ...vs);
    const tops = rows.map((x) => x.hi).concat(cap == null ? [] : [cap]).sort((a, b) => b - a);       // 혼자 네 배 넘게 긴 막대는 잘라 그린다 (숫자는 그대로 적음)
    const cut = tops.length > 2 && tops[1] > 0 && tops[0] > tops[1] * 4 ? tops[1] * 1.25 : null, hi = cut || Math.max(...vs) || 1, at = (v) => ((Math.min(v, hi) - lo) / (hi - lo)) * 100;
    const step = (() => { const raw = (hi - lo) / 4, p = 10 ** Math.floor(Math.log10(raw)); return [1, 2, 2.5, 5, 10].map((k) => k * p).find((k) => k >= raw); })();
    const ticks = [];
    for (let t = Math.ceil(lo / step) * step; t <= hi * 1.0001; t += step) ticks.push(t);
    return `<div class="mlfield"><div class="mlaxis"><span></span><div>${ticks.map((t) => `<u style="left:${at(t)}%">${t ? esc(show(t)) : 0}</u>`).join('')}</div></div>
      ${rows.map((x) => `<div class="mlbar${x.own ? ' own' : ''}"><span><b>${esc(x.n)}</b><small>${esc(x.s)}</small></span><div class="mltrack">${ticks.map((t) => `<u style="left:${at(t)}%"></u>`).join('')}${cap != null ? `<em style="left:${at(cap)}%"></em>` : ''}
        <i class="${x.hi > hi ? 'cut' : ''}" style="left:${at(x.lo)}%;width:${Math.max(0.4, at(x.hi) - at(x.lo))}%" title="${esc(`${x.n} ${show(x.lo)} ~ ${show(x.hi)}${x.mid != null ? ` · 중앙값 ${show(x.mid)}` : ''}`)}">${x.mid != null ? `<s style="left:${at(x.hi) > at(x.lo) ? ((at(x.mid) - at(x.lo)) / (at(x.hi) - at(x.lo))) * 100 : 50}%"></s>` : ''}</i>
        <small style="${at(x.lo) > 55 ? `right:${100 - at(x.hi)}%` : `left:${at(x.lo)}%`}">${esc(show(x.lo))} ~ ${esc(show(x.hi))}</small></div></div>`).join('')}</div>
      <p class="note mlkey"><span>비교회사 배수 (흰 눈금 = 중앙값)</span><span class="own">직접 넣은 범위</span>${cap != null ? `<span class="cap">지금 시가총액 ${esc(show(cap))}</span>` : ''}${cut ? '<i>끝이 잘린 막대는 다른 막대보다 네 배 넘게 길어 줄여 그린 것입니다</i>' : ''}</p>
      ${gone.length ? `<p class="note">그리지 않은 배수 — ${gone.map((x) => `${esc(x.name)}: ${esc(x.why)}`).join(' · ')}</p>` : ''}`;
  }

  function targetCard() {
    const r = S.r, c = r.me, f = c && c.fin;
    const ev = { net: c && c.net && [c.net.ev], shares: c && c.shares && [c.shares.ev] };
    return `<div class="card"><div class="cardhead"><span>대상 회사 숫자 <small class="muted">${c ? esc(`${c.corp.corp_name}${f ? ` · ${f.kind} ${f.end}` : ''}`) : '직접 넣기'}</small></span><span class="muted">백만원 (주식 수는 주)</span></div>
      ${c ? c.notes.map((n) => `<p class="note">· ${esc(n)}</p>`).join('') : ''}${c && c.netwhy && !r.typed.includes('net') ? `<p class="note warnc">· 순차입금: ${esc(c.netwhy)}</p>` : ''}
      <div class="mltarget">${T.map(([k, n]) => {
        const es = (ev[k] || (f && f.ev[k]) || []).filter(Boolean), raw = r.typed.includes(k) ? null : r.use[k], show = k === 'shares' ? (raw == null ? '' : fmt(raw)) : mil(raw);
        return `<label>${esc(n)}<input data-t="${k}" inputmode="decimal" value="${esc(S.typed[k] || '')}" placeholder="${esc(show || '직접 넣기')}">${es.length ? `<button class="kfcell" data-ev="${S.evs.push({ ev: es[0], say: `${n}` }) - 1}" type="button">근거</button>` : ''}</label>`;
      }).join('')}</div>
      <p class="note">흐린 숫자는 DART에서 읽은 값입니다. 칸에 숫자를 넣으면 그 값을 대신 씁니다. EBITDA는 읽지 않으니 직접 넣어 주세요.</p>
      <h3 class="mlh">직접 넣는 가치 범위 <small class="muted">지분가치, 억원</small></h3>
      ${S.own.map((o, i) => `<div class="mlown"><input data-o="${i}:name" value="${esc(o.name)}" placeholder="예: DCF"><input data-o="${i}:lo" inputmode="decimal" value="${esc(o.lo)}" placeholder="낮은 값"><span>~</span><input data-o="${i}:hi" inputmode="decimal" value="${esc(o.hi)}" placeholder="높은 값"><button data-del="${i}" title="이 줄 지우기">지우기</button></div>`).join('')}
      <div class="scbar"><button id="mlAdd">범위 한 줄 더</button><button id="mlAgain" class="primary alt">다시 계산</button></div></div>`;
  }

  function detail(p, k) {
    const m = p.m[k], M = S.r.mult.find((x) => x.k === k), f = p.fin, den = { per: 'ni', pbr: 'equity', psr: 'rev', eve: 'op', evs: 'rev', evd: 'ebitda' }[k], how = f && f.how[den], ev = k[0] === 'e';
    return `<div class="kfcalc">${esc(p.corp.corp_name)} · ${esc(M.name)}${m.v != null ? ` = <b>${esc(eok(m.num))}</b> ÷ <b>${esc(eok(m.den))}</b> = <b>${esc(x1(m.v))}</b>` : ` — <span class="warnc">${esc(m.why)}</span>`}
      ${p.price && p.shares ? `<br>시가총액 ${esc(eok(p.cap))} = ${esc(p.price.date)} 종가 ${fmt(p.price.close)}원 × 보통주 ${fmt(p.shares.n)}주 (${esc(p.shares.asof)} 보고서)` : ''}
      ${ev && p.use.net != null && p.cap != null ? `<br>EV ${esc(eok(p.cap + p.use.net))} = 시가총액 + 순차입금 ${esc(eok(p.use.net))}${p.net && !p.typed.includes('net') ? ` (${p.net.plus.map((x) => `${esc(x.label)} ${esc(eok(x.v))}`).join(' + ') || '차입금 줄 없음'} − ${p.net.minus.map((x) => `${esc(x.label)} ${esc(eok(x.v))}`).join(' − ')}${p.net.lease ? ` · 리스부채 ${esc(eok(p.net.lease))}은 넣지 않음` : ''})` : p.typed.includes('net') ? ' (직접 넣음)' : ''}` : ''}
      ${how ? `<br>${esc(M.den)} ${esc(eok(m.den))} = ${esc(f.fy.slice(0, 7))} 사업연도 ${esc(eok(how[0]))} + 올해 누적 ${esc(eok(how[1]))} − 작년 같은 기간 ${esc(eok(how[2]))}` : f ? `<br>${esc(M.den)}: ${esc(f.end)} 보고서` : ''}</div>
      <ul class="lswhy">${((f && f.ev[den]) || []).filter(Boolean).map((e) => evLi(S.evs, `${M.den} — ${e.t}`, e)).join('')}${p.shares ? evLi(S.evs, `보통주 수 — ${p.shares.ev.t}`, p.shares.ev) : ''}${ev && p.net ? evLi(S.evs, '순차입금 — 재무상태표', p.net.ev) : ''}${p.price ? `<li>종가 — <a class="link" target="_blank" rel="noopener" href="${esc(p.price.url)}">야후 파이낸스 ↗</a></li>` : ''}${p.notes.map((n) => `<li>${esc(n)}</li>`).join('')}</ul>`;
  }

  function peerCard() {
    const r = S.r, st = (f, n) => `<tr class="kfmain"><td class="l">${n}</td><td></td><td></td><td></td>${r.mult.map((m) => `<td>${x1(r.stat[m.k][f])}</td>`).join('')}</tr>`;
    return `<div class="card"><div class="cardhead"><span>비교회사 배수</span><span class="muted">칸을 누르면 식과 근거</span></div>
      ${r.notes.map((n) => `<div class="alert warn">${esc(n)}</div>`).join('')}${S.lost.map((g) => `<div class="alert bad">${esc(g)}</div>`).join('')}
      <div class="scroll"><table class="bktable kftab mlpeer"><tr><th class="l">회사</th><th>시가총액</th><th>순차입금<small>백만원</small></th><th>EBITDA<small>백만원, 직접</small></th>${r.mult.map((m) => `<th>${esc(m.name)}</th>`).join('')}</tr>
      ${r.peers.map((p) => {
        const cc = p.corp.corp_code, o = S.peer[cc] || {}, on = S.open && S.open[0] === cc;
        return `<tr><td class="l"><b>${esc(p.corp.corp_name)}</b><small>${p.fin ? `${p.fin.fs === 'CFS' ? '연결' : '별도'} · ${esc(p.fin.kind)} ${esc(p.fin.end)}` : '실적 없음'}</small>${p.notes.length ? `<small class="warnc">알아 둘 것 ${p.notes.length}가지</small>` : ''}</td><td>${esc(eok(p.cap))}</td>
          <td><input data-p="${cc}:net" inputmode="decimal" value="${esc(o.net || '')}" placeholder="${p.net ? esc(mil(p.net.v)) : '읽지 못함'}" title="${esc(p.netwhy || '재무상태표에서 읽은 값 — 숫자를 넣으면 그 값을 씁니다')}"></td><td><input data-p="${cc}:ebitda" inputmode="decimal" value="${esc(o.ebitda || '')}" placeholder="—"></td>
          ${r.mult.map((m) => { const c = p.m[m.k]; return `<td><button class="kfcell${c.v == null ? ' none' : ''}${on && S.open[1] === m.k ? ' on' : ''}" data-m="${cc}:${m.k}" title="${esc(c.why || '누르면 식과 근거')}">${c.v == null ? (/적자/.test(c.why) ? '적자' : '—') : x1(c.v)}</button></td>`; }).join('')}</tr>
          ${on ? `<tr class="bkdetail"><td colspan="${4 + r.mult.length}">${detail(p, S.open[1])}</td></tr>` : ''}`;
      }).join('')}${st('hi', '최대')}${st('q3', 'Q3')}${st('med', '중앙값')}${st('q1', 'Q1')}${st('lo', '최소')}
      <tr><td class="l muted">배수를 낸 회사 수</td><td></td><td></td><td></td>${r.mult.map((m) => `<td>${r.stat[m.k].n}</td>`).join('')}</tr>
      ${r.mine ? `<tr class="mlme"><td class="l"><b>${esc(r.me.corp.corp_name)}</b><small>대상 회사 — 통계에 넣지 않음</small></td><td>${esc(eok(r.me.cap))}</td><td>${mil(r.use.net) || '—'}</td><td>${mil(r.use.ebitda) || '—'}</td>${r.mult.map((m) => `<td title="${esc(r.mine[m.k].why || '')}">${x1(r.mine[m.k].v)}</td>`).join('')}</tr>` : ''}</table></div></div>`;
  }

  function draw() {
    const r = S.r, out = $('#mlOut');
    out.classList.remove('hidden'); S.evs = [];
    $('#mlXlsx').disabled = false;
    out.innerHTML = `<div class="card"><div class="cardhead"><span>${esc(r.me ? r.me.corp.corp_name : '대상 회사')} 가치 범위</span><span class="muted">기준일 ${esc(r.at)} · ${r.basis === 'ltm' ? '최근 12개월' : '사업연도'} 실적</span></div>
      <div class="kfopts"><div class="chips"><button class="chip${S.band === 'q' ? ' on' : ''}" data-band="q">사분위 범위</button><button class="chip${S.band === 'm' ? ' on' : ''}" data-band="m">최소 ~ 최대</button></div>
      ${r.use.shares ? `<div class="chips"><button class="chip${S.unit === 'eq' ? ' on' : ''}" data-unit="eq">지분가치</button><button class="chip${S.unit === 'ps' ? ' on' : ''}" data-unit="ps">한 주당</button></div>` : ''}</div>${field()}</div>${targetCard()}${peerCard()}`;
  }

  async function table() {
    S.r = await post('/api/multiple/table', state());
    draw();
  }
  async function again(keep) {
    if (S.running) return;
    S.running = true;
    const y = window.scrollY;
    try { await table(); if (keep) window.scrollTo(0, y); } catch (err) { toast(err.message, true); }
    S.running = false;
  }
  async function run() {
    const names = $('#mlPeers').value.split(/[\n,]+/).map((x) => x.trim()).filter(Boolean), me = $('#mlMe').value.trim();
    if (S.running) return;
    if (!names.length) { toast('비교회사를 한 곳 이상 넣어 주세요.', true); return; }
    if (names.length > 14) { toast('비교회사는 14곳까지 넣을 수 있습니다.', true); return; }
    S.running = true; $('#mlRun').disabled = true;
    Object.assign(S, { at: $('#mlAt').value, basis: $('#mlBasis').value, codes: [], me: '', lost: [], open: null, peer: {}, typed: {} });
    const todo = (me ? [[me, true]] : []).concat(names.map((n) => [n, false]));
    for (let i = 0; i < todo.length; i++) {
      const [nm, mine] = todo[i];
      $('#mlProg').textContent = `${i + 1}/${todo.length} ${nm} 읽는 중…`;
      try {
        const c = await bkFind(nm);
        await post('/api/multiple/one', { corp_code: c.corp_code, at: S.at, basis: S.basis });
        if (mine) S.me = c.corp_code; else if (c.corp_code !== S.me && !S.codes.includes(c.corp_code)) S.codes.push(c.corp_code);
      } catch (err) { S.lost.push(`${nm}: 넣지 못했습니다 — ${err.message}`); }
    }
    try {
      if (!S.codes.length) throw new Error(S.lost[0] || '읽은 비교회사가 없습니다.');
      $('#mlProg').textContent = '배수를 계산하는 중…';
      await table();
      $('#mlRules').open = false;
    } catch (err) { toast(err.message, true); }
    $('#mlProg').textContent = ''; S.running = false; $('#mlRun').disabled = false;
  }

  box.addEventListener('input', (e) => {
    const d = e.target.dataset;
    if (d.t) S.typed[d.t] = e.target.value;
    else if (d.p) { const [cc, k] = d.p.split(':'); (S.peer[cc] = S.peer[cc] || {})[k] = e.target.value; } else if (d.o) { const [i, k] = d.o.split(':'); S.own[+i][k] = e.target.value; }
  });
  box.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.target.dataset.t || e.target.dataset.p || e.target.dataset.o)) again(true); });
  box.addEventListener('change', (e) => { if (e.target.dataset.p && S.r) again(true); });
  box.addEventListener('click', async (e) => {
    if (S.r && evClick(S.evs, e)) return;
    const b = e.target.closest('button');
    if (!b) return;
    if (b.id === 'mlRun') run();
    else if (b.id === 'mlAgain') again(false).then(() => { if (S.r) $('#mlOut').scrollIntoView(); });
    else if (b.id === 'mlAdd') { S.own.push({ name: '', lo: '', hi: '' }); draw(); }
    else if (b.dataset.del) { S.own.splice(+b.dataset.del, 1); if (!S.own.length) S.own.push({ name: '', lo: '', hi: '' }); again(true); }
    else if (b.dataset.band) { S.band = b.dataset.band; again(true); }
    else if (b.dataset.unit) { S.unit = b.dataset.unit; draw(); }
    else if (b.dataset.m) { const v = b.dataset.m.split(':'); S.open = S.open && S.open.join() === v.join() ? null : v; const y = window.scrollY; draw(); window.scrollTo(0, y); }
    else if (b.id === 'mlXlsx') {
      try {
        const r = await fetch('/api/multiple/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(state()) });
        if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || '엑셀을 만들지 못했습니다.');
        await saveFile(r, '가치비교.xlsx');
      } catch (err) { toast(err.message, true); }
    }
  });
}());
