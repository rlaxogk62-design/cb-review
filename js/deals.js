/* ㉕ M&A 공시 연표 화면 — 읽기는 deals.py. PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 회사 이름·기간 → 합병·분할·양수도·지분 취득과 처분·경영권 공시를 시간 띠와 줄로. 줄을 누르면 공시에서 읽은 칸과 100% 환산 배수가 나온다.
 * app.js의 $, esc, fmt, toast, api, saveFile, bkFind, evLi, evA, evClick을 쓴다.
 */
'use strict';
(function () {
  const box = $('#dealTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const S = { r: null, cc: null, years: 3, g: '', sub: true, open: -1, evs: [], running: false, rules: '' };

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">거래 이력 · 합병·양수도·지분·경영권</div>
    <h1>이 회사가 사고팔고 합친 거래를 날짜순으로</h1>
    <p>회사 이름을 넣으면 <b>합병·분할·주식교환·영업과 자산 양수도·지분 취득과 처분·최대주주 변경</b> 공시를 골라 대상, 상대방, 금액을 옮겨 적습니다.
      지분 거래는 100%로 환산한 값과 순자산·매출·순이익 배수를 함께 냅니다. 정정 공시는 처음 공시의 줄에 합칩니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="bkform"><label class="grow">회사 이름 또는 종목코드<input id="dsName" placeholder="예: 회사A 또는 123456" autocomplete="off"></label>
      <label>기간<select id="dsYears"><option value="1">최근 1년</option><option value="3" selected>최근 3년</option><option value="5">최근 5년</option><option value="10">최근 10년</option></select></label></div>
    <div class="scbar"><button id="dsRun" class="primary alt">연표 만들기</button><button id="dsXlsx" disabled>연표 엑셀</button><span id="dsProg" class="muted"></span></div>
    <div class="note">공시 목록 네 종류와 거래 공시의 원문을 읽습니다. 원문은 한 번에 30건까지라, 공시가 많은 회사는 이어 읽기를 눌러야 다 채워집니다.</div>
  </div>
  <details class="card lsrules" id="dsRules" open><summary><span class="kicker">기준</span><span>어떤 공시를 고르고 값을 어떻게 옮기는지</span></summary><div id="dsRulesBody"></div></details>
  <div id="dsOut" class="hidden"></div>`;

  function rulesDraw(o) {
    if (S.rules === JSON.stringify(o)) return;
    S.rules = JSON.stringify(o);
    $('#dsRulesBody').innerHTML = `<div class="scroll"><table class="lsrule kfrule"><tr class="h"><th>묶음</th><th>고르는 공시</th></tr>${o.groups.map((g) => `<tr><td><b>${esc(g.name)}</b></td><td>${esc(g.say)}</td></tr>`).join('')}</table></div>
      <ul class="kfhow">${o.how.map((x) => `<li>${esc(x)}</li>`).join('')}</ul><p class="lsrules-say"><b>읽는 것</b>: ${esc(o.read)}</p>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).deals;
  if (pre) rulesDraw(pre);
  api('/api/deals/rules').then(rulesDraw).catch(() => { if (!pre) $('#dsRulesBody').textContent = '기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.'; });

  const eok = (v) => (v == null ? '—' : Math.abs(v) >= 1e8 ? `${fmt(v / 1e8, Math.abs(v) >= 1e11 ? 0 : 1)}억원` : `${fmt(v)}원`);
  const x2 = (v) => (v == null ? '—' : `${v.toFixed(2)}배`);
  const days = (s) => Date.parse(`${s}T00:00:00Z`) / 864e5;
  const shown = () => S.r.rows.map((r, i) => [r, i]).filter(([r]) => (!S.g || r.g === S.g) && (S.sub || !r.subco));
  const what = (r) => r.obj || r.who || r.filer || '';
  const label = (r) => `${r.date} ${r.kind}${what(r) ? ` — ${what(r)}` : ''}${r.amt != null ? ` · ${eok(r.amt)}` : ''}${r.off ? ' · 철회·해제' : ''}`;

  function strip() {
    const a = days(S.r.start), b = days(S.r.stop), at = (d) => Math.min(100, Math.max(0, ((days(d) - a) / (b - a)) * 100));
    const ticks = [];
    for (let y = +S.r.start.slice(0, 4) + 1; y <= +S.r.stop.slice(0, 4); y++) ticks.push([y, at(`${y}-01-01`)]);
    const xs = shown();
    return `<div class="dsstrip" role="img" aria-label="거래 공시를 날짜에 놓은 띠">${S.r.groups.filter((g) => !S.g || g.g === S.g).map((g) => {
      const lane = xs.filter(([r]) => r.g === g.g);
      let last = -9, up = 0;
      return `<div class="dslane"><b>${esc(g.name)}</b><div class="dstrack">${ticks.map(([, p]) => `<u style="left:${p}%"></u>`).join('')}${lane.slice().reverse().map(([r, i]) => {
        const p = at(r.date);
        up = p - last < 1.6 ? (up + 1) % 3 : 0; last = p;
        return `<button class="dsdot${r.off ? ' off' : ''}${r.side < 0 ? ' out' : ''}${S.open === i ? ' on' : ''}" style="left:${p}%;top:${[50, 24, 76][up]}%" data-go="${i}" title="${esc(label(r))}" aria-label="${esc(label(r))}"></button>`;
      }).join('')}</div></div>`;
    }).join('')}<div class="dslane dsaxis"><b></b><div class="dstrack">${ticks.map(([y, p]) => `<span style="left:${p}%">${y}</span>`).join('')}</div></div></div>
    <p class="note dskey"><span>산 것·합친 것·바뀐 것</span><span class="out">판 것</span><span class="off">철회·해제</span><i>점을 누르면 그 줄로 갑니다</i></p>`;
  }

  function detail(r) {
    const val = (f) => (f.kind === 'num' ? fmt(f.v) : f.kind === 'pct' ? `${fmt(f.v, 2)}` : esc(f.v));
    const m = r.mult;
    return `<div class="dsdet"><dl class="dsf">${r.f.map((f) => `<dt>${esc(f.label)}</dt><dd>${f.ev && f.ev.marks.length ? `<button class="kfcell" data-ev="${S.evs.push({ ev: f.ev, say: f.label }) - 1}" title="누르면 원문에서 이 칸을 보여 줍니다">${val(f)}</button>` : val(f)}</dd>`).join('') || '<dt>읽은 칸</dt><dd>없음 — 제목만 옮긴 공시입니다.</dd>'}</dl>
      ${m ? `<div class="dsmul"><b>100%로 환산하면</b>${m.full ? `<p>${esc(eok(m.full))}</p><small>${esc(eok(r.amt))} ÷ ${(m.share * 100).toFixed(2)}%</small>${m.fs ? `<table class="dsm"><tr><td>자본총계 ${esc(eok(m.fs.eq))}</td><td>${x2(m.pbr)}</td></tr><tr><td>매출액 ${esc(eok(m.fs.rev))}</td><td>${x2(m.psr)}</td></tr><tr><td>당기순이익 ${esc(eok(m.fs.ni))}</td><td>${m.per == null ? '적자' : x2(m.per)}</td></tr></table>` : `<small>${esc(m.why || '')}</small>`}` : `<small>계산하지 않음 — ${esc(m.why || '')}</small>`}</div>` : ''}
      <ul class="lswhy">${evLi(S.evs, '원문에서 확인', r.ev)}${r.also.map((a) => `<li>같은 거래의 다른 공시 — ${evA(S.evs, { rc: a.rc, t: `${a.t} (${a.date})` })}</li>`).join('')}</ul></div>`;
  }

  function draw() {
    const r = S.r, out = $('#dsOut'), xs = shown();
    out.classList.remove('hidden'); S.evs = [];
    $('#dsXlsx').disabled = !r.rows.length;
    const on = r.rows.filter((x) => !x.off), sum = (f) => on.filter(f).reduce((s, x) => s + (x.amt || 0), 0);
    const inn = on.filter((x) => x.side > 0 && x.amt != null), ou = on.filter((x) => x.side < 0 && x.amt != null);
    const subs = r.rows.some((x) => x.subco), mul = xs.filter(([x]) => x.mult && x.mult.full && !x.off);
    out.innerHTML = `<div class="card"><div class="cardhead"><span>${esc(r.corp.corp_name || '')}</span><span class="muted">${esc(r.start)} ~ ${esc(r.stop)}</span></div>
      ${r.notes.map((n) => `<div class="alert warn">${esc(n)}</div>`).join('')}${r.left ? '<div class="scbar"><button id="dsMore">이어 읽기</button></div>' : ''}
      ${r.rows.length ? `<p class="kfsay">거래 공시 ${fmt(r.rows.length)}건입니다.${inn.length ? ` 금액이 적힌 취득·양수는 ${fmt(inn.length)}건 ${esc(eok(sum((x) => x.side > 0)))}` : ''}${inn.length && ou.length ? ',' : ''}${ou.length ? ` 처분·양도는 ${fmt(ou.length)}건 ${esc(eok(sum((x) => x.side < 0)))}` : ''}${inn.length || ou.length ? '입니다 (철회·해제 빼고, 공시에 적힌 예정 금액).' : ''}</p>
      <div class="chips"><button class="chip${S.g ? '' : ' on'}" data-g="">모두<small>${fmt(r.rows.length)}</small></button>${r.groups.map((g) => [g, r.rows.filter((x) => x.g === g.g).length]).filter((x) => x[1]).map(([g, n]) => `<button class="chip${S.g === g.g ? ' on' : ''}" data-g="${g.g}">${esc(g.name)}<small>${fmt(n)}</small></button>`).join('')}${subs ? `<button class="chip${S.sub ? ' on' : ''}" data-sub="1">자회사 거래 포함</button>` : ''}</div>${strip()}`
      : '<p class="kfsay">이 기간에 거래 공시가 없습니다. 기간을 늘려 보세요.</p>'}</div>
    ${xs.length ? `<div class="card"><div class="cardhead">공시 <span class="muted">줄을 누르면 읽은 칸이 모두 나옵니다</span></div><div class="xcwrap"><table class="bktable dslist"><tr><th class="l">공시일</th><th class="l">종류</th><th class="l">대상 · 상대방</th><th>금액 · 비율</th></tr>
      ${xs.map(([x, i]) => `<tr class="dsrow${S.open === i ? ' on' : ''}${x.off ? ' off' : ''}" data-i="${i}" id="ds${i}" tabindex="0"><td class="l">${esc(x.date)}${x.day ? `<small>예정 ${esc(x.day)}</small>` : ''}</td>
        <td class="l"><b>${esc(x.kind)}</b>${x.subco ? '<small>자회사의 거래</small>' : ''}${x.off ? '<small><span class="bkpill">철회·해제</span></small>' : x.fixes ? `<small>정정 ${x.fixes}회</small>` : ''}</td>
        <td class="l">${esc(x.obj || x.who || x.filer || '—')}${x.obj && x.who ? `<small>상대방 ${esc(x.who)}</small>` : ''}${x.sell ? `<small>${x.key === 'owner' ? '변경 전' : '양도인'} ${esc(x.sell)}</small>` : ''}${x.note ? `<small class="warnc">${esc(x.note)}</small>` : ''}${x.skipped ? '<small class="warnc">원문 읽기 전 — 이어 읽기를 누르세요</small>' : ''}</td>
        <td>${x.amt != null ? `<b>${esc(eok(x.amt))}</b>` : x.ratio ? '' : '—'}${x.ratio ? `<small>${esc(x.ratio)}</small>` : ''}${x.pct != null ? `<small>지분율 ${fmt(x.pct, 2)}%</small>` : ''}</td></tr>${S.open === i ? `<tr class="bkdetail"><td colspan="4">${detail(x)}</td></tr>` : ''}`).join('')}</table></div></div>` : ''}
    ${mul.length ? `<div class="card"><div class="cardhead">지분 거래를 100%로 환산한 배수 <span class="muted">${fmt(mul.length)}건</span></div><div class="scroll"><table class="bktable kftab"><tr><th class="l">대상 회사</th><th>공시일</th><th>산(판) 지분</th><th>100% 환산</th><th>PBR</th><th>PSR</th><th>PER</th></tr>
      ${mul.map(([x]) => `<tr><td class="l">${esc(x.obj || '')}</td><td>${esc(x.date)}</td><td>${(x.mult.share * 100).toFixed(1)}%</td><td><button class="kfcell" data-ev="${S.evs.push({ ev: x.mult.ev, say: `${x.obj || ''} — 환산에 쓴 숫자` }) - 1}" title="누르면 환산에 쓴 숫자를 원문에서 보여 줍니다">${esc(eok(x.mult.full))}</button></td><td>${x2(x.mult.pbr)}</td><td>${x2(x.mult.psr)}</td><td>${x2(x.mult.per)}</td></tr>`).join('')}</table></div>
      <p class="note">요약 재무는 공시에 적힌 당해연도 값입니다. 경영권 프리미엄이나 소수지분 할인을 나누지 않은 값이라, 비교회사 배수로 쓰려면 거래의 성격을 먼저 확인하세요. 적자이면 PER을 비웁니다.</p></div>` : ''}`;
  }

  async function run(more) {
    const name = $('#dsName').value.trim();
    if (S.running) return;
    if (!more && !name) { toast('회사 이름이나 종목코드를 넣어 주세요.', true); return; }
    S.running = true; $('#dsRun').disabled = true;
    const t0 = Date.now(), tick = () => { $('#dsProg').textContent = `공시를 읽는 중… ${Math.round((Date.now() - t0) / 1000)}초`; }, h = setInterval(tick, 1000);
    tick();
    try {
      if (!more) { S.cc = (await bkFind(name)).corp_code; S.years = +$('#dsYears').value; }
      S.r = await post('/api/deals/run', { corp_code: S.cc, years: S.years });
      if (!more) { Object.assign(S, { g: '', sub: true, open: -1 }); $('#dsRules').open = false; }
      draw();
    } catch (err) { toast(err.message, true); }
    clearInterval(h); $('#dsProg').textContent = ''; S.running = false; $('#dsRun').disabled = false;
  }
  function open(i, go) {
    S.open = S.open === i && !go ? -1 : i; draw();
    if (go) { const el = $(`#ds${i}`); if (el) el.scrollIntoView({ block: 'center' }); }
  }
  box.addEventListener('keydown', (e) => { if (e.target.classList.contains('dsrow') && e.key === 'Enter') open(+e.target.dataset.i); });
  box.addEventListener('click', async (e) => {
    if (S.r && evClick(S.evs, e)) return;
    const b = e.target.closest('button'), t = e.target.closest('.dsrow');
    if (!b) { if (t && !String(window.getSelection())) open(+t.dataset.i); return; }
    if (b.id === 'dsRun') run(false);
    else if (b.id === 'dsMore') run(true);
    else if (b.dataset.go) open(+b.dataset.go, true);
    else if (b.dataset.g != null) { S.g = b.dataset.g; S.open = -1; draw(); }
    else if (b.dataset.sub) { S.sub = !S.sub; S.open = -1; draw(); }
    else if (b.id === 'dsXlsx') {
      try {
        const r = await fetch('/api/deals/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ corp_code: S.cc, years: S.years }) });
        if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || '엑셀을 만들지 못했습니다.');
        await saveFile(r, 'MA공시연표.xlsx');
      } catch (err) { toast(err.message, true); }
    }
  });
  $('#dsName').addEventListener('keydown', (e) => { if (e.key === 'Enter') run(false); });
}());
