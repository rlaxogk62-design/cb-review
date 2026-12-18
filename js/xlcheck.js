/* ㉔ 엑셀 수식 점검 화면 — 검사는 xlcheck.py. PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 고른 파일은 이 화면에서 읽어 /api/xlcheck/run 으로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * app.js의 $, esc, fmt, toast, api, saveFile을 쓴다.
 */
'use strict';
(function () {
  const box = $('#xcTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const STEP = 150, TN = { bad: '오류', warn: '살펴볼 것', info: '참고' };
  const S = { f: null, r: null, rules: null, sig: '', k: '', sh: '', n: STEP, open: -1, look: null, running: false };

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">엑셀 · 수식 점검</div>
    <h1>받은 엑셀의 수식에서 먼저 열어 볼 칸</h1>
    <p>엑셀을 넣으면 <b>이웃과 다른 수식, 수식 줄에 끼인 숫자, 합계에서 빠진 칸, 끊긴 참조, 순환참조</b>를 찾아 칸 이름과 까닭을 적습니다.
      줄을 누르면 그 칸 둘레의 값과 수식이 나옵니다. 파일은 저장하지 않고 바깥으로 보내지 않습니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="jtfiles"><div><label class="ctpick ghostpick" id="xcPick"><input type="file" id="xcFile" accept=".xlsx,.xlsm"><span>엑셀 파일</span></label><span id="xcName" class="muted">.xlsx · .xlsm (.xlsb는 엑셀에서 .xlsx 사본으로 저장한 뒤)</span></div></div>
    <div class="scbar"><button id="xcRun" class="primary alt">점검하기</button><button id="xcXlsx" disabled>점검 목록 엑셀</button><span id="xcProg" class="muted"></span></div>
    <div class="note">수식을 다시 계산하지 않고, 파일에 적힌 수식과 마지막으로 저장된 값만 봅니다. 새로 고치면 결과가 사라집니다.</div>
  </div>
  <details class="card lsrules" id="xcRules" open><summary><span class="kicker">기준</span><span>무엇을 의심하는지 — 검사 열 가지</span></summary><div id="xcRulesBody"></div></details>
  <div id="xcOut" class="hidden"></div>`;

  function rulesDraw(o) {
    if (S.sig === JSON.stringify(o)) return;
    S.sig = JSON.stringify(o); S.rules = o.rules;
    $('#xcRulesBody').innerHTML = `<div class="scroll"><table class="lsrule kfrule"><tr class="h"><th>검사</th><th>세기</th><th>찾는 것</th></tr>${o.rules.map((r) => `<tr><td><b>${esc(r.name)}</b></td><td><span class="bkpill ${r.tone}">${TN[r.tone]}</span></td><td>${esc(r.say)}</td></tr>`).join('')}</table></div>
      <ul class="kfhow">${o.how.map((x) => `<li>${esc(x)}</li>`).join('')}</ul><p class="lsrules-say"><b>읽는 것</b>: ${esc(o.read)}</p>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).xlcheck;
  if (pre) rulesDraw(pre);
  api('/api/xlcheck/rules').then(rulesDraw).catch(() => { if (!pre) $('#xcRulesBody').textContent = '기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.'; });

  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  const rows = () => S.r.hits.map((h, i) => [h, i]).filter(([h]) => (!S.k || h.k === S.k) && (!S.sh || h.sheet === S.sh));

  function grid(L, h) {
    return `<div class="scroll"><table class="xcgrid"><tr><th></th>${L.cols.map((c) => `<th>${c}</th>`).join('')}</tr>${L.rows.map((w) => `<tr><th>${w.r}</th>${w.cells.map((c, j) => {
      const inside = w.r >= h.r && w.r <= L.r2 && L.cols[j] >= '' && L.ci[j] >= h.c && L.ci[j] <= L.c2;
      return `<td class="${inside ? 'me' : ''}${c.f ? ' fx' : ''}">${esc(c.v)}${c.f ? `<small>${esc(c.f)}</small>` : ''}</td>`;
    }).join('')}</tr>`).join('')}</table></div>`;
  }
  function draw() {
    const r = S.r, out = $('#xcOut'), xs = rows();
    out.classList.remove('hidden');
    $('#xcXlsx').disabled = false;
    const nm = Object.fromEntries((S.rules || []).map((x) => [x.k, x.name]));
    const multi = r.sheets.length > 1;
    out.innerHTML = `<div class="card"><div class="cardhead"><span>${esc(r.name)}</span><span class="muted">값이 든 칸 ${fmt(r.cells)}개 · 시트 ${r.sheets.length}장 · ${r.sec}초</span></div>
      ${r.notes.map((n) => `<div class="alert warn">${esc(n)}</div>`).join('')}
      <p class="kfsay">${r.total ? `오류 ${fmt(r.tone.bad)}건 · 살펴볼 것 ${fmt(r.tone.warn)}건 · 참고 ${fmt(r.tone.info)}건을 찾았습니다.` : '의심 가는 칸을 찾지 못했습니다 — 계산 논리가 맞다는 뜻은 아닙니다.'}</p>
      <div class="scroll"><table class="bktable kftab"><tr><th class="l">시트</th><th>수식 칸</th><th>서로 다른 수식</th><th>숫자 칸</th><th>오류</th><th>살펴볼 것</th><th>참고</th></tr>
      ${r.sheets.map((s) => { const h = s.hits || {}; return `<tr><td class="l">${multi ? `<button class="kfcell${S.sh === s.name ? ' on' : ''}" data-sh="${esc(s.name)}" title="이 시트만 보기">${esc(s.name)}</button>` : esc(s.name)}${s.state !== 'visible' ? ' <span class="bkpill">숨김</span>' : ''}</td><td>${fmt(s.formulas)}</td><td>${fmt(s.kinds)}</td><td>${fmt(s.numbers)}</td><td>${h.bad ? `<b class="bad">${fmt(h.bad)}</b>` : '—'}</td><td>${h.warn ? `<b class="warnc">${fmt(h.warn)}</b>` : '—'}</td><td>${h.info ? fmt(h.info) : '—'}</td></tr>`; }).join('')}</table></div></div>
    ${r.total ? `<div class="card"><div class="cardhead">의심 가는 칸 <span class="muted">줄을 누르면 그 칸 둘레가 나옵니다</span></div>
      <div class="chips"><button class="chip${S.k ? '' : ' on'}" data-k="">모두<small>${fmt(r.total)}</small></button>${(S.rules || []).filter((x) => r.count[x.k]).map((x) => `<button class="chip${S.k === x.k ? ' on' : ''}" data-k="${x.k}">${esc(x.name)}<small>${fmt(r.count[x.k])}</small></button>`).join('')}${S.sh ? `<button class="chip on" data-sh="">시트: ${esc(S.sh)} ×</button>` : ''}</div>
      <div class="xcwrap"><table class="bktable xclist"><tr><th class="l">세기</th><th class="l">칸</th><th class="l">적힌 수식 · 값</th><th class="l">까닭</th></tr>
      ${xs.slice(0, S.n).map(([h, i]) => `<tr class="xcrow${S.open === i ? ' on' : ''}" data-i="${i}" tabindex="0"><td class="l"><span class="bkpill ${h.tone}">${TN[h.tone]}</span><small>${esc(nm[h.k] || h.k)}</small></td><td class="l"><b>${esc(h.ref || '—')}</b>${h.n > 1 ? `<small>${fmt(h.n)}칸</small>` : ''}${multi && h.sheet ? `<small>${esc(h.sheet)}</small>` : ''}</td>
        <td class="l xcf">${h.f ? `<code>${esc(h.f)}</code>` : ''}${h.want ? `<small>이웃 수식을 옮기면</small><code>${esc(h.want)}</code>` : ''}</td><td class="l">${esc(h.say)}</td></tr>${S.open === i ? `<tr class="bkdetail"><td colspan="4">${S.look ? grid(S.look, h) : h.sheet && h.r ? '<span class="muted">둘레를 읽는 중…</span>' : '<span class="muted">칸이 정해지지 않은 지적이라 둘레가 없습니다.</span>'}</td></tr>` : ''}`).join('')}</table></div>
      ${xs.length > S.n ? `<div class="scbar"><button id="xcMore">${fmt(Math.min(STEP, xs.length - S.n))}줄 더 보기</button><span class="muted">${fmt(xs.length)}줄 가운데 ${fmt(S.n)}줄</span></div>` : ''}
      ${r.total > r.hits.length ? `<p class="note">화면에는 앞의 ${fmt(r.hits.length)}건만 싣습니다 — 모두 보려면 점검 목록 엑셀을 받으세요.</p>` : ''}</div>` : ''}`;
  }
  const cn = (s) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  async function open(i) {
    if (S.open === i) { S.open = -1; draw(); return; }
    const h = S.r.hits[i];
    S.open = i; S.look = null; draw();
    if (!h.sheet || !h.r) return;
    try {
      const L = await post('/api/xlcheck/look', { id: S.r.id, sheet: h.sheet, r: h.r, c: h.c });
      const e = (h.ref.split(':')[1] || h.ref).match(/([A-Z]+)(\d+)/);
      L.ci = L.cols.map(cn); L.c2 = cn(e[1]); L.r2 = +e[2];
      if (S.open === i) { S.look = L; draw(); }
    } catch (err) { toast(err.message, true); }
  }
  async function run() {
    if (S.running) return;
    if (!S.f) { toast('엑셀 파일을 넣어 주세요.', true); return; }
    S.running = true; $('#xcRun').disabled = true; $('#xcProg').textContent = '수식을 읽는 중…';
    try {
      const r = await post('/api/xlcheck/run', { file: { name: S.f.name, b64: await readB64(S.f) } });
      Object.assign(S, { r, k: '', sh: '', n: STEP, open: -1, look: null });
      $('#xcRules').open = false; draw();
    } catch (err) { toast(err.message, true); }
    $('#xcProg').textContent = ''; S.running = false; $('#xcRun').disabled = false;
  }
  $('#xcFile').addEventListener('change', (e) => {
    S.f = e.target.files[0] || null;
    $('#xcName').textContent = S.f ? `${S.f.name} · ${fmt(S.f.size / 1024)}KB` : '.xlsx · .xlsm (.xlsb는 엑셀에서 .xlsx 사본으로 저장한 뒤)';
    $('#xcName').classList.toggle('picked', !!S.f); $('#xcPick').classList.toggle('ghostpick', !S.f);
  });
  box.addEventListener('keydown', (e) => { const t = e.target.closest('.xcrow'); if (t && e.key === 'Enter') open(+t.dataset.i); });
  box.addEventListener('click', async (e) => {
    const b = e.target.closest('button'), t = e.target.closest('.xcrow');
    if (!b) { if (t && !String(window.getSelection())) open(+t.dataset.i); return; }
    if (b.id === 'xcRun') run();
    else if (b.id === 'xcMore') { S.n += STEP; draw(); }
    else if (b.dataset.k != null) { S.k = b.dataset.k; S.n = STEP; S.open = -1; draw(); }
    else if (b.dataset.sh != null) { S.sh = S.sh === b.dataset.sh ? '' : b.dataset.sh; S.n = STEP; S.open = -1; draw(); }
    else if (b.id === 'xcXlsx') {
      try {
        const r = await fetch('/api/xlcheck/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ id: S.r.id }) });
        if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || '엑셀을 만들지 못했습니다.');
        await saveFile(r, '수식점검.xlsx');
      } catch (err) { toast(err.message, true); }
    }
  });
}());
