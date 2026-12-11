/* ⑰ 매출 3-way 대사 화면 — 계산은 threeway.py (원장 ↔ 보조부 합계, 출하 · 송장 · 주문 짝짓기, 줄 안 계산). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 고른 파일은 이 화면에서 읽어 /api/threeway/run 으로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * 처음 한 번만 파일을 보내고, 열·기간·계정을 바꿔 다시 대사할 때는 메모리에 남은 파일 번호(id)만 보낸다.
 * 확인 표시·메모는 이 화면의 변수에만 두고 조서 엑셀에 싣는다 (새로 고치면 사라짐).
 * app.js의 $, esc, fmt, toast, api, saveFile을 쓴다.
 */
'use strict';
(function () {
  const box = $('#twTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';

  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const SLOTS = [['gl', '원장', '매출 계정 원장이나 분개장 — 일자 · 계정 · 거래처 · 차변 · 대변'],
    ['sub', '보조부', '판매 시스템의 매출 명세 — 일자 · 거래처 · 품목 · 수량 · 단가 · 금액'],
    ['inv', '송장', '세금계산서 목록 — 작성일자 · 승인번호 · 거래처 · 품목 · 수량 · 공급가액 · 주문번호 · 출하번호'],
    ['ship', '출하', '출하 · 출고 목록 — 출하일 · 출하번호 · 주문번호 · 거래처 · 품목 · 수량'],
    ['ord', '주문', '수주 목록 — 주문일 · 주문번호 · 거래처 · 품목 · 수량 · 단가 · 금액']];
  const SNAME = Object.fromEntries(SLOTS.map(([k, n]) => [k, n]));
  const ST = { bad: '차이', warn: '살펴볼 것', info: '참고', ok: '일치', unseen: '못 봄' };
  const TONE = { bad: 'bad', warn: 'warn', info: 'info', ok: 'good', unseen: 'line0' };
  const FIL = [['all', '모두'], ['bad', '차이'], ['warn', '살펴볼 것'], ['info', '참고'], ['undone', '확인 안 한 것']];
  const CUST_STEP = 60;
  const tw = { files: {}, id: '', send: true, res: null, maps: {}, sheets: {}, accts: null, marks: {}, open: new Set(), fil: {}, allc: {},
    running: false, timer: null, rulesTouched: false, rulesSig: '' };

  const won = (v) => (v == null || v === '' ? '<span class="muted">—</span>' : esc(fmt(v)));
  const pill = (t, tone) => `<span class="bkpill ${tone || ''}">${esc(t)}</span>`;
  const cut = (s, n) => { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; };
  const signed = (v) => (Math.abs(v || 0) < 0.5 ? '<span class="muted">0</span>' : `${v > 0 ? '+' : ''}${esc(fmt(v))}`);

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">매출 · 3-way 대사</div>
    <h1>매출 원장 · 보조부 · 송장 · 출하 · 주문을 맞대어 보기</h1>
    <p>회사에서 받은 목록을 넣으면 <b>원장과 보조부</b>(보조부가 없으면 송장)의 합계를 달마다 · 거래처마다 맞대고,
      <b>출하 · 송장 · 주문</b>을 번호로 짝지어 수량 · 단가 · 금액이 다른 건과 짝이 없는 건을 모읍니다.
      다섯 가지 가운데 있는 것만 넣으면 되고, 있는 것끼리만 맞댑니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="jtfiles twfiles">
      ${SLOTS.map(([k, nm, say]) => `<div><label class="ctpick ghostpick" data-pick="${k}"><input type="file" data-slot="${k}" accept=".xlsx,.xlsm,.csv,.txt,.tsv"><span>${nm}</span></label>
        <span id="twName-${k}" class="muted">${esc(say)}</span><button class="ghost hidden" data-clr="${k}">빼기</button></div>`).join('')}
    </div>
    <div class="bkform twopts">
      <label>기간 시작<input id="twStart" placeholder="예: 2025-01-01" autocomplete="off"></label>
      <label>기간 끝<input id="twEnd" placeholder="예: 2025-12-31" autocomplete="off"></label>
      <label>차이로 볼 금액 <small class="muted">원 이상</small><input id="twTol" value="1" autocomplete="off" inputmode="decimal"></label>
      <label>날짜 폭 <small class="muted">일 · 참조 번호 없을 때</small><input id="twDays" value="7" autocomplete="off" inputmode="numeric"></label>
    </div>
    <div class="scbar"><button id="twGo" class="primary alt">대사하기</button><button id="twXlsx" disabled>조서 엑셀</button><span id="twProg" class="muted"></span></div>
    <div class="note">두 가지 이상 넣어야 맞댈 수 있습니다 (엑셀 .xlsx · CSV · TXT, 한 줄에 한 품목). 넣은 파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다 —
      PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다. 새로 고치면 확인 표시와 메모가 사라지니 조서 엑셀을 받아 두세요.</div>
  </div>
  <details id="twRules" class="card lsrules" open>
    <summary><span class="kicker">기준</span><span>무엇을 맞대나 — 검사 6가지 · 짝짓는 번호 · 차이로 보는 것 · 근거 조항</span><span id="twRulesWhen" class="lsrules-when"></span></summary>
    <div id="twRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>
  <div id="twMapBox" class="card hidden"></div>
  <div id="twResult" class="hidden"></div>`;

  /* ---------------------------------------------------------------- 기준표 (threeway.criteria — 계산이 쓰는 같은 글) */
  function rulesDraw(o) {
    const sig = JSON.stringify(o);
    if (sig === tw.rulesSig) return;
    tw.rulesSig = sig;
    $('#twRulesWhen').textContent = `원문 대조 ${o.checked}`;
    const checks = o.checks.map((x) => `<tr><td><b>${esc(x.name)}</b></td><td data-h="맞대는 것">${esc(x.what)}</td><td data-h="짝짓는 열쇠">${esc(x.key)}</td>`
      + `<td data-h="차이로 보는 것">${esc(x.diff)}</td><td data-h="근거">${esc(x.why)}</td></tr>`).join('');
    const roles = o.roles.map((s) => `<tr><td><b>${esc(s.name)}</b><small>${esc(s.say)}</small></td><td data-h="꼭 있어야 할 열">${esc(s.need)}</td>`
      + `<td data-h="알아보는 제목">${s.roles.map((r) => `<b>${esc(r.role)}</b> ${esc(r.ex)}`).join('<br>')}</td></tr>`).join('');
    $('#twRulesBody').innerHTML = `<p class="lsrules-say">${esc(o.how)}</p>
      <div class="scroll twrulewrap"><table class="lsrule twrule"><tr class="h"><th>검사</th><th>맞대는 것</th><th>짝짓는 열쇠</th><th>차이로 보는 것</th><th>근거</th></tr>${checks}</table></div>
      <details><summary>파일마다 읽는 열</summary>
        <div class="scroll twrulewrap"><table class="lsrule twrule"><tr class="h"><th>파일</th><th>꼭 있어야 할 열</th><th>알아보는 제목 (앞의 몇 개)</th></tr>${roles}</table></div></details>
      <details><summary>고칠 수 있는 기준</summary><ul>${o.opts.map((x) => `<li><b>${esc(x.name)}</b> — ${esc(x.say)}</li>`).join('')}</ul></details>
      <details><summary>원장에서 매출로 보는 계정</summary><p class="lsrules-say">${esc(o.acct)}</p></details>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <p class="lsrules-say"><small class="muted">근거: ${esc(o.src)}</small></p>`;
  }
  $('#twRules > summary').addEventListener('click', () => { tw.rulesTouched = true; });
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).threeway;      // 웹: 빌드 때 넣어 둔 표를 먼저 그린다
  if (pre) rulesDraw(pre);
  api('/api/threeway/rules').then(rulesDraw).catch(() => {
    if (!pre) $('#twRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------------------------------------------------------------- 넣기 */
  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  function reset() {
    Object.assign(tw, { id: '', send: true, res: null, accts: null, marks: {}, open: new Set(), fil: {}, allc: {} });
    $('#twXlsx').disabled = true;
    $('#twResult').classList.add('hidden');
    $('#twMapBox').classList.add('hidden');
    $('#twProg').textContent = '';
  }
  function slotSay(k) {
    const f = tw.files[k], say = $(`#twName-${k}`), pick = box.querySelector(`[data-pick="${k}"]`);
    const def = SLOTS.find((x) => x[0] === k)[2];
    say.textContent = f ? `${f.name} · ${f.size < 1024 ? '1KB 미만' : `${fmt(f.size / 1024)}KB`}` : def;
    say.classList.toggle('picked', !!f);
    pick.classList.toggle('ghostpick', !f);
    box.querySelector(`[data-clr="${k}"]`).classList.toggle('hidden', !f);
  }
  box.querySelector('.twfiles').addEventListener('change', (e) => {
    const k = e.target.dataset.slot;
    if (!k) return;
    const f = e.target.files[0];
    if (!f) return;
    tw.files[k] = f;
    delete tw.maps[k]; delete tw.sheets[k];
    e.target.value = '';
    slotSay(k);
    reset();
  });
  box.querySelector('.twfiles').addEventListener('click', (e) => {
    const k = e.target.dataset.clr;
    if (!k) return;
    delete tw.files[k]; delete tw.maps[k]; delete tw.sheets[k];
    slotSay(k);
    reset();
  });
  $('#twGo').addEventListener('click', () => run());
  $('#twXlsx').addEventListener('click', xlsx);
  const opts = () => ({ start: $('#twStart').value.trim(), end: $('#twEnd').value.trim(), tol: $('#twTol').value.trim(), days: $('#twDays').value.trim(), accts: tw.accts });
  async function allFiles() {
    const out = {};
    for (const [k] of SLOTS) if (tw.files[k]) out[k] = { name: tw.files[k].name, b64: await readB64(tw.files[k]) };
    return out;
  }
  function tick(t0, say) {
    clearInterval(tw.timer);
    const f = () => { $('#twProg').textContent = `${say} ${Math.round((Date.now() - t0) / 1000)}초`; };
    f();
    tw.timer = setInterval(f, 1000);
  }
  async function run() {
    if (tw.running) return;
    if (Object.keys(tw.files).length < 2) { toast('두 가지 이상 넣어 주세요 — 원장 · 보조부 · 송장 · 출하 · 주문 가운데.', true); return; }
    tw.running = true; $('#twGo').disabled = true;
    try {
      const body = { opts: opts(), maps: tw.maps, sheets: tw.sheets };
      if (tw.id && !tw.send) body.id = tw.id;
      else { tick(Date.now(), '파일을 읽는 중…'); body.files = await allFiles(); }
      tick(Date.now(), '목록을 맞대는 중… (줄이 많으면 1분 안팎)');
      let r;
      try {
        r = await post('/api/threeway/run', body);
      } catch (e) {
        if (body.id && /메모리에 없습니다/.test(e.message)) {          // 대시보드를 다시 켰으면 파일을 한 번 더 보낸다
          delete body.id;
          body.files = await allFiles();
          r = await post('/api/threeway/run', body);
        } else throw e;
      }
      tw.id = r.id; tw.send = false;
      clearInterval(tw.timer);
      tw.res = r;
      if (r.need && r.need.length) {
        $('#twProg').textContent = '';
        $('#twXlsx').disabled = true;
        $('#twResult').classList.add('hidden');
        if (!tw.rulesTouched) $('#twRules').open = false;
        mapDraw(true);
        $('#twMapBox').scrollIntoView({ behavior: 'smooth', block: 'start' });
        return;
      }
      tw.open = new Set(); tw.allc = {};
      $('#twProg').textContent = `${r.made} · ${r.sec}초`;
      if (!tw.rulesTouched) $('#twRules').open = false;
      $('#twXlsx').disabled = false;
      mapDraw(false);
      draw();
    } catch (e) {
      clearInterval(tw.timer);
      $('#twProg').textContent = '';
      toast(e.message, true, 9000);
    } finally {
      tw.running = false; $('#twGo').disabled = false;
    }
  }
  async function xlsx() {
    if (!tw.res || !tw.res.rid || tw.running) return;
    const b = $('#twXlsx'), keep = $('#twProg').textContent;
    b.disabled = true;
    tick(Date.now(), '조서 엑셀을 만드는 중…');
    try {
      const r = await post('/api/threeway/xlsx', { id: tw.res.rid, marks: tw.marks });
      await saveFile(r, '매출3way대사.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { clearInterval(tw.timer); $('#twProg').textContent = keep; b.disabled = false; }
  }

  /* ---------------------------------------------------------------- 열 맞추기 */
  function sel(slot, cols, cur, roles) {
    return roles.map(([k, nm]) => `<label>${esc(nm)}<select data-map="${slot}" data-role="${k}"><option value="">(없음)</option>${cols.map((c) =>
      `<option value="${c.j}"${cur[k] === c.j ? ' selected' : ''}>${esc(cut(c.head, 18))}${c.ex.length ? ` — ${esc(cut(c.ex.join(' · '), 26))}` : ''}</option>`).join('')}</select></label>`).join('');
  }
  function mapDraw(need) {
    const R = tw.res, el = $('#twMapBox');
    el.classList.remove('hidden');
    const needs = Object.fromEntries((R.need || []).map((x) => [x.slot, x.roles]));
    const parts = R.files.map((f) => `<div class="twmapf">
        <div class="jtsrchead">${esc(f.sname)} — ${esc(f.name)}${f.sheet ? ` · 시트 ${esc(f.sheet)}` : ''} · 제목 ${f.head_row}째 줄
          ${needs[f.slot] ? '' : `<small class="muted">· ${fmt(f.n)}줄${f.range ? ` · ${esc(f.range[0])} ~ ${esc(f.range[1])}` : ''}</small>`}</div>
        ${needs[f.slot] ? `<div class="alert warn">${esc(needs[f.slot].join(' · '))} 열을 찾지 못했습니다 — 아래에서 골라 주세요.</div>` : ''}
        ${f.sheets && f.sheets.length > 1 ? `<div class="bkform"><label>시트<select data-sheet="${f.slot}">${f.sheets.map((x) => `<option${x === f.sheet ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label></div>` : ''}
        <div class="jtmapgrid">${sel(f.slot, f.cols, f.map || {}, f.roles)}</div></div>`).join('');
    el.innerHTML = `<details class="lsrules jtmap"${need ? ' open' : ''}><summary><span class="kicker">열</span><span>열 맞추기 — 넣은 파일 ${R.files.length}개</span>
        <span class="lsrules-when">${need ? '' : '알아본 열이 틀리면 고쳐서 다시 대사'}</span></summary>
      ${parts}
      <div class="scbar"><button class="primary alt" id="twReMap">이 열로 다시 대사</button>
        <span class="muted">꼭: 원장은 차변 · 대변(또는 금액) · 보조부는 금액(또는 수량과 단가) · 송장 · 주문은 금액이나 수량 · 출하는 수량이나 금액</span></div>
    </details>`;
  }
  $('#twMapBox').addEventListener('change', (e) => {
    const k = e.target.dataset.sheet;
    if (!k) return;
    tw.sheets[k] = e.target.value;
    delete tw.maps[k];
    run();
  });
  $('#twMapBox').addEventListener('click', (e) => {
    if (e.target.id !== 'twReMap') return;
    const m = {};
    $('#twMapBox').querySelectorAll('[data-map]').forEach((s) => {
      const k = s.dataset.map;
      m[k] = m[k] || {};
      if (s.value !== '') m[k][s.dataset.role] = +s.value;
    });
    tw.maps = m;
    run();
  });

  /* ---------------------------------------------------------------- 결과 */
  function draw() {
    const R = tw.res, el = $('#twResult');
    el.classList.remove('hidden');
    const say = R.say.length ? `<div class="alert warn"><ul>${R.say.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></div>` : '';
    const files = R.files.map((f) => `<div><b>${esc(f.sname)}</b> ${esc(f.name)}<small>${fmt(f.n)}줄 읽음${R.used[f.slot] != null && R.used[f.slot] !== f.n ? ` · 맞댄 줄 ${fmt(R.used[f.slot])}` : ''}`
      + `${f.range ? ` · ${esc(f.range[0])} ~ ${esc(f.range[1])}` : ''}${f.total ? ` · 합계 줄 ${fmt(f.total)}개 뺌` : ''}</small></div>`).join('');
    const sum = R.checks.map((c) => `<tr class="twjump" data-to="${esc(c.k)}"><td class="l">${esc(c.name)}</td><td class="l">${pill(ST[c.st] || c.st, TONE[c.st])}</td><td class="l twsay">${esc(c.say)}</td></tr>`).join('');
    el.innerHTML = `<div class="card">
      <div class="cardhead"><span class="kicker">결과</span> 매출 3-way 대사 <span class="muted" id="twHeadSay"></span></div>
      <div class="ftdocs twdocs">${files}</div>
      ${say}
      <div class="scroll"><table class="bktable twsum"><tr><th class="l">검사</th><th class="l">판정</th><th class="l">결과</th></tr>${sum}</table></div>
      ${acctHtml(R)}
    </div>
    ${R.totals.map(totalHtml).join('')}
    ${R.pairs.map((p) => `<div class="card twsec" id="tw-${esc(p.code)}">${pairHtml(p)}</div>`).join('')}
    ${R.arith.map(arithHtml).join('')}`;
    headSay();
  }
  function headSay() {
    const el = $('#twHeadSay'), R = tw.res;
    if (!el || !R) return;
    const all = R.pairs.reduce((s, p) => s + (p.rows || []).length, 0) + R.arith.reduce((s, x) => s + (x.bad || []).length, 0);
    const n = Object.values(tw.marks).filter((m) => m.ok).length;
    el.textContent = `${R.made} · 확인함 ${fmt(n)} / ${fmt(all)}`;
  }
  function acctHtml(R) {
    if (!R.accts || !R.accts.length) return '';
    return `<details class="twacct"${R.accts.some((a) => a.on) ? '' : ' open'}><summary>원장에서 매출로 본 계정 — ${fmt(R.accts.filter((a) => a.on).length)}개 / ${fmt(R.accts.length)}개</summary>
      <div class="twaccts">${R.accts.map((a) => `<label><input type="checkbox" data-acct="${esc(a.name)}"${a.on ? ' checked' : ''}> ${esc(a.name)}
        <small class="muted">${fmt(a.net)} · ${fmt(a.n)}줄</small></label>`).join('')}</div>
      <div class="scbar"><button class="ghost" id="twAcctGo">고른 계정으로 다시 대사</button><span class="muted">순액 = 대변 − 차변. 처음 고른 것은 이름에 '매출'이 든 계정 (매출채권 · 매출원가 등은 뺌)</span></div></details>`;
  }
  function totalHtml(t) {
    const head = `<div class="cardhead"><span class="kicker">합계</span> ${esc(t.name)} ${pill(ST[t.st], TONE[t.st])}</div>`;
    if (!t.seen) return `<div class="card twsec" id="tw-${esc(t.code)}">${head}<p class="muted">못 봄 — ${esc(t.why)}</p></div>`;
    const A = SNAME[t.a], B = SNAME[t.b];
    const say = t.say.length ? `<div class="alert warn"><ul>${t.say.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></div>` : '';
    const months = t.months
      ? `<div class="scroll"><table class="bktable twnum"><tr><th class="l">달</th><th>${esc(A)}</th><th>${esc(B)}</th><th>차이 (${esc(B)} − ${esc(A)})</th></tr>
        ${t.months.map((x) => `<tr${x.bad ? ' class="twbad"' : ''}><td class="l">${esc(x.m)}</td><td>${won(x.a)}</td><td>${won(x.b)}</td><td>${signed(x.d)}</td></tr>`).join('')}</table></div>`
      : `<p class="muted">${esc(t.why_m)}</p>`;
    let custs = `<p class="muted">${esc(t.why_c)}</p>`;
    if (t.custs) {
      const all = tw.allc[t.code];
      const rows = all ? t.custs.slice(0, 2000) : t.custs.filter((x) => x.bad).slice(0, CUST_STEP);
      custs = `<div class="twcusthead">거래처마다 — 다른 곳 ${fmt(t.bad_c)}개 / ${fmt(t.custs.length)}개
          ${t.custs.length > t.bad_c ? `<button class="ghost" data-allc="${esc(t.code)}">${all ? '다른 곳만 보기' : '모든 거래처 보기'}</button>` : ''}</div>
        ${rows.length ? `<div class="scroll"><table class="bktable twnum"><tr><th class="l">거래처</th><th>${esc(A)}</th><th>${esc(B)}</th><th>차이</th></tr>
          ${rows.map((x) => `<tr${x.bad ? ' class="twbad"' : ''}><td class="l">${esc(x.c)}</td><td>${won(x.a)}</td><td>${won(x.b)}</td><td>${signed(x.d)}</td></tr>`).join('')}</table></div>`
          : '<p class="muted">거래처마다 합계가 모두 같습니다.</p>'}
        ${!all && t.bad_c > CUST_STEP ? `<p class="muted">다른 곳 ${fmt(t.bad_c)}개 가운데 차이가 큰 ${CUST_STEP}개만 — 나머지는 조서 엑셀에</p>` : ''}`;
    }
    return `<div class="card twsec" id="tw-${esc(t.code)}">${head}
      <div class="twtot"><div><small>${esc(A)} · ${esc(t.how[0])} · ${fmt(t.a_n)}줄</small><b>${won(t.a_sum)}</b></div>
        <div><small>${esc(B)} · ${esc(t.how[1])} · ${fmt(t.b_n)}줄</small><b>${won(t.b_sum)}</b></div>
        <div><small>차이 (${esc(B)} − ${esc(A)})</small><b class="${Math.abs(t.diff) >= tw.res.opts.tol ? 'bad' : ''}">${signed(t.diff)}</b></div></div>
      ${say}
      <div class="twgrids"><div><div class="twcusthead">달마다${t.months ? ` — 다른 달 ${fmt(t.bad_m)}개` : ''}</div>${months}</div><div>${custs}</div></div></div>`;
  }

  function sideHtml(s) {
    if (!s) return '<span class="muted">없음</span>';
    const bits = [s.date, s.qty != null ? `수량 ${fmt(s.qty)}` : '', s.amt != null ? fmt(s.amt) : ''].filter(Boolean);
    return `${esc(bits.join(' · ') || '—')}${s.cust ? `<small>${esc(s.cust)}</small>` : ''}`;
  }
  function pairShown(p, x) {
    const f = tw.fil[p.code] || 'all';
    if (f === 'all') return true;
    if (f === 'undone') return !(tw.marks[x.id] || {}).ok;
    return x.sev === f;
  }
  function pairHtml(p) {
    const head = `<div class="cardhead"><span class="kicker">짝짓기</span> ${esc(p.name)} ${pill(ST[p.st], TONE[p.st])}</div>`;
    if (!p.seen) return `${head}<p class="muted">못 봄 — ${esc(p.why)}</p>`;
    const A = SNAME[p.a], B = SNAME[p.b], c = p.count;
    const f = tw.fil[p.code] || 'all';
    const notes = p.notes.length ? `<div class="alert warn"><ul>${p.notes.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></div>` : '';
    const cnt = (k) => (k === 'all' ? p.rows.length : k === 'undone' ? p.rows.filter((x) => !(tw.marks[x.id] || {}).ok).length : c[k] || 0);
    const rows = p.rows.filter((x) => pairShown(p, x));
    const body = rows.length
      ? `<div class="scroll twlistwrap"><table class="bktable twpair"><tr><th class="l">판정</th><th class="l">번호 · 품목</th><th class="l">${esc(A)}</th><th class="l">${esc(B)}</th><th class="l">차이</th><th>확인함</th></tr>
        ${rows.map((x) => rowHtml(p, x)).join('')}</table></div>`
      : `<p class="muted">${p.rows.length ? '이 거름에 맞는 줄이 없습니다.' : '짝지은 줄이 모두 일치합니다.'}</p>`;
    return `${head}
      <div class="ftdocs"><div>짝짓는 열쇠: <b>${esc(p.key)}</b><small>일치 ${fmt(c.ok)} · 차이 ${fmt(c.bad)} · 살펴볼 것 ${fmt(c.warn)} · 참고 ${fmt(c.info)} — 일치한 줄은 조서 엑셀에만 싣습니다</small></div></div>
      ${notes}
      <div class="chips twfil" data-code="${esc(p.code)}">${FIL.map(([k, nm]) => `<button class="chip${f === k ? ' on' : ''}" data-f="${k}">${esc(nm)}<small>${fmt(cnt(k))}</small></button>`).join('')}</div>
      ${body}
      ${p.more ? `<p class="muted">화면에는 차이가 큰 ${fmt(p.rows.length)}줄만 보입니다 — 나머지 ${fmt(p.more)}줄은 조서 엑셀에 있습니다.</p>` : ''}`;
  }
  function rowHtml(p, x) {
    const m = tw.marks[x.id] || {};
    const open = tw.open.has(x.id);
    return `<tr class="bkrow twrow${open ? ' on' : ''}${m.ok ? ' done' : ''}" data-id="${esc(x.id)}" data-code="${esc(p.code)}">
      <td class="l">${pill(ST[x.sev], TONE[x.sev])}</td>
      <td class="l twkey"><b>${esc(x.key || '(번호 없음)')}</b>${x.item ? `<small>${esc(x.item)}</small>` : ''}</td>
      <td class="l twside" data-h="${esc(SNAME[p.a])}">${sideHtml(x.a)}</td><td class="l twside" data-h="${esc(SNAME[p.b])}">${sideHtml(x.b)}</td>
      <td class="l twsay" data-h="차이">${esc(x.say)}</td>
      <td><label class="ftok"><input type="checkbox" data-ok="${esc(x.id)}"${m.ok ? ' checked' : ''}> 확인함</label></td></tr>
      ${open ? detail(p, x) : ''}`;
  }
  function sideDet(nm, s) {
    if (!s) return `<div><b>${esc(nm)}</b> <span class="muted">— 짝이 없음</span></div>`;
    return `<div><b>${esc(nm)}</b> ${esc(s.nos.length ? s.nos.join(', ') : '번호 없음')}<small>${fmt(s.n)}줄 (파일의 ${s.lines.join(', ')}${s.n > s.lines.length ? ' …' : ''}째 줄)`
      + `${s.prices.length ? ` · 단가 ${s.prices.map((v) => fmt(v)).join(' · ')}` : ''}${s.cust ? ` · ${esc(s.cust)}` : ''}</small></div>`;
  }
  function detail(p, x) {
    const m = tw.marks[x.id] || {};
    return `<tr class="bkdetail"><td colspan="6"><div class="ftdet">
      <div class="ftwhy">${esc(x.say)}</div>
      <div class="ftdocs">${sideDet(SNAME[p.a], x.a)}${sideDet(SNAME[p.b], x.b)}</div>
      <label class="ftmemo">메모 (조서 엑셀에 들어감)<input data-memo="${esc(x.id)}" value="${esc(m.memo || '')}" placeholder="회사 답변 · 확인한 서류" autocomplete="off"></label>
    </div></td></tr>`;
  }

  function arithHtml(x) {
    const head = `<div class="cardhead"><span class="kicker">줄 안 계산</span> ${esc(x.name)} — 수량 × 단가와 금액 ${pill(ST[x.st || 'unseen'], TONE[x.st || 'unseen'])}</div>`;
    if (!x.seen) return `<div class="card twsec" id="tw-ar-${esc(x.slot)}">${head}<p class="muted">못 봄 — ${esc(x.why)}</p></div>`;
    if (!x.bad.length) return `<div class="card twsec" id="tw-ar-${esc(x.slot)}">${head}<p class="muted">${fmt(x.n)}줄 모두 수량 × 단가와 금액이 같습니다.</p></div>`;
    return `<div class="card twsec" id="tw-ar-${esc(x.slot)}">${head}
      <div class="scroll twlistwrap"><table class="bktable twar"><tr><th class="l">줄 · 일자 · 번호</th><th class="l">거래처 · 품목</th><th>수량 × 단가</th><th>금액</th><th>차이</th><th>확인함</th></tr>
      ${x.bad.map((b) => { const m = tw.marks[b.id] || {}; return `<tr class="${m.ok ? 'done' : ''}">
        <td class="l">${fmt(b.ln)}째 줄<small>${esc([b.date, b.no].filter(Boolean).join(' · '))}</small></td>
        <td class="l" data-h="거래처 · 품목">${esc(b.cust || '—')}<small>${esc(b.item || '')}</small></td>
        <td data-h="수량 × 단가">${esc(fmt(b.qty))} × ${esc(fmt(b.price))}<small>= ${esc(fmt(b.calc))}</small></td><td data-h="금액">${won(b.amt)}</td><td data-h="차이">${signed(b.d)}</td>
        <td><label class="ftok"><input type="checkbox" data-ok="${esc(b.id)}"${m.ok ? ' checked' : ''}> 확인함</label></td></tr>`; }).join('')}</table></div>
      ${x.more ? `<p class="muted">화면에는 ${fmt(x.bad.length)}줄만 — 나머지 ${fmt(x.more)}줄은 조서 엑셀에 있습니다.</p>` : ''}</div>`;
  }

  function pairOf(code) { return tw.res.pairs.find((p) => p.code === code); }
  function redrawPair(code) {
    const el = $(`#tw-${code}`);
    if (el) el.innerHTML = pairHtml(pairOf(code));
  }
  $('#twResult').addEventListener('click', (e) => {
    const j = e.target.closest('tr.twjump');
    if (j) { const el = $(`#tw-${j.dataset.to}`); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' }); return; }
    if (e.target.id === 'twAcctGo') {
      tw.accts = [...$('#twResult').querySelectorAll('[data-acct]')].filter((x) => x.checked).map((x) => x.dataset.acct);
      run(); return;
    }
    const ac = e.target.closest('[data-allc]');
    if (ac) {
      const code = ac.dataset.allc;
      tw.allc[code] = !tw.allc[code];
      const el = $(`#tw-${code}`);
      if (el) el.outerHTML = totalHtml(tw.res.totals.find((t) => t.code === code));
      return;
    }
    const fb = e.target.closest('.twfil .chip');
    if (fb) { const code = fb.parentElement.dataset.code; tw.fil[code] = fb.dataset.f; redrawPair(code); return; }
    if (e.target.closest('label.ftok, .ftmemo, a, button, input')) return;
    const tr = e.target.closest('tr.twrow');
    if (!tr) return;
    const id = tr.dataset.id, p = pairOf(tr.dataset.code);
    if (tw.open.has(id)) tw.open.delete(id); else tw.open.add(id);
    const nx = tr.nextElementSibling;
    if (nx && nx.classList.contains('bkdetail')) nx.remove();
    tr.classList.toggle('on', tw.open.has(id));
    if (tw.open.has(id)) tr.insertAdjacentHTML('afterend', detail(p, p.rows.find((x) => x.id === id)));
  });
  $('#twResult').addEventListener('change', (e) => {
    const id = e.target.dataset.ok;
    if (id == null) return;
    (tw.marks[id] || (tw.marks[id] = {})).ok = e.target.checked;
    const tr = e.target.closest('tr');
    if (tr) tr.classList.toggle('done', e.target.checked);
    headSay();
  });
  $('#twResult').addEventListener('input', (e) => {
    const id = e.target.dataset.memo;
    if (id == null) return;
    (tw.marks[id] || (tw.marks[id] = {})).memo = e.target.value;
  });
})();
