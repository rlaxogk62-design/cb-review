/* ⑭ 분개 전수 분석 화면 — 계산은 jet.py (분개장 → 시산표 다시 만들기 · 부정 분개 시나리오 20 · 위험지표 9 · 벤포드). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 고른 파일은 이 화면에서 읽어 /api/jet/run 으로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * 처음 한 번만 파일을 보내고, 기준값·열을 바꿔 다시 분석할 때는 메모리에 남은 파일 번호(id)만 보낸다.
 * 확인함·메모는 이 화면의 변수에만 두고 조서 엑셀에 싣는다 (새로 고치면 사라짐).
 * app.js의 $, esc, fmt, toast, api, saveFile을 쓴다.
 */
'use strict';
(function () {
  const box = $('#jetTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';

  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const GTONE = { 고: 'bad', 중: 'warn', 저: '', '해당 없음': 'line0', '기간 밖': 'line0' };
  const TBTONE = { 일치: 'good', 불일치: 'bad', '이월 차이': 'warn', '분개 없음': 'warn', '시산표에 없음': 'warn' };
  const IND = ['I1', 'I2', 'I3', 'I4', 'I5', 'I6', 'I7', 'I8', 'I9'];
  const STEP = 100;
  const OPT = [               // [키, 이름, 단위·설명, 넓게]
    ['near', '기말 직전', '일 (S04)'], ['rev', '기말 뒤 되돌림', '일 (S19)'], ['unit', '끝자리 단위', '원 (S11)'], ['big', '기준 금액', '원 이상 (S17) · 비우면 못 봄'],
    ['rare_acct', '드문 계정', '전표 개 이하 (S12)'], ['rare_user', '드문 입력자', '전표 개 이하 (S13)'], ['h_from', '업무 시작', '시 (S08)'], ['h_to', '업무 끝', '시 (S08)'],
    ['short', '적요 없음', '글자 이하 (S09)'], ['g_hi', '고 등급', '점 이상'], ['g_mid', '중 등급', '점 이상'],
    ['words', '주의 낱말', '쉼표로 나눔 (S10)', 1], ['off', '쉬는 날 더하기', '회사 창립기념일 등 · 2025-04-04처럼 쉼표로 (S07)', 1],
    ['dc_dr', '차변 값', '차대 구분 열의 차변 표시 (예: 3)'], ['dc_cr', '대변 값', '차대 구분 열의 대변 표시 (예: 4)'],
  ];
  const jt = { je: null, tb: null, tbSend: false, tbClear: false, id: '', res: null, map: null, tbmap: null, manual: new Set(), sheet: '', tbsheet: '',
    marks: {}, open: new Set(), g: '', sc: '', shown: STEP, running: false, timer: null, rulesTouched: false, rulesSig: '', defaults: null };

  const cut = (s, n) => { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; };
  const won = (v) => (v == null || v === '' ? '<span class="muted">—</span>' : esc(fmt(v)));
  const pill = (t, tone) => `<span class="bkpill ${tone || ''}">${esc(t)}</span>`;

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">감사 수행 · 분개 테스트</div>
    <h1>분개장 전체를 위험 점수로 거르기</h1>
    <p>회사에서 받은 <b>분개장</b> 파일을 넣으면 전표를 모두 읽어 계정별 합계를 다시 만들고 <b>시산표</b>와 맞춰 봅니다.
      결산 후 입력·쉬는 날 입력·적요 없음·끝자리 0 금액 같은 <b>시나리오 20가지</b>로 전표를 고르고, 위험지표 9개에 걸린 수로 전표마다 점수를 매겨
      고·중·저로 나눕니다. 볼 전표에 확인 표시와 메모를 붙여 조서 엑셀로 받습니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="jtfiles">
      <div><label class="ctpick"><input type="file" id="jtJe" accept=".xlsx,.xlsm,.csv,.txt,.tsv"><span>분개장</span></label>
        <span id="jtJeName" class="muted">꼭 넣어야 합니다 — 엑셀(.xlsx)·CSV·TXT, 전표 줄마다 한 행</span></div>
      <div><label class="ctpick ghostpick"><input type="file" id="jtTb" accept=".xlsx,.xlsm,.csv,.txt,.tsv"><span>시산표</span></label>
        <span id="jtTbName" class="muted">넣으면 분개로 다시 만든 계정별 합계와 맞춰 봄</span>
        <button class="ghost hidden" id="jtTbOff">시산표 빼기</button></div>
    </div>
    <div class="bkform">
      <label>회계기간 시작<input id="jtStart" type="date"></label>
      <label>회계기간 끝<input id="jtEnd" type="date"></label>
      <span id="jtRange" class="muted jtrange"></span>
    </div>
    <details id="jtOpts" class="jtopts"><summary>기준값 — 기말 직전 일수 · 끝자리 단위 · 기준 금액 · 업무시간 · 주의 낱말 · 등급 <span class="muted">(바꾼 뒤 다시 분석)</span></summary>
      <div class="jtoptgrid">${OPT.map(([k, nm, u, w]) => `<label${w ? ' class="wide"' : ''}>${esc(nm)} <small>${esc(u)}</small><input data-o="${k}" autocomplete="off"></label>`).join('')}</div>
      <div id="jtSrc" class="jtsrc"></div>
      <button class="ghost" id="jtReset">처음 값으로</button>
    </details>
    <div class="scbar"><button id="jtGo" class="primary alt">분석하기</button><button id="jtXlsx" disabled>조서 엑셀</button><span id="jtProg" class="muted"></span></div>
    <div class="note">넣은 파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다 — PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다.
      회계기간을 넣지 않으면 기간에 기대는 시나리오는 '못 봄'으로 둡니다. 새로 고치면 결과와 메모가 사라지니 조서 엑셀을 받아 두세요.</div>
  </div>
  <details id="jtRules" class="card lsrules" open>
    <summary><span class="kicker">기준</span><span>무엇을 어떻게 고르나 — 시나리오 20 · 위험지표 9 · 등급</span><span id="jtRulesWhen" class="lsrules-when"></span></summary>
    <div id="jtRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>
  <div id="jtMapBox" class="card hidden"></div>
  <div id="jtResult" class="hidden"></div>`;

  /* ---------------------------------------------------------------- 기준표 (jet.criteria — 계산이 쓰는 같은 글) */
  function rulesDraw(o) {
    const sig = JSON.stringify(o);
    if (sig === jt.rulesSig) return;
    jt.rulesSig = sig;
    if (!jt.defaults) { jt.defaults = o.defaults; optsFill(o.defaults); }
    $('#jtRulesWhen').textContent = `원문 대조 ${o.checked}`;
    const sc = o.scn.map((r) => `<tr><td><b>${esc(r.code)}</b><small>${esc(r.ind || '점수에 안 넣음')}</small></td><td data-h="시나리오"><b>${esc(r.t)}</b><small>${esc(r.ref)}</small></td>`
      + `<td data-h="고르는 기준">${esc(r.rule)}</td></tr>`).join('');
    const ind = o.ind.map((r) => `<tr><td><b>${esc(r.code)}</b></td><td data-h="지표">${esc(r.t)}</td><td data-h="시나리오">${esc(r.sc.join(' · '))}</td><td data-h="근거">${esc(r.ref)}</td></tr>`).join('');
    const roles = o.roles.map((r) => `<tr><td><b>${esc(r.name)}</b></td><td data-h="있어야 하나">${esc(r.need)}</td><td data-h="알아보는 제목 (일부)">${esc(r.ex)}</td></tr>`).join('');
    const off = o.off;
    $('#jtRulesBody').innerHTML = `<p class="lsrules-say">${esc(o.isa)}</p>
      <div class="scroll"><table class="lsrule jtrule"><tr class="h"><th>코드</th><th>시나리오</th><th>고르는 기준 (처음 값)</th></tr>${sc}</table></div>
      <div class="scroll"><table class="lsrule jtrule"><tr class="h"><th>지표</th><th>이름</th><th>걸리는 시나리오</th><th>근거</th></tr>${ind}</table></div>
      <p class="lsrules-say"><b>점수·등급</b>: ${esc(o.grade)}</p>
      <details><summary>분개장 읽는 법 · 열 ${o.roles.length}가지</summary>
        <div class="scroll"><table class="lsrule jtrule"><tr class="h"><th>열</th><th>있어야 하나</th><th>알아보는 제목 (일부)</th></tr>${roles}</table></div>
        <ul>${o.read.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <details><summary>시산표 맞춰 보기</summary><ul>${o.tb.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <details><summary>쉬는 날 표 ${fmt(off.n)}일 (${esc(off.frm)} ~ ${esc(off.to)})</summary><p class="lsrules-say">${esc(off.say)}</p>
        <div class="jtdays">${off.days.map((d) => `<span>${esc(d.d)} <small>${esc(d.n)}</small></span>`).join('')}</div>
        <ul>${off.refs.map((r) => `<li><a class="link" target="_blank" rel="noopener" href="${esc(r.url)}">${esc(r.t)} ↗</a></li>`).join('')}</ul></details>
      <details><summary>벤포드 첫 자리 분석</summary><p class="lsrules-say">${esc(o.benford)}</p></details>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  $('#jtRules > summary').addEventListener('click', () => { jt.rulesTouched = true; });
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).jet;     // 웹: 빌드 때 넣어 둔 표를 먼저 그린다
  if (pre) rulesDraw(pre);
  api('/api/jet/rules').then(rulesDraw).catch(() => {
    if (!pre) $('#jtRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------------------------------------------------------------- 기준값 */
  function optsFill(d) {
    box.querySelectorAll('[data-o]').forEach((el) => {
      const v = d[el.dataset.o];
      el.value = v == null ? '' : (typeof v === 'number' && v >= 1000 ? fmt(v) : String(v));
    });
  }
  function opts() {
    const o = { start: $('#jtStart').value, end: $('#jtEnd').value, manual: [...jt.manual], sheet: jt.sheet, tbsheet: jt.tbsheet };
    box.querySelectorAll('[data-o]').forEach((el) => { o[el.dataset.o] = el.value.trim(); });
    return o;
  }
  $('#jtReset').addEventListener('click', () => { if (jt.defaults) optsFill(jt.defaults); jt.manual.clear(); srcDraw(); });
  function srcDraw() {
    const r = jt.res, el = $('#jtSrc');
    if (!r || !r.has || !r.has.src || !(r.srcvals || []).length) { el.innerHTML = ''; return; }
    el.innerHTML = `<div class="jtsrchead">수기 전표로 볼 '전표 구분' 값 <small class="muted">(S18 — 고른 뒤 다시 분석)</small></div>
      <div class="chips">${r.srcvals.map(([v, n]) => `<button class="chip${jt.manual.has(v) ? ' on' : ''}" data-src="${esc(v)}">${esc(v)} <small>${fmt(n)}</small></button>`).join('')}</div>`;
  }
  $('#jtSrc').addEventListener('click', (e) => {
    const b = e.target.closest('[data-src]');
    if (!b) return;
    const v = b.dataset.src;
    if (jt.manual.has(v)) jt.manual.delete(v); else jt.manual.add(v);
    b.classList.toggle('on', jt.manual.has(v));
  });

  /* ---------------------------------------------------------------- 넣기 */
  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  function picked(id, f, base) {
    const say = $('#' + id);
    say.textContent = f ? `${f.name} · ${f.size < 1024 ? '1KB 미만' : `${fmt(f.size / 1024)}KB`}` : base;
    say.classList.toggle('picked', !!f);
  }
  const JE0 = $('#jtJeName').textContent, TB0 = $('#jtTbName').textContent;
  $('#jtJe').addEventListener('change', (e) => {
    const f = e.target.files[0];
    if (!f) return;
    jt.je = f; jt.id = ''; jt.map = null; jt.sheet = ''; jt.res = null; jt.marks = {};
    if (jt.tb) jt.tbSend = true;                      // 새 분개장에는 시산표도 다시 보낸다
    picked('jtJeName', f, JE0);
    $('#jtRange').textContent = '';
  });
  $('#jtTb').addEventListener('change', (e) => {
    const f = e.target.files[0];
    if (!f) return;
    jt.tb = f; jt.tbSend = true; jt.tbClear = false; jt.tbmap = null; jt.tbsheet = '';
    picked('jtTbName', f, TB0);
    $('#jtTbOff').classList.remove('hidden');
  });
  $('#jtTbOff').addEventListener('click', () => {
    jt.tb = null; jt.tbSend = false; jt.tbClear = true; jt.tbmap = null; jt.tbsheet = '';
    $('#jtTb').value = '';
    picked('jtTbName', null, TB0);
    $('#jtTbOff').classList.add('hidden');
  });
  $('#jtGo').addEventListener('click', () => run());
  $('#jtXlsx').addEventListener('click', xlsx);

  function tick(t0, say) {
    clearInterval(jt.timer);
    const f = () => { $('#jtProg').textContent = `${say} ${Math.round((Date.now() - t0) / 1000)}초`; };
    f();
    jt.timer = setInterval(f, 1000);
  }
  async function run() {
    if (jt.running) return;
    if (!jt.je) { toast('분개장 파일을 넣어 주세요.', true); return; }
    jt.running = true; $('#jtGo').disabled = true;
    try {
      const body = { opts: opts() };
      if (jt.map) body.map = jt.map;
      if (jt.tbmap) body.tbmap = jt.tbmap;
      if (jt.id) body.id = jt.id;
      else { tick(Date.now(), '분개장 파일을 읽는 중…'); body.je = { name: jt.je.name, b64: await readB64(jt.je) }; }
      if (jt.tb && (jt.tbSend || !jt.id)) body.tb = { name: jt.tb.name, b64: await readB64(jt.tb) };
      if (jt.tbClear) body.tb_clear = true;
      tick(Date.now(), '전표를 모두 읽고 시나리오를 보는 중… (줄이 많으면 1~2분)');
      let r;
      try {
        r = await post('/api/jet/run', body);
      } catch (e) {
        if (body.id && /메모리에 없습니다/.test(e.message)) {          // 대시보드를 다시 켰으면 파일을 한 번 더 보낸다
          delete body.id;
          body.je = { name: jt.je.name, b64: await readB64(jt.je) };
          if (jt.tb) body.tb = { name: jt.tb.name, b64: await readB64(jt.tb) };
          r = await post('/api/jet/run', body);
        } else throw e;
      }
      jt.id = r.id; jt.tbSend = false; jt.tbClear = false;
      clearInterval(jt.timer);
      jt.res = r;
      if (r.need && r.need.length) {
        $('#jtProg').textContent = '';
        $('#jtXlsx').disabled = true;
        $('#jtResult').classList.add('hidden');
        if (!jt.rulesTouched) $('#jtRules').open = false;
        mapDraw(true);
        $('#jtMapBox').scrollIntoView({ behavior: 'smooth', block: 'start' });
        return;
      }
      jt.map = r.map;
      if (r.tb && r.tb.map) jt.tbmap = r.tb.map;
      jt.open = new Set(); jt.shown = STEP;
      $('#jtProg').textContent = `${r.made} · ${r.secs}초 · 점수 있는 전표 ${fmt(r.ranked)}개`;
      if (!jt.rulesTouched) $('#jtRules').open = false;
      $('#jtXlsx').disabled = false;
      $('#jtRange').innerHTML = `파일 날짜 ${esc(r.range.min)} ~ ${esc(r.range.max)} <button class="ghost" id="jtUseRange">이 날짜로 넣기</button>`;
      srcDraw();
      mapDraw(false);
      draw();
    } catch (e) {
      clearInterval(jt.timer);
      $('#jtProg').textContent = '';
      toast(e.message, true, 9000);
    } finally {
      jt.running = false; $('#jtGo').disabled = false;
    }
  }
  $('#jtRange').addEventListener('click', (e) => {
    if (e.target.id !== 'jtUseRange' || !jt.res) return;
    $('#jtStart').value = jt.res.range.min; $('#jtEnd').value = jt.res.range.max;
    toast('파일의 첫 날짜와 마지막 날짜를 넣었습니다 — 회계기간과 같은지 확인한 뒤 다시 분석해 주세요.');
  });
  async function xlsx() {
    if (!jt.res || !jt.res.rid || jt.running) return;
    const b = $('#jtXlsx'), keep = $('#jtProg').textContent;
    b.disabled = true;
    tick(Date.now(), '조서 엑셀을 만드는 중…');
    try {
      const r = await post('/api/jet/xlsx', { id: jt.res.rid, marks: jt.marks });
      await saveFile(r, '분개전수분석.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { clearInterval(jt.timer); $('#jtProg').textContent = keep; b.disabled = false; }
  }

  /* ---------------------------------------------------------------- 열 맞추기 */
  function sel(name, cols, cur, roles) {
    return roles.map(([k, nm]) => `<label>${esc(nm)}<select data-${name}="${k}"><option value="">(없음)</option>${cols.map((c) =>
      `<option value="${c.j}"${cur[k] === c.j ? ' selected' : ''}>${esc(cut(c.head, 18))}${c.ex.length ? ` — ${esc(cut(c.ex.join(' · '), 26))}` : ''}</option>`).join('')}</select></label>`).join('');
  }
  function mapDraw(need) {
    const r = jt.res, el = $('#jtMapBox');
    el.classList.remove('hidden');
    const sheets = (s, cur, id) => (s && s.length > 1
      ? `<label>시트<select id="${id}">${s.map((x) => `<option${x === cur ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label>` : '');
    const t = r.tb && r.tb.cols ? r.tb : null;
    const dc = need && r.need[0] === 'dcval';
    el.innerHTML = `<details class="lsrules jtmap"${need ? ' open' : ''}><summary><span class="kicker">열</span><span>열 맞추기 — 분개장 ${esc(r.file.name)}${r.file.sheet ? ` · 시트 ${esc(r.file.sheet)}` : ''} · 제목 ${r.file.head_row}째 줄</span>
        <span class="lsrules-when">${need ? '' : `금액: ${esc({ drcr: '차변·대변 두 열', dc: '금액 + 차대 구분', signed: '금액 한 열 (+ 차변 · − 대변)' }[r.mode] || '')}`}</span></summary>
      ${need ? `<div class="alert warn">${esc(r.say)}</div>` : ''}
      ${dc ? `<div class="bkform jtdc"><label>차변 값<input id="jtDcDr" value="${esc(box.querySelector('[data-o="dc_dr"]').value)}" placeholder="예: 3"></label>
        <label>대변 값<input id="jtDcCr" value="${esc(box.querySelector('[data-o="dc_cr"]').value)}" placeholder="예: 4"></label></div>` : ''}
      <div class="bkform">${sheets(r.file.sheets, r.file.sheet, 'jtSheet')}</div>
      <div class="jtmapgrid">${sel('m', r.cols, r.map || {}, r.roles)}</div>
      ${t ? `<div class="jtsrchead">시산표 ${esc(r.tb.name || '')}${t.layout ? ` <small class="muted">· ${esc(t.layout)}시산표로 읽음</small>` : ''}</div>
        <div class="bkform">${sheets(t.sheets, t.sheet, 'jtTbSheet')}</div>
        <div class="jtmapgrid">${sel('t', t.cols, t.map || {}, r.tbroles)}</div>` : ''}
      <div class="scbar"><button class="primary alt" id="jtReMap">이 열로 다시 분석</button><span class="muted">꼭: 전표번호 · 전표일자 · 계정코드나 계정과목 · 차변과 대변 (또는 금액)</span></div>
    </details>`;
  }
  $('#jtMapBox').addEventListener('change', (e) => {
    if (e.target.id === 'jtSheet') { jt.sheet = e.target.value; jt.map = null; run(); }
    if (e.target.id === 'jtTbSheet') { jt.tbsheet = e.target.value; jt.tbmap = null; run(); }
  });
  $('#jtMapBox').addEventListener('click', (e) => {
    if (e.target.id !== 'jtReMap') return;
    const m = {}, t = {};
    $('#jtMapBox').querySelectorAll('[data-m]').forEach((s) => { if (s.value !== '') m[s.dataset.m] = +s.value; });
    $('#jtMapBox').querySelectorAll('[data-t]').forEach((s) => { if (s.value !== '') t[s.dataset.t] = +s.value; });
    jt.map = m;
    if (Object.keys(t).length) jt.tbmap = t;
    const dr = $('#jtDcDr'), cr = $('#jtDcCr');
    if (dr) box.querySelector('[data-o="dc_dr"]').value = dr.value.trim();
    if (cr) box.querySelector('[data-o="dc_cr"]').value = cr.value.trim();
    run();
  });

  /* ---------------------------------------------------------------- 결과 */
  function basicHtml(r) {
    const b = r.basic;
    const bal = Math.abs(b.dr - b.cr) < 1;
    const cells = [['읽은 줄', fmt(b.lines)], ['전표', fmt(b.ents)], ['기간 안 전표', fmt(b.inper)], ['기간 밖 전표', fmt(b.out)],
      ['기간 안 차변 합계', fmt(b.dr)], ['기간 안 대변 합계', `${fmt(b.cr)}${bal ? '' : ` <small class="bad">차이 ${fmt(b.dr - b.cr)}</small>`}`],
      ['차대 다른 전표', fmt(b.unbalanced)], ['뺀 합계 줄', fmt(b.total || 0)]];
    return `<div class="jtbasic">${cells.map(([k, v]) => `<div><small>${k}</small><b>${v}</b></div>`).join('')}</div>`;
  }
  function gradeHtml(r) {
    const tot = r.grades.reduce((s, g) => s + g.n, 0) || 1;
    return `<div class="scroll"><table class="bktable jtgrade"><tr><th class="l">위험 등급</th><th>전표 수</th><th>비율</th><th>금액 합계</th></tr>
      ${r.grades.map((g) => `<tr class="jtgr" data-g="${esc(g.g)}"><td class="l">${pill(g.g, GTONE[g.g])}</td><td>${fmt(g.n)}</td><td>${fmt(g.n / tot * 100, 1)}%</td><td>${fmt(g.amt)}</td></tr>`).join('')}
      </table></div><div class="note">본 지표 <b>${r.seen_n} / 9</b> — 전표 점수는 본 지표 가운데 걸린 수입니다. 고 = ${r.opts.g_hi}점 이상 · 중 = ${r.opts.g_mid}점 이상 · 저 = 1점 이상.</div>`;
  }
  function indHtml(r) {
    return `<div class="scroll"><table class="bktable jtind"><tr><th class="l">지표</th><th class="l">본 것</th><th>전표 수</th><th>금액 합계</th></tr>
      ${r.ind.map((x) => `<tr><td class="l"><b>${esc(x.code)}</b> ${esc(x.t)}<small>${esc(x.sc.join(' · '))} · ${esc(x.ref)}</small></td>
        <td class="l">${x.seen ? (x.why ? `${pill('일부', 'warn')}<small>${esc(x.why)}</small>` : pill('봄', 'good')) : `${pill('못 봄', 'line0')}<small>${esc(x.why)}</small>`}</td>
        <td>${x.seen ? fmt(x.n) : ''}</td><td>${x.seen ? fmt(x.amt) : ''}</td></tr>`).join('')}</table></div>`;
  }
  function scnHtml(r) {
    return `<div class="scroll"><table class="bktable jtscn"><tr><th class="l">시나리오</th><th class="l">고르는 기준</th><th>전표 수</th><th>금액 합계</th></tr>
      ${r.scn.map((x) => `<tr class="jtsc${jt.sc === x.code ? ' on' : ''}${x.seen && x.n ? '' : ' none'}" data-sc="${x.seen && x.n ? esc(x.code) : ''}">
        <td class="l"><b>${esc(x.code)}</b> ${esc(x.t)}<small>${esc(x.ref)}</small></td>
        <td class="l">${esc(x.rule)}${x.why ? `<small>${x.seen ? '' : '못 봄 — '}${esc(x.why)}</small>` : ''}</td>
        <td>${x.seen ? fmt(x.n) : pill('못 봄', 'line0')}</td><td>${x.seen && x.n ? fmt(x.amt) : ''}</td></tr>`).join('')}</table></div>
      <div class="note">시나리오 줄을 누르면 아래 목록이 그 시나리오의 전표로 바뀝니다 (금액 큰 순 — 화면에는 시나리오마다 100개까지, 조서 엑셀 '추출 전표' 시트에는 모두).</div>`;
  }
  function tbHtml(t) {
    if (!t) return '';
    if (t.error) return `<h3 class="jth">시산표 맞춰 보기</h3><div class="alert warn">${esc(t.error)}</div>`;
    if (t.need && t.need.length) return `<h3 class="jth">시산표 맞춰 보기</h3><div class="alert warn">시산표에서 ${t.need[0] === 'acct' ? '계정 열' : '금액 열(기간 차변·대변 또는 잔액)'}을 찾지 못했습니다 — 위 열 맞추기에서 골라 주세요.</div>`;
    const cnt = t.cnt || {};
    const pills = ['일치', '불일치', '이월 차이', '분개 없음', '시산표에 없음'].filter((k) => cnt[k]).map((k) => `<span class="bkpill ${TBTONE[k]}">${esc(k)} ${fmt(cnt[k])}</span>`).join(' ');
    const rows = (t.rows || []).map((x) => `<tr><td class="l">${pill(x.res, TBTONE[x.res])}</td><td class="l">${esc(x.code)}<small>${esc(x.name)}</small></td>
      <td>${won(x.jdr)}<small>${won(x.jcr)}</small></td><td>${x.tdr == null ? (x.bal == null ? won(null) : `${won(x.bal)}<small>잔액</small>`) : `${won(x.tdr)}<small>${won(x.tcr)}</small>`}</td>
      <td>${won(x.diff)}</td><td class="l jtwhy">${esc(x.why)}</td></tr>`).join('');
    const tot = t.tot && t.tot.tdr != null ? `<div class="note">합계 — 분개 차변 ${fmt(t.tot.jdr)} · 대변 ${fmt(t.tot.jcr)} / 시산표 차변 ${fmt(t.tot.tdr)} · 대변 ${fmt(t.tot.tcr)}</div>` : '';
    return `<h3 class="jth">시산표 맞춰 보기 <small class="muted">${esc(t.name || '')} · ${esc(t.by)}로 맞춤</small></h3>
      <div class="jtpills">${pills || '<span class="muted">맞춰 본 계정이 없음</span>'}</div>${t.say ? `<div class="note">${esc(t.say)}</div>` : ''}${tot}
      ${rows ? `<div class="scroll"><table class="bktable jttb"><tr><th class="l">결과</th><th class="l">계정</th><th>분개 차변<small>대변</small></th><th>시산표 차변<small>대변</small></th><th>차이</th><th class="l">까닭</th></tr>${rows}</table></div>` : '<p class="muted">모든 계정이 맞습니다.</p>'}
      ${t.more ? `<div class="note">다른 계정 ${fmt(t.more)}개 더 — 조서 엑셀에 모두 있습니다.</div>` : ''}${t.bad ? `<div class="note">시산표에서 숫자로 읽지 못한 칸 ${fmt(t.bad)}개 (0으로 둠)</div>` : ''}`;
  }
  function benHtml(b) {
    if (!b || !b.n) return '';
    const mx = Math.max(...b.rows.map((x) => Math.max(x[2], x[3])));
    return `<h3 class="jth">벤포드 첫 자리 <small class="muted">참고용 · 기간 안 줄 금액 ${fmt(b.n)}개</small></h3>
      <div class="scroll"><table class="bktable jtben"><tr><th>첫 자리</th><th>줄 수</th><th>실제</th><th>기대</th><th class="l">견줌 (진한 막대 = 실제 · 선 = 기대)</th></tr>
      ${b.rows.map(([d, c, a, e]) => `<tr><td>${d}</td><td>${fmt(c)}</td><td>${fmt(a * 100, 1)}%</td><td>${fmt(e * 100, 1)}%</td>
        <td class="l"><span class="jtbar"><i style="width:${(a / mx * 100).toFixed(1)}%"></i><b style="left:${(e / mx * 100).toFixed(1)}%"></b></span></td></tr>`).join('')}</table></div>
      <div class="note">평균절대편차(MAD) ${fmt(b.mad, 4)} → <b>${esc(b.verdict)}</b> (Nigrini 2012 표 7.1 — 0.006 · 0.012 · 0.015)</div>`;
  }
  function draw() {
    const r = jt.res, el = $('#jtResult');
    el.classList.remove('hidden');
    const warn = r.warn.length ? `<div class="alert warn"><ul>${r.warn.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></div>` : '';
    const per = r.opts.start || r.opts.end ? `${r.opts.start || '…'} ~ ${r.opts.end || '…'}` : '회계기간 안 넣음';
    el.innerHTML = `<div class="card"><div class="cardhead"><span class="kicker">결과</span> ${esc(r.file.name)} <span class="muted">${esc(per)} · ${esc(r.made)}</span></div>
        ${warn}${basicHtml(r)}${gradeHtml(r)}
        <h3 class="jth">위험지표 9개</h3>${indHtml(r)}
        <h3 class="jth">시나리오 20가지</h3>${scnHtml(r)}</div>
      <div class="card" id="jtListCard"></div>
      ${r.tb ? `<div class="card">${tbHtml(r.tb)}</div>` : ''}
      ${r.benford && r.benford.n ? `<div class="card">${benHtml(r.benford)}</div>` : ''}`;
    listDraw();
  }
  function rows() {
    const r = jt.res;
    let xs = r.entries;
    if (jt.sc) xs = xs.filter((x) => x.sc.includes(jt.sc)).sort((a, b) => Math.max(b.dr, b.cr) - Math.max(a.dr, a.cr));
    else xs = xs.filter((x) => x.score > 0 && (!jt.g || x.g === jt.g));
    return xs;
  }
  function listDraw() {
    const r = jt.res, el = $('#jtListCard');
    const xs = rows();
    const done = r.entries.filter((x) => (jt.marks[x.k] || {}).ok).length;
    const by = {};
    r.entries.forEach((x) => { if (x.score > 0) by[x.g] = (by[x.g] || 0) + 1; });
    const chips = [['', '점수 순 전체'], ['고', '고'], ['중', '중'], ['저', '저']].filter(([g]) => !g || by[g])
      .map(([g, nm]) => `<button class="chip${!jt.sc && jt.g === g ? ' on' : ''}" data-gf="${g}">${esc(nm)}${g ? ` <small>${fmt(by[g])}</small>` : ''}</button>`).join('');
    const scOn = jt.sc ? (r.scn.find((x) => x.code === jt.sc) || {}) : null;
    const head = `<tr><th class="l">등급</th><th class="l">지표</th><th class="l">전표</th><th class="l">입력</th><th>금액</th><th class="l">적요</th><th>확인</th></tr>`;
    const body = xs.slice(0, jt.shown).map(rowHtml).join('');
    const more = xs.length > jt.shown ? `<button class="ghost" id="jtMore">다음 ${fmt(Math.min(STEP, xs.length - jt.shown))}개 보기 (${fmt(jt.shown)} / ${fmt(xs.length)})</button>` : '';
    const cap = jt.sc ? (scOn.n > xs.length ? `<div class="note">${esc(jt.sc)} 전표 ${fmt(scOn.n)}개 가운데 금액 큰 ${fmt(xs.length)}개만 화면에 올렸습니다 — 조서 엑셀 '추출 전표' 시트에 모두 있습니다 (시나리오 열로 거름).</div>` : '')
      : (r.ranked > r.entries.filter((x) => x.score > 0).length ? `<div class="note">점수 있는 전표 ${fmt(r.ranked)}개 가운데 점수·금액 순 앞쪽만 화면에 올렸습니다 — 조서 엑셀 '추출 전표' 시트에 모두 있습니다.</div>` : '');
    el.innerHTML = `<div class="cardhead"><span class="kicker">전표</span> ${jt.sc ? `${esc(jt.sc)} ${esc(scOn.t || '')}` : '위험 점수 순'}
        <span class="muted">확인함 ${fmt(done)}</span>${jt.sc ? '<button class="ghost" id="jtScOff">시나리오 거르기 풀기</button>' : ''}</div>
      <div class="chips jtgf">${chips}</div>
      ${xs.length ? `<div class="scroll jtlistwrap"><table class="bktable jtlist">${head}${body}</table></div>${more}${cap}` : '<p class="muted">점수가 붙은 전표가 없습니다.</p>'}`;
  }
  function dots(x) {
    const r = jt.res, seen = Object.fromEntries(r.ind.map((i) => [i.code, i.seen]));
    return `<span class="jtdots" title="${esc(x.ind.join(' · '))}">${IND.map((i) => `<i class="${!seen[i] ? 'off' : x.ind.includes(i) ? 'on' : ''}"></i>`).join('')}</span>`;
  }
  function rowHtml(x) {
    const m = jt.marks[x.k] || {}, open = jt.open.has(x.k);
    return `<tr class="bkrow jtrow${open ? ' on' : ''}${m.ok ? ' done' : ''}" data-k="${esc(x.k)}">
      <td class="l">${pill(x.g || '해당 없음', GTONE[x.g || '해당 없음'])}<small>${x.score}점</small></td>
      <td class="l">${dots(x)}<small>${esc(x.sc.join(' '))}</small></td>
      <td class="l">${esc(x.d)}<small>${esc(x.no)}</small></td>
      <td class="l">${esc(x.u) || '<span class="muted">—</span>'}<small>${esc([x.ed && x.ed !== x.d ? x.ed : '', x.tm].filter(Boolean).join(' '))}</small></td>
      <td>${fmt(Math.max(x.dr, x.cr))}<small>${x.n}줄</small></td>
      <td class="l jtds">${esc(cut(x.ds, 60)) || '<span class="muted">(적요 없음)</span>'}</td>
      <td><label class="ftok"><input type="checkbox" data-ok="${esc(x.k)}"${m.ok ? ' checked' : ''}> 확인함</label></td></tr>
      ${open ? detail(x) : ''}`;
  }
  function detail(x) {
    const m = jt.marks[x.k] || {};
    const r = jt.res, sc = Object.fromEntries(r.scn.map((s) => [s.code, s]));
    const ln = x.ln.map(([c, nm, dr, cr, ds, pt]) => `<tr><td class="l">${esc(c)}<small>${esc(nm)}</small></td><td>${dr ? fmt(dr) : ''}</td><td>${cr ? fmt(cr) : ''}</td>
      <td class="l">${esc(ds)}${pt ? `<small>${esc(pt)}</small>` : ''}</td></tr>`).join('');
    return `<tr class="bkdetail"><td colspan="7"><div class="jtdet">
      <ul class="jtwhylist">${x.sc.map((c) => `<li><b>${esc(c)}</b> ${esc((sc[c] || {}).t || '')} <small>${esc((sc[c] || {}).rule || '')}</small></li>`).join('')}</ul>
      <div class="jtmeta">${[['입력자', x.u], ['승인자', x.a], ['전표 구분', x.s], ['입력일', x.ed], ['입력 시각', x.tm]].filter(([, v]) => v).map(([k, v]) => `<span><small>${k}</small> ${esc(v)}</span>`).join('')}</div>
      <div class="scroll"><table class="bktable jtln"><tr><th class="l">계정</th><th>차변</th><th>대변</th><th class="l">적요 · 거래처</th></tr>${ln}
        <tr class="jtsum"><td class="l">합계</td><td>${fmt(x.dr)}</td><td>${fmt(x.cr)}</td><td class="l">${x.more ? `<span class="muted">줄 ${fmt(x.more)}개 더 — 조서 엑셀 '전표 줄' 시트에 ${x.g === '고' || x.g === '중' ? '모두 있음' : '확인함을 누르거나 메모를 적으면 들어감'}</span>` : ''}</td></tr></table></div>
      <label class="ftmemo">메모 (조서 엑셀에 들어감)<input data-memo="${esc(x.k)}" value="${esc(m.memo || '')}" placeholder="본 증빙 · 회사 답변" autocomplete="off"></label>
    </div></td></tr>`;
  }

  $('#jtResult').addEventListener('click', (e) => {
    const gr = e.target.closest('tr.jtgr');
    if (gr) {
      const g = gr.dataset.g;
      if (g === '해당 없음') return;
      jt.g = g; jt.sc = ''; jt.shown = STEP; listDraw(); $('#jtListCard').scrollIntoView({ behavior: 'smooth', block: 'start' }); return;
    }
    const gf = e.target.closest('[data-gf]');
    if (gf) { jt.g = gf.dataset.gf; jt.sc = ''; jt.shown = STEP; listDraw(); $('#jtResult').querySelectorAll('tr.jtsc').forEach((t) => t.classList.remove('on')); return; }
    const sc = e.target.closest('tr.jtsc');
    if (sc) {
      if (!sc.dataset.sc) return;
      jt.sc = jt.sc === sc.dataset.sc ? '' : sc.dataset.sc; jt.shown = STEP;
      $('#jtResult').querySelectorAll('tr.jtsc').forEach((t) => t.classList.toggle('on', t.dataset.sc === jt.sc && !!jt.sc));
      listDraw();
      if (jt.sc) $('#jtListCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    if (e.target.id === 'jtScOff') { jt.sc = ''; jt.shown = STEP; $('#jtResult').querySelectorAll('tr.jtsc').forEach((t) => t.classList.remove('on')); listDraw(); return; }
    if (e.target.id === 'jtMore') { jt.shown += STEP; listDraw(); return; }
    if (e.target.closest('label.ftok, .ftmemo, a')) return;
    const tr = e.target.closest('tr.jtrow');
    if (!tr) return;
    const k = tr.dataset.k;
    if (jt.open.has(k)) jt.open.delete(k); else jt.open.add(k);
    const nx = tr.nextElementSibling;
    if (nx && nx.classList.contains('bkdetail')) nx.remove();
    tr.classList.toggle('on', jt.open.has(k));
    if (jt.open.has(k)) tr.insertAdjacentHTML('afterend', detail(jt.res.entries.find((x) => x.k === k)));
  });
  $('#jtResult').addEventListener('change', (e) => {
    const k = e.target.dataset.ok;
    if (k == null) return;
    const m = jt.marks[k] || (jt.marks[k] = {});
    m.ok = e.target.checked;
    const tr = e.target.closest('tr');
    if (tr) tr.classList.toggle('done', m.ok);
    const h = $('#jtListCard .cardhead .muted');
    if (h) h.textContent = `확인함 ${fmt(jt.res.entries.filter((x) => (jt.marks[x.k] || {}).ok).length)}`;
  });
  $('#jtResult').addEventListener('input', (e) => {
    const k = e.target.dataset.memo;
    if (k == null) return;
    (jt.marks[k] || (jt.marks[k] = {})).memo = e.target.value;
  });
})();
