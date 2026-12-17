/* ⑬ 감사보고서 검산 화면 — 계산은 footing.py (합계검증·전기대사·주석대사·버전비교). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 공시: 회사 이름 → DART에서 그해·작년 감사보고서 원문을 받는다 (회사마다 3~5회 조회).
 * 내 PC 파일: 고른 파일을 이 화면에서 읽어 /api/footing/file 로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * 확인함·메모는 이 화면의 변수에만 두고 조서 엑셀에 싣는다 (새로 고치면 사라짐).
 * app.js의 $, esc, fmt, toast, api, saveFile, bkFind를 쓴다.
 */
'use strict';
(function () {
  const box = $('#footTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';

  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const CATS = [['foot', '합계검증'], ['prior', '전기대사'], ['notes', '주석대사'], ['ver', '버전비교']];
  const CAT = Object.fromEntries(CATS);
  const TONE = { 일치: 'good', 불일치: 'bad', 단수차이: 'warn', '다른 주석에서 찾음': 'warn', 추가: 'info', 수정: 'info', 삭제: 'info' };
  const ORDER = { foot: ['일치', '단수차이', '불일치'], prior: ['일치', '단수차이', '불일치', '짝 없음', '모호'],
    notes: ['일치', '다른 주석에서 찾음', '못 찾음'], ver: ['추가', '수정', '삭제'] };
  const COUNT_ONLY = ['짝 없음', '모호'];
  const SIDE = { foot: ['적힌 합계', '항목을 더한 값'], prior: ['올해 보고서의 전기', '작년 보고서의 당기'], notes: ['재무제표 금액', '주석 표에서 찾은 값'], ver: ['견줄 판', '이 판'] };
  const ROLE = { cur: '올해 보고서', prev: '작년 보고서', other: '견줄 판' };
  const STEP = 200;
  const ft = { mode: 'dart', res: null, g: 0, cat: '', hideSmall: false, open: new Set(), marks: {}, files: {}, running: false, shown: STEP,
    rulesTouched: false, rulesSig: '', timer: null, trail: {} };      // trail: 펼친 줄마다 따라간 근거 번호들 (돌아가기용)

  const cut = (s, n) => { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; };
  const num = (v) => (v == null || v === '' ? '' : typeof v === 'number' ? fmt(v, Math.abs(v % 1) > 1e-9 ? 2 : 0) : String(v));
  const val = (v, u) => (v == null || v === '' ? '<span class="muted">—</span>' : `${esc(num(v))}${u ? ` <small class="u">${esc(u)}</small>` : ''}`);
  const grp = () => (ft.res ? ft.res.groups[ft.g] : null);

  const y0 = new Date().getFullYear();
  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">감사 마무리 · 감사보고서</div>
    <h1>감사보고서 숫자를 표마다 검산</h1>
    <p>공시된 감사보고서를 회사 이름으로 부르거나 PC의 보고서 파일을 넣으면, 표마다 <b>합계</b>가 항목의 합과 같은지,
      올해 보고서의 <b>전기</b> 숫자가 작년 보고서의 당기 숫자와 같은지, 재무제표 '주석' 칸 번호의 <b>주석</b>에 같은 금액이 있는지 봅니다.
      두 판을 넣으면 달라진 칸도 찾습니다. 다른 곳은 표 위에 칠해 보여 주고, 확인 표시와 메모를 붙여 조서 엑셀로 받습니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="chips ftmode" role="tablist">
      <button class="chip on" data-m="dart">공시에서 부르기</button>
      <button class="chip" data-m="file">내 PC 파일 넣기</button>
    </div>
    <div id="ftDart" class="bkform">
      <label class="grow">회사 이름 또는 종목코드<input id="ftName" placeholder="예: 회사A 또는 123456" autocomplete="off"></label>
      <label>사업연도<select id="ftYear"><option value="">가장 최근 공시</option>${[1, 2, 3, 4].map((k) => `<option>${y0 - k}</option>`).join('')}</select></label>
    </div>
    <div id="ftFile" class="hidden">
      <div class="ftfiles">
        <div><label class="ctpick"><input type="file" id="ftCur" accept=".xml,.html,.htm,.zip,.dsd"><span>올해 보고서</span></label>
          <span id="ftCurName" class="muted">꼭 넣어야 합니다 — 합계검증·주석대사</span></div>
        <div><label class="ctpick ghostpick"><input type="file" id="ftPrev" accept=".xml,.html,.htm,.zip,.dsd"><span>작년 보고서</span></label>
          <span id="ftPrevName" class="muted">넣으면 전기대사</span></div>
        <div><label class="ctpick ghostpick"><input type="file" id="ftOther" accept=".xml,.html,.htm,.zip,.dsd"><span>견줄 판</span></label>
          <span id="ftOtherName" class="muted">같은 보고서의 다른 판(초안·수정본)을 넣으면 버전비교</span></div>
      </div>
      <div class="bkform"><label class="grow">회사 이름 (조서 엑셀 표지에만 씁니다 · 비워도 됨)<input id="ftCorp" autocomplete="off"></label></div>
    </div>
    <div class="scbar"><button id="ftStart" class="primary alt">검산하기</button><button id="ftXlsx" disabled>조서 엑셀</button><span id="ftProg" class="muted"></span></div>
    <div class="note" id="ftNoteDart">DART에서 그해 사업보고서에 붙은 감사보고서·연결감사보고서(사업보고서가 없으면 감사보고서 공시)와 작년 것을 받습니다 — 회사마다 3~5회 조회.</div>
    <div class="note hidden" id="ftNoteFile">DART XML·HTML, DART 원문 묶음(ZIP)·DSD를 읽습니다 (PDF·한글·워드는 읽지 않음). 넣은 파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다
      — PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다. 새로 고치면 결과와 메모가 사라지니 조서 엑셀을 받아 두세요.</div>
  </div>
  <details id="ftRules" class="card lsrules" open>
    <summary><span class="kicker">기준</span><span>무엇을 맞추고 어떻게 가르나 — 일치 · 단수차이 · 불일치</span><span id="ftRulesWhen" class="lsrules-when"></span></summary>
    <div id="ftRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>
  <div id="ftResult" class="card hidden"></div>`;

  /* ---------------------------------------------------------------- 기준표 (footing.criteria — 계산이 쓰는 같은 글) */
  function rulesDraw(o) {
    const sig = JSON.stringify(o);
    if (sig === ft.rulesSig) return;
    ft.rulesSig = sig;
    const rows = o.rows.map((r) => `<tr><td><b>${esc(r.name)}</b></td><td data-h="${esc(o.cols[0])}">${esc(r.what)}</td>`
      + `<td data-h="${esc(o.cols[1])}">${esc(r.ok)}</td><td data-h="${esc(o.cols[2])}">${esc(r.mid)}</td>`
      + `${r.bad === '—' ? `<td class="none" data-h="${esc(o.cols[3])}">—</td>` : `<td data-h="${esc(o.cols[3])}">${esc(r.bad)}</td>`}</tr>`).join('');
    $('#ftRulesWhen').textContent = '단수차이: 값 n개를 더하면 표시 단위로 (n+1)÷2까지';
    $('#ftRulesBody').innerHTML = `<div class="scroll"><table class="lsrule ftrule"><tr class="h"><th>검사</th>${o.cols.map((c) => `<th>${esc(c)}</th>`).join('')}</tr>${rows}</table></div>
      <p class="lsrules-say"><b>단수차이</b>: ${esc(o.tol)}</p>
      <p class="lsrules-say"><b>짝짓기</b>: ${esc(o.pairs)}</p>
      ${o.links ? `<p class="lsrules-say"><b>근거 따라가기</b>: ${esc(o.links)}</p>` : ''}
      <p class="lsrules-say"><b>읽는 것</b>: ${esc(o.read)}</p>
      <p class="lsrules-say">${esc(o.tested)}</p>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  $('#ftRules > summary').addEventListener('click', () => { ft.rulesTouched = true; });
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).footing;     // 웹: 빌드 때 넣어 둔 표를 먼저 그린다 (파이썬 엔진을 기다리지 않게)
  if (pre) rulesDraw(pre);
  api('/api/footing/rules').then(rulesDraw).catch(() => {
    if (!pre) $('#ftRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------------------------------------------------------------- 넣기 */
  box.querySelector('.ftmode').addEventListener('click', (e) => {
    const b = e.target.closest('.chip');
    if (!b || ft.running) return;
    ft.mode = b.dataset.m;
    box.querySelectorAll('.ftmode .chip').forEach((x) => x.classList.toggle('on', x === b));
    $('#ftDart').classList.toggle('hidden', ft.mode !== 'dart');
    $('#ftFile').classList.toggle('hidden', ft.mode !== 'file');
    $('#ftNoteDart').classList.toggle('hidden', ft.mode !== 'dart');
    $('#ftNoteFile').classList.toggle('hidden', ft.mode !== 'file');
  });
  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  [['ftCur', 'cur'], ['ftPrev', 'prev'], ['ftOther', 'other']].forEach(([id, k]) => {
    $('#' + id).addEventListener('change', (e) => {
      const f = e.target.files[0];
      ft.files[k] = f || null;
      const say = $('#' + id + 'Name');
      if (!say.dataset.base) say.dataset.base = say.textContent;
      say.textContent = f ? `${f.name} · ${fmt(f.size / 1024)}KB` : say.dataset.base;
      say.classList.toggle('picked', !!f);
    });
  });
  $('#ftName').addEventListener('keydown', (e) => { if (e.key === 'Enter') run(); });
  $('#ftStart').addEventListener('click', run);
  $('#ftXlsx').addEventListener('click', xlsx);

  function tick(t0, say) {
    clearInterval(ft.timer);
    const f = () => { $('#ftProg').textContent = `${say} ${Math.round((Date.now() - t0) / 1000)}초`; };
    f();
    ft.timer = setInterval(f, 1000);
  }
  async function run() {
    if (ft.running) return;
    let body, path;
    try {
      if (ft.mode === 'dart') {
        const name = $('#ftName').value.trim();
        if (!name) { toast('회사 이름이나 종목코드를 넣어 주세요.', true); return; }
        ft.running = true; $('#ftStart').disabled = true;
        tick(Date.now(), '회사를 찾는 중…');
        const c = await bkFind(name);
        body = { corp_code: c.corp_code, name: c.corp_name, year: $('#ftYear').value };
        path = '/api/footing/dart';
        tick(Date.now(), `${c.corp_name}: DART에서 감사보고서를 받아 검산하는 중… (10~60초)`);
      } else {
        if (!ft.files.cur) { toast('올해 보고서 파일을 넣어 주세요.', true); return; }
        ft.running = true; $('#ftStart').disabled = true;
        tick(Date.now(), '파일을 읽는 중…');
        body = { corp: $('#ftCorp').value.trim() };
        for (const k of ['cur', 'prev', 'other']) if (ft.files[k]) body[k] = { name: ft.files[k].name, b64: await readB64(ft.files[k]) };
        path = '/api/footing/file';
        tick(Date.now(), '검산하는 중… (보고서가 크면 1분까지)');
      }
      const r = await post(path, body);
      ft.res = r; ft.g = 0; ft.cat = ''; ft.open = new Set(); ft.marks = {}; ft.shown = STEP; ft.trail = {};
      clearInterval(ft.timer);
      const n = r.groups.reduce((s, g) => s + g.items.length + (g.more || 0), 0);
      $('#ftProg').textContent = `${r.made} · 확인할 곳 ${fmt(n)}곳`;
      if (!ft.rulesTouched) $('#ftRules').open = false;
      $('#ftXlsx').disabled = false;
      draw();
    } catch (e) {
      clearInterval(ft.timer);
      $('#ftProg').textContent = '';
      toast(e.message, true, 9000);
    } finally {
      ft.running = false; $('#ftStart').disabled = false;
    }
  }
  async function xlsx() {
    if (!ft.res) return;
    const b = $('#ftXlsx');
    b.disabled = true;
    try {
      const r = await post('/api/footing/xlsx', { id: ft.res.id, marks: ft.marks });
      await saveFile(r, '감사보고서검산.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { b.disabled = false; }
  }

  /* ---------------------------------------------------------------- 결과 */
  function sumTable(g) {
    const rows = CATS.map(([c, nm]) => {
      if (c === 'prior' && !g.has.prior) return `<tr><td class="l"><b>${nm}</b></td><td></td><td class="l muted">작년 보고서가 없어 하지 않음</td></tr>`;
      if (c === 'ver' && !g.has.other) return `<tr><td class="l"><b>${nm}</b></td><td></td><td class="l muted">견줄 판을 넣지 않음 — 내 PC 파일에서 두 판을 넣으면 봅니다</td></tr>`;
      const cnt = g.count[c] || {};
      const keys = ORDER[c].filter((k) => cnt[k]);
      const n = keys.filter((k) => !COUNT_ONLY.includes(k)).reduce((s, k) => s + cnt[k], 0);
      const pills = keys.map((k) => `<span class="bkpill ${COUNT_ONLY.includes(k) ? 'line0' : TONE[k] || ''}">${esc(k)} ${fmt(cnt[k])}</span>`).join(' ');
      return `<tr><td class="l"><b>${nm}</b></td><td>${c === 'ver' ? '' : fmt(n)}</td><td class="l">${pills || '<span class="muted">맞춰 볼 곳을 찾지 못함</span>'}</td></tr>`;
    }).join('');
    return `<div class="scroll"><table class="bktable ftsum"><tr><th class="l">검사</th><th>맞춰 본 곳</th><th class="l">결과</th></tr>${rows}</table></div>
      <div class="note">'짝 없음'(작년 보고서에 같은 이름의 줄이 없음)과 '모호'(짝이 여럿이라 고를 수 없음)는 세기만 하고 목록에 올리지 않습니다.</div>`;
  }
  function docLine(d) {
    const src = d.url ? `<a class="link" target="_blank" rel="noopener" href="${esc(d.url)}">${esc(d.src || d.name)} ↗</a>` : esc(d.src || d.name);
    return `<div><b>${esc(d.label)}</b> ${src}<small>${esc(d.name)}${d.fy ? ` · 사업연도 끝 ${esc(d.fy)}` : ''} · 단위 ${esc(d.unit)} · 숫자 표 ${fmt(d.tables)}개 · 주석 ${fmt(d.notes)}개</small></div>`;
  }
  function draw() {
    const R = ft.res, g = grp();
    if (!R || !g) return;
    const el = $('#ftResult');
    el.classList.remove('hidden');
    const tabs = R.groups.length > 1
      ? `<div class="chips ftgrp">${R.groups.map((x, i) => `<button class="chip${i === ft.g ? ' on' : ''}" data-g="${i}">${esc(x.kind)} 감사보고서</button>`).join('')}</div>` : '';
    const say = g.say.length ? `<div class="alert warn"><ul>${g.say.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></div>` : '';
    const byCat = {};
    g.items.forEach((it) => { byCat[it.cat] = (byCat[it.cat] || 0) + 1; });
    const chips = [['', '확인할 곳 전체', g.items.length], ...CATS.filter(([c]) => byCat[c]).map(([c, nm]) => [c, nm, byCat[c]])]
      .map(([c, nm, n]) => `<button class="chip${ft.cat === c ? ' on' : ''}" data-c="${c}">${esc(nm)} <small>${fmt(n)}</small></button>`).join('');
    const done = g.items.filter((it) => (ft.marks[it.key] || {}).ok).length;
    el.innerHTML = `<div class="cardhead"><span class="kicker">결과</span> ${esc(R.corp || '')}${R.year ? ` ${R.year}년` : ''} 감사보고서 검산
        <span class="muted">${esc(R.made)} · 확인함 ${fmt(done)} / ${fmt(g.items.length)}</span></div>
      ${tabs}<div class="ftdocs">${g.docs.map(docLine).join('')}</div>${sumTable(g)}${say}
      <div class="ftbar"><div class="chips ftcats">${chips}</div>
        <label class="ftsmall"><input type="checkbox" id="ftHide"${ft.hideSmall ? ' checked' : ''}> 단수차이 숨기기</label></div>
      <div id="ftList"></div>`;
    list();
  }
  function list() {
    const g = grp();
    const rows = g.items.filter((it) => (!ft.cat || it.cat === ft.cat) && !(ft.hideSmall && it.res === '단수차이'));
    const head = `<tr><th class="l">결과</th><th class="l">위치</th><th class="l">행 · 열</th><th>적힌 값</th><th>견준 값</th><th>차이</th><th>확인</th></tr>`;
    const body = rows.slice(0, ft.shown).map(rowHtml).join('');
    const more = rows.length > ft.shown ? `<button class="ghost" id="ftMore">다음 ${fmt(Math.min(STEP, rows.length - ft.shown))}곳 보기 (${fmt(ft.shown)} / ${fmt(rows.length)})</button>` : '';
    const cap = g.more ? `<div class="note">화면에는 확인할 곳을 ${fmt(g.items.length)}곳까지만 올렸습니다 — 나머지 ${fmt(g.more)}곳은 조서 엑셀에 모두 있습니다.</div>` : '';
    $('#ftList').innerHTML = rows.length
      ? `<div class="scroll"><table class="bktable fttable">${head}${body}</table></div>${more}${cap}`
      : '<p class="muted">이 묶음에는 확인할 곳이 없습니다 — 모두 일치했습니다.</p>';
    $('#ftList').querySelectorAll('.ftgwrap').forEach(focusCell);
  }
  function rowHtml(it) {
    const m = ft.marks[it.key] || {};
    const [la, lb] = it.kind === 'F' ? ['적힌 값', '계산한 값'] : SIDE[it.cat] || ['', ''];     // 표 안 계산식은 합계가 아니라 셈
    const dU = it.cat === 'prior' && it.ub && it.unit !== it.ub ? '원' : it.unit;
    const open = ft.open.has(it.key);
    return `<tr class="bkrow ftrow${open ? ' on' : ''}${m.ok ? ' done' : ''}" data-k="${esc(it.key)}">
      <td class="l"><span class="bkpill ${TONE[it.res] || ''}">${esc(it.res)}</span><small>${esc(CAT[it.cat] || '')}</small></td>
      <td class="l ftplace">${esc(tt(it.place))}${it.cap ? `<small>${esc(cut(it.cap, 70))}</small>` : ''}</td>
      <td class="l ftrc">${esc(it.row)}<small>${esc(it.col)}</small></td>
      <td>${val(it.a, it.cat === 'ver' ? '' : it.unit)}<small>${la}</small></td>
      <td>${val(it.b, it.cat === 'ver' ? '' : it.ub || it.unit)}<small>${lb}</small></td>
      <td>${it.diff == null ? '' : `${esc(num(it.diff))}<small>${esc(dU || '')}${it.tol ? ` · 허용 ${esc(num(it.tol))}` : ''}</small>`}</td>
      <td><label class="ftok"><input type="checkbox" data-ok="${esc(it.key)}"${m.ok ? ' checked' : ''}> 확인함</label></td></tr>
      ${open ? detail(it) : ''}`;
  }
  function detail(it) {
    const m = ft.marks[it.key] || {}, trail = ft.trail[it.key] || [];
    return `<tr class="bkdetail" data-k="${esc(it.key)}"><td colspan="7"><div class="ftdet">
      ${trail.length ? followHtml(grp(), it, trail) : baseHtml(grp(), it)}
      <label class="ftmemo">메모 (조서 엑셀에 들어감)<input data-memo="${esc(it.key)}" value="${esc(m.memo || '')}" placeholder="확인한 내용 · 회사 답변" autocomplete="off"></label>
    </div></td></tr>`;
  }
  function baseHtml(g, it) {                 // 처음 펼친 모습 — 왜 · 계산 과정 · 같이 볼 근거(중단영업 주석 등) · 표
    const where = it.other && it.cat !== 'foot' && it.other !== it.place
      ? `<div class="muted">${it.cat === 'notes' ? '찾은 곳' : it.cat === 'prior' ? '작년 보고서에서' : '위치'}: ${esc(it.other)}</div>` : '';
    const note = it.cat === 'notes' && it.note ? `<div class="muted">재무제표 '주석' 칸에 적힌 번호: ${esc(it.note)}</div>` : '';
    const e = it.ri != null ? g.rel[it.ri] : null;
    const extra = (it.rx || []).map((n) => {
      const r = g.rel[n];
      return `<div class="ftrel" data-rel="${n}"><div class="ftrelh"><span class="bkpill info">같이 볼 근거</span> <b>${esc(r.s)}</b></div>
        ${calcHtml(g, r) || `<div class="muted">이 주석 표에서 같은 이름의 줄을 찾지 못했습니다 — 표 전체를 엽니다.</div>`}
        <div><button class="ghost" data-ri="${n}">이 근거 따라가기 →</button></div></div>`;
    }).join('');
    return `${it.why ? `<div class="ftwhy">${esc(it.why)}</div>` : ''}${where}${note}
      ${e ? calcHtml(g, e, it.why) : ''}${extra}
      <div class="ftgrids">${(it.refs || []).map((r) => gridHtml(g, r, it.ri)).join('') || '<span class="muted">표를 그릴 수 없습니다.</span>'}</div>
      ${legend()}`;
  }
  function followHtml(g, it, trail) {        // 근거를 따라간 모습 — 지나온 길 · 그 근거의 계산 과정 · 그 근거의 표들
    const n = trail[trail.length - 1], e = g.rel[n];
    const name = (m) => {                    // 지나온 길 이름 — 근거 종류 + 줄 이름 (작년 보고서·견줄 판 안이면 앞에 붙임)
      const r = g.rel[m];
      if (r.c === 're') return '중단영업 주석';
      const a = r.x.find((y) => y[4] === 'a') || r.x[0], G = g.grids[`${a[0]}:${a[1]}`];
      const rn = G && a[2] >= 0 ? rowName(G, a[2]) : '';
      const kind = [a[0] !== 'cur' ? SHORT[a[0]] : '', r.c === 'link' ? r.r : KN[r.c] || ''].filter(Boolean).join(' ');
      return rn ? `${kind} · ${cut(rn, 16)}` : cut(r.s, 22);
    };
    const crumbs = [`<button class="link" data-back="0">처음 · ${esc(cut(it.row, 16))}</button>`]
      .concat(trail.map((m, k) => (k === trail.length - 1 ? `<b>${esc(name(m))}</b>` : `<button class="link" data-back="${k + 1}">${esc(name(m))}</button>`)))
      .join(' <span class="muted">›</span> ');
    const a = e.x.find((y) => y[4] === 'a') || e.x[0];
    return `<div class="ftcrumb"><button class="ghost" data-back="-1">← 돌아가기</button><span class="ftcrumbs">${crumbs}</span></div>
      <div class="ftrelh"><span class="bkpill ${TONE[e.r] || 'info'}">${esc(e.r)}</span> <b>${esc(e.s)}</b>
        <div class="muted">${esc(where(g, a))}</div></div>
      ${calcHtml(g, e)}
      <div class="ftgrids">${relRefs(e).map((r) => gridHtml(g, r, n)).join('')}</div>
      ${legend()}`;
  }
  const legend = () => `<div class="ftlegend"><span class="at">맞춰 본 칸</span><span class="hot">더한 칸 · 짝지은 칸</span>
    <span class="lk">밑줄 칸 — 누르면 그 칸의 근거 (합계·전기·주석·같은 값)</span></div>`;
  const DQ = (s) => encodeURIComponent(s).replace(/-/g, '%2D');
  function dartHref(G, r) {                  // 표 제목 → DART 화면에서 그 표가 든 목차 + 칠할 칸 (칸 순서·글자 뜻은 footing.py Doc.marks와 같음)
    if (!G.du) return '';
    const q = G.dq || '', seq = [], idx = new Map();
    G.rows.forEach((row, i) => row.forEach((x, j) => { if (x != null && x !== '') { idx.set(`${i},${j}`, seq.length); seq.push(x); } }));
    const ok = (n) => n != null && n >= 0 && !!q[n] && q[n] !== 'x';
    let n = [r.at, ...(r.hot || [])].filter(Boolean).map(([i, j]) => idx.get(`${i},${j}`)).find(ok);
    if (!ok(n)) n = [...q].findIndex((c) => c !== 'x');          // 보고 있던 칸을 칠할 수 없으면 같은 표의 다른 칸 — 그 표로는 데려간다
    if (!ok(n)) return G.du;
    const m = q[n], s = DQ(seq[n]), a = () => DQ(seq[n - 1]), b = () => DQ(seq[n + 1]);
    return `${G.du}#:~:text=${m === 'p' ? `${a()}-,${s}` : m === 's' ? `${s},-${b()}` : m === 'b' ? `${a()}-,${s},-${b()}` : s}`;
  }
  function gridHtml(g, r, cur) {
    const G = g.grids[`${r.doc}:${r.t}`];
    if (!G) return '';
    const ix = rix(g);
    const hot = new Set((r.hot || []).map(([a, b]) => `${a},${b}`));
    const at = r.at ? `${r.at[0]},${r.at[1]}` : '';
    const hs = new Set(G.h || []);
    const body = G.rows.map((row, i) => `<tr${hs.has(i) ? ' class="h"' : ''}>${row.map((c, j) => {
      const k = `${i},${j}`, l = ix.get(CK(r.doc, r.t, i, j)), lk = !!l && l.some(([n]) => n !== cur);
      const cls = [k === at ? 'at' : hot.has(k) ? 'hot' : '', lk ? 'lk' : ''].filter(Boolean).join(' ');
      return `<td${cls ? ` class="${cls}"` : ''}${lk ? ` data-c="${k}"` : ''}>${c == null ? '' : esc(c)}</td>`;
    }).join('')}</tr>`).join('');
    const du = dartHref(G, r), nm = esc(tt(G.title));
    return `<div class="ftg" data-d="${esc(r.doc)}" data-t="${r.t}"><div class="ftghead"><b>${esc(ROLE[r.doc] || '')}</b> ${du
      ? `<a class="ftdart" href="${esc(du)}" target="_blank" rel="noopener" title="DART 화면에서 이 표가 든 목차를 새 탭에 엽니다 — 보고 있던 칸의 숫자를 칠합니다"><span class="nm">${nm}</span> <span class="go">DART ↗</span></a>`
      : nm}${G.unit ? ` <span class="muted">· 단위 ${esc(G.unit)}</span>` : ''}
      ${G.cap ? `<small>${esc(cut(G.cap, 120))}</small>` : ''}</div><div class="ftgwrap"><table class="ftgrid">${body}</table></div></div>`;
  }

  /* ---------------------------------------------------------------- 근거 (footing.relations — 칸과 칸을 잇는 목록) */
  const CK = (d, t, i, j) => `${d}:${t}:${i}:${j}`;
  const RO = { a: '이 칸을 맞춰 본 검사', h: '이 칸을 계산에 쓴 검사', p: '이 칸과 짝지은 곳' };
  const KN = { foot: '검산', prior: '전기대사', notes: '주석대사', ver: '버전비교' };
  const SHORT = { prev: '작년', other: '견줄 판' };
  function rix(g) {                          // 칸 → [[근거 번호, 구실]]
    if (g._ix) return g._ix;
    const m = new Map();
    (g.rel || []).forEach((e, n) => e.x.forEach(([d, t, i, j, ro]) => {
      if (ro === 't' || i < 0) return;
      const k = CK(d, t, i, j), a = m.get(k);
      if (!a) m.set(k, [[n, ro]]); else if (!a.some((y) => y[0] === n)) a.push([n, ro]);
    }));
    g._ix = m;
    return m;
  }
  const tt = (s) => (/^(?:[가-힣] ){2,}[가-힣]$/.test(s || '') ? s.replace(/ /g, '') : s || '');     // '연 결 재 무 상 태 표' → '연결재무상태표'
  function rowName(G, i) {
    const r = G.rows[i] || [], lc = Math.max(1, G.lc || 1);
    let s = r.slice(0, lc).filter((x) => x && /[^\d\s,.()~\-]/.test(x)).join(' / ');      // '주석' 칸의 번호(5,32,39)는 빼고
    for (let k = i - 1; !s && k >= 0; k--) s = (G.rows[k] || [])[0] || '';      // 병합으로 위 줄 이름을 이어 쓰는 칸
    return s || `${i + 1}행`;
  }
  function colName(G, j) {
    const out = [], lc = Math.max(1, G.lc || 1);
    (G.h || []).forEach((h) => {
      const r = G.rows[h] || [];
      let k = j;
      while (k >= lc && r[k] == null) k--;                                       // 옆으로 병합한 머리글
      const x = k >= lc || j < lc ? r[k] : null;
      if (x && !/^\(?\s*단\s*위/.test(x) && !out.includes(x)) out.push(x);
    });
    return out.join(' ') || `${j + 1}열`;
  }
  function where(g, c) {
    const [d, t, i, j] = c, G = g.grids[`${d}:${t}`];
    if (!G) return '';
    const p = d === 'cur' ? '' : `${ROLE[d]} · `;
    return i < 0 ? `${p}${tt(G.title)} · 표 ${G.k}` : `${p}${tt(G.title)} · ${rowName(G, i)} · ${colName(G, j)}`;
  }
  function relRefs(e) {                      // 근거의 칸들 → 표마다 하나 (맞춰 본 칸·짝지은 칸 = 테두리, 계산에 쓴 칸 = 칠함)
    const by = new Map();
    e.x.forEach(([d, t, i, j, ro]) => {
      const k = `${d}:${t}`;
      let o = by.get(k);
      if (!o) { o = { doc: d, t, at: null, hot: [] }; by.set(k, o); }
      if (ro === 't' || i < 0) return;
      if (!o.at && (ro === 'a' || ro === 'p')) o.at = [i, j]; else o.hot.push([i, j]);
    });
    return [...by.values()];
  }
  function calcHtml(g, e, skip) {            // 계산 과정 — 줄을 누르면 표에서 그 칸을 보여 준다
    const f = e.f;
    if (!f || !f.t || !f.t.length) return '';
    const a = e.x.find((y) => y[4] === 'a');
    const cs = f.t.filter((q) => q[2] >= 0).map((q) => e.x[q[2]]);
    const row1 = cs.length > 1 && cs.every((y) => y[0] === cs[0][0] && y[1] === cs[0][1] && y[2] === cs[0][2]);
    const name = (c) => {
      const G = g.grids[`${c[0]}:${c[1]}`];
      if (!G || c[2] < 0) return '';
      return row1 || (a && a[0] === c[0] && a[1] === c[1] && a[2] === c[2]) ? colName(G, c[3]) : rowName(G, c[2]);
    };
    const rows = f.t.map(([op, v, xi, lb]) => {
      const c = xi >= 0 ? e.x[xi] : null;
      const other = c && c[0] !== 'cur' && !(lb || '').includes(ROLE[c[0]]) ? ` <small>${esc(ROLE[c[0]])}</small>` : '';   // 이름에 이미 '작년 보고서'가 있으면 겹쳐 적지 않음
      return `<tr${c ? ` class="go" data-go="${esc(c.slice(0, 4).join(':'))}" title="표에서 이 칸 보기"` : ''}><td class="op">${esc(op || '')}</td>`
        + `<td class="l">${esc(cut(lb || (c ? name(c) : ''), 70))}${other}</td><td>${esc(num(v))}</td></tr>`;
    }).join('');
    const tail = [];
    if (f.g != null) tail.push(`<tr class="sum"><td class="op">=</td><td class="l">${e.c === 'prior' ? '차이' : e.c === 're' ? '합' : '계산한 값'}</td><td>${esc(num(f.g))}</td></tr>`);
    if (f.w != null) tail.push(`<tr><td class="op"></td><td class="l">적힌 값</td><td>${esc(num(f.w))}</td></tr>`);
    if (f.w != null && f.d != null && Math.abs(f.d) > 1e-9) {
      tail.push(`<tr class="d"><td class="op"></td><td class="l">차이 (적힌 값 − 계산한 값)${f.tol ? ` · 허용 ${esc(num(f.tol))}` : ''}</td><td>${esc(num(f.d))}</td></tr>`);
    } else if (e.c === 'prior' && f.tol) tail.push(`<tr><td class="op"></td><td class="l">허용 차이 (단위가 달라 큰 단위로 견줌)</td><td>${esc(num(f.tol))}</td></tr>`);
    const n = f.n && f.n !== skip ? `<div class="muted">${esc(f.n)}</div>` : '';
    return `<div class="ftcalc"><div class="ftcalch"><b>계산 과정</b> <span class="muted">${esc(f.s || e.s || '')}${f.u ? ` · 단위 ${esc(f.u)}` : ''}</span></div>
      <table class="ftct">${rows}${tail.join('')}</table>${n}</div>`;
  }
  function pickHtml(g, d, t, i, j, cur) {    // 누른 칸의 근거 목록
    const lst = (rix(g).get(CK(d, t, i, j)) || []).filter(([n]) => n !== cur);
    if (!lst.length) return '';
    const rows = lst.slice(0, 40).map(([n, ro]) => {
      const e = g.rel[n];
      const o = ro === 'a' ? (e.x.find((y) => y[4] === 'p') || e.x.find((y) => y[4] === 'h')) : e.x.find((y) => y[4] === 'a');
      const cnt = ro === 'a' && e.c === 'foot' ? ` · 계산에 쓴 칸 ${e.x.filter((y) => y[4] === 'h').length}개` : '';
      return `<button class="ftpk" data-ri="${n}"><span class="bkpill ${TONE[e.r] || 'info'}">${esc(e.r)}</span>`
        + `<span class="ftpks"><b>${esc(e.s)}</b><small>${esc(RO[ro] || '')}${o ? ` · ${esc(where(g, o))}` : ''}${esc(cnt)}</small></span></button>`;
    }).join('');
    return `<div class="ftpick"><div class="ftpickh"><b>이 칸의 근거 ${fmt(lst.length)}개</b><button class="ghost x">닫기</button></div>${rows}`
      + `${lst.length > 40 ? '<div class="muted">앞의 40개만 보입니다.</div>' : ''}</div>`;
  }
  function openPick(det, td, k) {
    const g = grp(), w = td.closest('.ftg'), trail = ft.trail[k] || [];
    det.querySelectorAll('.ftpick').forEach((x) => x.remove());
    det.querySelectorAll('td.sel').forEach((x) => x.classList.remove('sel'));
    const [i, j] = td.dataset.c.split(',').map(Number);
    const cur = trail.length ? trail[trail.length - 1] : (g.items.find((x) => x.key === k) || {}).ri;
    const h = pickHtml(g, w.dataset.d, +w.dataset.t, i, j, cur);
    if (!h) return;
    td.classList.add('sel');
    w.insertAdjacentHTML('beforeend', h);
    w.lastElementChild.scrollIntoView({ block: 'nearest' });
  }
  function flash(det, key) {                 // 계산 과정의 줄 → 표에서 그 칸을 가운데로 보내고 잠깐 칠한다
    const [d, t, i, j] = key.split(':');
    const w = det && det.querySelector(`.ftg[data-d="${d}"][data-t="${t}"]`);
    const tr = w ? w.querySelectorAll('table.ftgrid tr')[+i] : null;
    const td = tr ? tr.children[+j] : null;
    if (!td) return false;
    const wrap = w.querySelector('.ftgwrap');
    wrap.scrollTop = Math.max(0, td.offsetTop - wrap.clientHeight / 2 + td.offsetHeight / 2);
    wrap.scrollLeft = Math.max(0, td.offsetLeft - wrap.clientWidth / 2 + td.offsetWidth / 2);
    td.classList.remove('flash'); void td.offsetWidth; td.classList.add('flash');
    w.scrollIntoView({ block: 'nearest' });
    return true;
  }
  function redraw(k) {                       // 펼친 줄 하나만 다시 그린다 (따라가기·돌아가기)
    const g = grp(), it = g.items.find((x) => x.key === k);
    const old = $('#ftList').querySelector(`tr.bkdetail[data-k="${k}"]`);
    if (!it || !old) return null;
    old.insertAdjacentHTML('afterend', detail(it));
    const nw = old.nextElementSibling;
    old.remove();
    nw.querySelectorAll('.ftgwrap').forEach(focusCell);
    if (nw.getBoundingClientRect().top < 0) nw.scrollIntoView({ block: 'start' });
    return nw;
  }
  function focusCell(w) {                // 맞춰 본 칸(없으면 첫 칠한 칸)이 표 상자 가운데쯤 오게 — 페이지는 움직이지 않는다
    const c = w.querySelector('td.at') || w.querySelector('td.hot');
    if (!c) return;
    w.scrollTop = Math.max(0, c.offsetTop - w.clientHeight / 2 + c.offsetHeight / 2);
    w.scrollLeft = Math.max(0, c.offsetLeft - w.clientWidth / 2 + c.offsetWidth / 2);
  }

  $('#ftResult').addEventListener('click', (e) => {
    const gb = e.target.closest('.ftgrp .chip');
    if (gb) { ft.g = +gb.dataset.g; ft.cat = ''; ft.shown = STEP; ft.open = new Set(); ft.trail = {}; draw(); return; }
    const cb = e.target.closest('.ftcats .chip');
    if (cb) {
      ft.cat = cb.dataset.c; ft.shown = STEP;
      $('#ftResult').querySelectorAll('.ftcats .chip').forEach((x) => x.classList.toggle('on', x === cb));
      list(); return;
    }
    if (e.target.id === 'ftMore') { ft.shown += STEP; list(); return; }
    const det = e.target.closest('tr.bkdetail');
    if (det) {
      const k = det.dataset.k;
      const bk = e.target.closest('[data-back]');
      if (bk) {
        const t = ft.trail[k] || [], v = +bk.dataset.back;
        ft.trail[k] = v < 0 ? t.slice(0, -1) : t.slice(0, v);
        redraw(k); return;
      }
      const ri = e.target.closest('[data-ri]');
      if (ri) { (ft.trail[k] = ft.trail[k] || []).push(+ri.dataset.ri); redraw(k); return; }
      const go = e.target.closest('[data-go]');
      if (go) {
        if (!flash(det, go.dataset.go)) {    // 이 모습에 없는 표의 칸 — 그 근거를 따라가서 보여 준다
          const rel = go.closest('[data-rel]');
          if (rel) { (ft.trail[k] = ft.trail[k] || []).push(+rel.dataset.rel); flash(redraw(k), go.dataset.go); }
        }
        return;
      }
      if (e.target.closest('.ftpick .x')) {
        det.querySelectorAll('.ftpick').forEach((x) => x.remove());
        det.querySelectorAll('td.sel').forEach((x) => x.classList.remove('sel'));
        return;
      }
      const td = e.target.closest('td.lk');
      if (td) openPick(det, td, k);
      return;
    }
    if (e.target.closest('label.ftok, .ftmemo, a')) return;
    const tr = e.target.closest('tr.ftrow');
    if (!tr) return;
    const k = tr.dataset.k;
    if (ft.open.has(k)) { ft.open.delete(k); delete ft.trail[k]; } else ft.open.add(k);
    const g = grp(), it = g.items.find((x) => x.key === k);
    const nx = tr.nextElementSibling;
    if (nx && nx.classList.contains('bkdetail')) nx.remove();
    tr.classList.toggle('on', ft.open.has(k));
    if (ft.open.has(k)) {
      tr.insertAdjacentHTML('afterend', detail(it));
      tr.nextElementSibling.querySelectorAll('.ftgwrap').forEach(focusCell);
    }
  });
  $('#ftResult').addEventListener('change', (e) => {
    if (e.target.id === 'ftHide') { ft.hideSmall = e.target.checked; ft.shown = STEP; list(); return; }
    const k = e.target.dataset.ok;
    if (k == null) return;
    const m = ft.marks[k] || (ft.marks[k] = {});
    m.ok = e.target.checked;
    const tr = e.target.closest('tr');
    if (tr) tr.classList.toggle('done', m.ok);
    const g = grp(), head = $('#ftResult .cardhead .muted');
    if (head) head.textContent = `${ft.res.made} · 확인함 ${fmt(g.items.filter((it) => (ft.marks[it.key] || {}).ok).length)} / ${fmt(g.items.length)}`;
  });
  $('#ftResult').addEventListener('input', (e) => {
    const k = e.target.dataset.memo;
    if (k == null) return;
    (ft.marks[k] || (ft.marks[k] = {})).memo = e.target.value;
  });
})();
