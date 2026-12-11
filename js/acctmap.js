/* ⑮ 계정 매핑 화면 — 계산은 acctmap.py (시산표 → DART 표준계정 · 재무제표 표시 줄 · 감사 영역 · 리드시트). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 고른 파일은 이 화면에서 읽어 /api/acctmap/run 으로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * 처음 한 번만 파일을 보내고, 고르기·기준을 바꿔 다시 매핑할 때는 메모리에 남은 파일 번호(id)만 보낸다.
 * 직접 고른 것은 이 화면의 변수에만 두고 매핑·조서 엑셀에 싣는다 (새로 고치면 사라짐).
 * app.js의 $, esc, fmt, toast, api, saveFile을 쓴다.
 */
'use strict';
(function () {
  const box = $('#acctTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';

  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const STEP = 200;
  const FNAME = { opp: '반대 잔액', temp: '가계정 잔액', headdiff: '제목과 다름', dup: '같은 이름', tbcalc: '산식 안 맞음', nobal: '부호 못 정함' };
  const FTONE = { opp: 'bad', temp: 'warn', headdiff: 'warn', dup: 'info', tbcalc: 'warn', nobal: 'line0' };
  const FORDER = Object.keys(FNAME);
  const am = { tb: null, id: '', res: null, map: null, sheet: '', picks: {}, pend: {}, std: null, cn: '', fin: '',
    f: '', line: '', area: '', q: '', open: new Set(), shown: STEP, running: false, timer: null, rulesTouched: false, rulesSig: '' };

  const won = (v) => (v == null || v === '' ? '<span class="muted">—</span>' : esc(fmt(v)));
  const z = (v) => (Math.abs(v || 0) < 0.5 ? '<span class="muted">—</span>' : esc(fmt(v)));
  const pill = (t, tone) => `<span class="bkpill ${tone || ''}">${esc(t)}</span>`;
  const sub = (xs) => esc(xs.filter(Boolean).join(' · '));
  const mine = (s) => esc(s).replace(/내 해석/g, '<b>내 해석</b>');
  const nPend = () => Object.keys(am.pend).length;

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">감사 계획 · 계정 매핑</div>
    <h1>시산표 계정을 재무제표 줄과 감사 영역에 잇기</h1>
    <p>회사에서 받은 <b>시산표</b>를 넣으면 계정마다 금융감독원 DART <b>표준계정</b>과 재무제표 <b>표시 줄</b>을 찾아 붙이고,
      매출·재고자산·차입금 같은 <b>감사 영역</b>으로 묶어 리드시트를 만듭니다. 줄의 쪽과 반대인 잔액, 기말에 남은 가계정,
      이름만으로는 유동·비유동을 가릴 수 없는 계정은 따로 모아 직접 고르게 합니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="jtfiles">
      <div><label class="ctpick"><input type="file" id="amTb" accept=".xlsx,.xlsm,.csv,.txt,.tsv"><span>시산표</span></label>
        <span id="amTbName" class="muted">꼭 넣어야 합니다 — 엑셀(.xlsx)·CSV·TXT, 계정마다 한 행 (합계잔액시산표도 읽음)</span></div>
    </div>
    <div class="bkform amopts">
      <label>잔액 적는 법<select id="amSign">
        <option value="">알아서 — 잔액 합계·기초·차변·대변으로 정함</option>
        <option value="dr">차변 + · 대변 −</option>
        <option value="nat">계정 성격대로 모두 +</option></select></label>
      <label>손익 양식<select id="amNature">
        <option value="fn">기능별 — 매출원가 · 판매비와관리비</option>
        <option value="nat">성격별 — 영업비용 한 줄</option></select></label>
      <label>반대 잔액 기준 <small class="muted">원 이상</small><input id="amMin" value="1" autocomplete="off" inputmode="numeric"></label>
    </div>
    <div class="scbar"><button id="amGo" class="primary alt">매핑하기</button><button id="amXlsx" disabled>조서 엑셀</button><span id="amProg" class="muted"></span></div>
    <div class="note">넣은 파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다 — PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다.
      표준계정 목록은 대시보드에 들어 있어 DART를 부르지 않습니다. 새로 고치면 직접 고른 것이 사라지니 조서 엑셀을 받아 두세요.</div>
  </div>
  <details id="amRules" class="card lsrules" open>
    <summary><span class="kicker">기준</span><span>어떻게 잇나 — DART 표준계정 · 표시 줄 · 이름 규칙 · 반대 잔액</span><span id="amRulesWhen" class="lsrules-when"></span></summary>
    <div id="amRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>
  <div id="amMapBox" class="card hidden"></div>
  <div id="amResult" class="hidden"></div>`;

  /* ---------------------------------------------------------------- 기준표 (acctmap.criteria — 계산이 쓰는 같은 글) */
  function rulesDraw(o) {
    const sig = JSON.stringify(o);
    if (sig === am.rulesSig) return;
    am.rulesSig = sig;
    $('#amRulesWhen').textContent = `원문 대조 ${o.checked}`;
    const s = o.src;
    const lines = o.lines.map((x) => `<tr><td><b>${esc(x.k)}</b> ${esc(x.name)}<small>${esc(x.stmt)} · ${esc(x.side)} · 표준계정 ${fmt(x.n)}개</small></td>`
      + `<td data-h="대표 표준계정">${esc(x.anchor || '—')}<small>${esc(x.ref)}</small></td><td data-h="처음 영역">${esc(x.area)}</td>`
      + `<td data-h="묶음">${mine(x.note)}</td></tr>`).join('');
    const heads = o.heads.map((x) => `<tr><td>${esc(x.sec)}</td><td data-h="제목 이름">${esc(x.names)}</td><td data-h="맞는 줄">${esc(x.lines)}</td></tr>`).join('');
    const contra = o.contra.map((x) => `<tr><td>${esc(x.w)}</td><td data-h="쓰는 쪽">${esc(x.side)}</td><td data-h="본 계정에">${esc(x.kind)}</td></tr>`).join('');
    const flags = o.flags.map((x) => `<tr><td>${esc(x.t)}</td><td data-h="뜻">${esc(x.say)}</td></tr>`).join('');
    const rules = o.rules.map((x) => `<tr data-q="${esc((x.names + x.to).replace(/\s+/g, ''))}"><td>${esc(x.names)}</td><td data-h="표준계정">${esc(x.to)}`
      + `${x.flags ? `<small>${esc(x.flags)}</small>` : ''}</td><td data-h="감사 영역">${esc(x.area)}</td><td data-h="까닭">${esc(x.why)}</td></tr>`).join('');
    $('#amRulesBody').innerHTML = `<p class="lsrules-say"><b>표준계정</b>: ${esc(s.t)} — ${esc(s.api)} · ${esc(s.sj)} · 양식 기준일 ${esc(s.bsns)} · 받은 날 ${esc(s.got)} · ${fmt(s.n)}개.
        ${esc(s.say)} <a class="link" target="_blank" rel="noopener" href="${esc(s.url)}">OpenDART 개발가이드 ↗</a></p>
      <ol class="amorder">${o.order.map((x) => `<li>${esc(x)}</li>`).join('')}</ol>
      <details open><summary>표시 줄 ${o.lines.length}개 — 대표 표준계정 · IFRS 참조 · 묶음</summary>
        <div class="scroll"><table class="lsrule amrule"><tr class="h"><th>표시 줄</th><th>대표 표준계정 · IFRS 참조</th><th>처음 영역</th><th>묶음 (DART 양식과 다르게 둔 곳)</th></tr>${lines}</table></div></details>
      <details><summary>이름 규칙 ${o.rules.length}개</summary>
        <input id="amRuleQ" placeholder="계정 이름으로 찾기 (예: 보통예금)" autocomplete="off">
        <div class="scroll amrulewrap"><table class="lsrule amrule"><tr class="h"><th>계정 이름</th><th>표준계정 (유동 / 비유동)</th><th>감사 영역</th><th>까닭</th></tr>${rules}</table></div></details>
      <details><summary>감사 영역 ${o.areas.length}개</summary><p class="lsrules-say">${mine(o.area_say)}</p>
        <p class="lsrules-say">${o.areas.map((x) => esc(x.name)).join(' · ')}</p></details>
      <details><summary>묶음 제목 읽는 법</summary><ul>${o.heads_say.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>
        <div class="scroll"><table class="lsrule amrule"><tr class="h"><th>구역</th><th>제목 이름</th><th>맞는 줄</th></tr>${heads}</table></div></details>
      <details><summary>차감 계정 ${o.contra.length}개</summary>
        <div class="scroll"><table class="lsrule amrule"><tr class="h"><th>낱말</th><th>쓰는 쪽</th><th>본 계정에</th></tr>${contra}</table></div></details>
      <details><summary>잔액 읽는 법</summary><ul>${o.sign.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <details><summary>확인할 것 · 점검</summary>
        <div class="scroll"><table class="lsrule amrule"><tr class="h"><th>표시</th><th>뜻</th></tr>${flags}</table></div>
        <ul>${o.checks.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <details><summary>한 번에 고르기</summary><ul>${o.groups.map((x) => `<li><b>${esc(x.t)}</b> — ${esc(x.say)}</li>`).join('')}</ul></details>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  $('#amRules > summary').addEventListener('click', () => { am.rulesTouched = true; });
  $('#amRulesBody').addEventListener('input', (e) => {
    if (e.target.id !== 'amRuleQ') return;
    const q = e.target.value.replace(/\s+/g, '').toLowerCase();
    $('#amRulesBody').querySelectorAll('tr[data-q]').forEach((tr) => { tr.hidden = !!q && !tr.dataset.q.toLowerCase().includes(q); });
  });
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).acctmap;     // 웹: 빌드 때 넣어 둔 표를 먼저 그린다
  if (pre) rulesDraw(pre);
  api('/api/acctmap/rules').then(rulesDraw).catch(() => {
    if (!pre) $('#amRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------------------------------------------------------------- 넣기 */
  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  const TB0 = $('#amTbName').textContent;
  $('#amTb').addEventListener('change', (e) => {
    const f = e.target.files[0];
    if (!f) return;
    Object.assign(am, { tb: f, id: '', map: null, sheet: '', res: null, picks: {}, pend: {}, cn: '', fin: '', f: '', line: '', area: '', q: '', open: new Set(), shown: STEP });
    const say = $('#amTbName');
    say.textContent = `${f.name} · ${f.size < 1024 ? '1KB 미만' : `${fmt(f.size / 1024)}KB`}`;
    say.classList.add('picked');
    $('#amXlsx').disabled = true;
    $('#amResult').classList.add('hidden');
    $('#amMapBox').classList.add('hidden');
  });
  $('#amGo').addEventListener('click', () => run());
  $('#amXlsx').addEventListener('click', xlsx);
  const opts = () => ({ sign: $('#amSign').value, nature: $('#amNature').value, minbal: $('#amMin').value.trim(), cn: am.cn, fin: am.fin, sheet: am.sheet });

  function tick(t0, say) {
    clearInterval(am.timer);
    const f = () => { $('#amProg').textContent = `${say} ${Math.round((Date.now() - t0) / 1000)}초`; };
    f();
    am.timer = setInterval(f, 1000);
  }
  async function run() {
    if (am.running) return;
    if (!am.tb) { toast('시산표 파일을 넣어 주세요.', true); return; }
    am.running = true; $('#amGo').disabled = true;
    try {
      const body = { opts: opts(), picks: am.picks };
      if (am.map) body.map = am.map;
      if (am.id) body.id = am.id;
      else { tick(Date.now(), '시산표 파일을 읽는 중…'); body.tb = { name: am.tb.name, b64: await readB64(am.tb) }; }
      tick(Date.now(), '계정을 표준계정에 맞추는 중…');
      let r;
      try {
        r = await post('/api/acctmap/run', body);
      } catch (e) {
        if (body.id && /메모리에 없습니다/.test(e.message)) {          // 대시보드를 다시 켰으면 파일을 한 번 더 보낸다
          delete body.id;
          body.tb = { name: am.tb.name, b64: await readB64(am.tb) };
          r = await post('/api/acctmap/run', body);
        } else throw e;
      }
      am.id = r.id;
      clearInterval(am.timer);
      am.res = r;
      if (r.need && r.need.length) {
        $('#amProg').textContent = '';
        $('#amXlsx').disabled = true;
        $('#amResult').classList.add('hidden');
        if (!am.rulesTouched) $('#amRules').open = false;
        mapDraw(r.need[0]);
        $('#amMapBox').scrollIntoView({ behavior: 'smooth', block: 'start' });
        return;
      }
      am.map = r.map;
      if (!am.std) am.std = await api('/api/acctmap/std');
      const keys = new Set(r.accts.map((a) => a.k));
      Object.keys(am.pend).forEach((k) => { if (!keys.has(k)) delete am.pend[k]; });
      $('#amProg').textContent = `${r.made} · ${r.secs}초 · 계정 ${fmt(r.n)}개`;
      if (!am.rulesTouched) $('#amRules').open = false;
      $('#amXlsx').disabled = false;
      mapDraw('');
      draw();
    } catch (e) {
      clearInterval(am.timer);
      $('#amProg').textContent = '';
      toast(e.message, true, 9000);
    } finally {
      am.running = false; $('#amGo').disabled = false;
    }
  }
  async function xlsx() {
    if (!am.res || !am.res.rid || am.running) return;
    if (nPend()) toast(`반영하지 않은 고르기 ${nPend()}개는 조서 엑셀에 들어가지 않습니다 — '반영'을 누른 뒤 받으세요.`, true, 7000);
    const b = $('#amXlsx'), keep = $('#amProg').textContent;
    b.disabled = true;
    tick(Date.now(), '조서 엑셀을 만드는 중…');
    try {
      const r = await post('/api/acctmap/xlsx', { id: am.res.rid });
      await saveFile(r, '계정매핑.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { clearInterval(am.timer); $('#amProg').textContent = keep; b.disabled = false; }
  }

  /* ---------------------------------------------------------------- 열 맞추기 · 잔액 적는 법 */
  function mapDraw(need) {
    const r = am.res, el = $('#amMapBox');
    el.classList.remove('hidden');
    const f = r.file;
    const sheets = f.sheets && f.sheets.length > 1
      ? `<label>시트<select id="amSheet">${f.sheets.map((x) => `<option${x === f.sheet ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label>` : '';
    const cur = r.map || {};
    const sel = r.roles.map(([k, nm]) => `<label>${esc(nm)}<select data-m="${k}"><option value="">(없음)</option>${r.cols.map((c) =>
      `<option value="${c.j}"${cur[k] === c.j ? ' selected' : ''}>${esc(c.head)}${c.ex.length ? ` — ${esc(c.ex.join(' · ').slice(0, 26))}` : ''}</option>`).join('')}</select></label>`).join('');
    const sign = need === 'sign';
    el.innerHTML = `<details class="lsrules jtmap"${need ? ' open' : ''}><summary><span class="kicker">열</span><span>열 맞추기 — ${esc(f.name)}${f.sheet ? ` · 시트 ${esc(f.sheet)}` : ''} · 제목 ${f.head_row}째 줄${f.layout ? ` · ${esc(f.layout)}시산표로 읽음` : ''}</span>
        <span class="lsrules-when">${need || !r.sign ? '' : esc(r.sign.say)}</span></summary>
      ${need ? `<div class="alert warn">${esc(r.say)}</div>` : ''}
      ${sign ? '<div class="scbar"><button class="primary alt" data-sign="dr">차변 + · 대변 −로 읽기</button><button data-sign="nat">계정 성격대로 모두 +로 읽기</button></div>' : ''}
      ${sheets ? `<div class="bkform">${sheets}</div>` : ''}
      <div class="jtmapgrid">${sel}</div>
      <div class="scbar"><button${sign ? '' : ' class="primary alt"'} id="amReMap">이 열로 다시 매핑</button><span class="muted">꼭: 계정과목 · 금액 (기말 잔액, 또는 차변잔액·대변잔액)</span></div>
    </details>`;
  }
  $('#amMapBox').addEventListener('change', (e) => {
    if (e.target.id === 'amSheet') { am.sheet = e.target.value; am.map = null; run(); }
  });
  $('#amMapBox').addEventListener('click', (e) => {
    const sg = e.target.closest('[data-sign]');
    if (sg) { $('#amSign').value = sg.dataset.sign; run(); return; }
    if (e.target.id !== 'amReMap') return;
    const m = {};
    $('#amMapBox').querySelectorAll('[data-m]').forEach((s) => { if (s.value !== '') m[s.dataset.m] = +s.value; });
    am.map = m;
    run();
  });

  /* ---------------------------------------------------------------- 결과 */
  function sumHtml(r) {
    const c = r.cnt, fl = r.flags || {};
    const cells = [['계정', fmt(r.n)], ['맞춤', fmt(c.ok)], ['고를 것', fmt(c.ask)], ['못 맞춤', fmt(c.none)], ['직접 고름', fmt(c.pick)],
      ['반대 잔액', fmt(fl.opp || 0)], ['가계정 잔액', fmt(fl.temp || 0)], ['제목과 다름', fmt(fl.headdiff || 0)]];
    const warn = r.warn.length ? `<div class="alert warn"><ul>${r.warn.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></div>` : '';
    const ck = r.checks.map((x) => `<tr><td class="l">${x.ok == null ? pill('참고', 'line0') : x.ok ? pill('맞음', 'good') : pill('확인', 'warn')}</td>
      <td class="l">${esc(x.t)}<small>${esc(x.say)}</small></td><td>${fmt(x.v)}</td></tr>`).join('');
    const hd = r.heads.n ? `묶음 제목 ${fmt(r.heads.n)}줄 · 합계 줄 ${fmt(r.heads.total)}줄을 계정에서 뺌` : '';
    return `<div class="cardhead"><span class="kicker">결과</span> ${esc(r.file.name)} <span class="muted">${esc(r.made)} · ${r.secs}초</span></div>
      ${warn}<div class="jtbasic">${cells.map(([k, v]) => `<div><small>${k}</small><b>${v}</b></div>`).join('')}</div>
      <div class="note">${esc(r.sign.say)}${hd ? ` · ${esc(hd)}` : ''}${r.opts.nature === 'nat' ? ' · 손익 성격별' : ''}</div>
      <div class="scroll"><table class="bktable amck"><tr><th class="l">판정</th><th class="l">점검</th><th>금액</th></tr>${ck}</table></div>`;
  }
  function lineOptions(cur) {
    const grp = (k) => ('ALEM'.includes(k[0]) ? k[0] : 'P');
    return [['A', '자산'], ['L', '부채'], ['E', '자본'], ['P', '손익'], ['M', '제조원가']].map(([g, nm]) => `<optgroup label="${nm}">${am.std.lines
      .filter(([k]) => grp(k) === g).map(([k, n]) => `<option value="${k}"${k === cur ? ' selected' : ''}>${k} ${esc(n)}</option>`).join('')}</optgroup>`).join('');
  }
  function stdOptions(line, cur) {
    const it = am.std.items;
    const xs = line === 'N01' ? [...(it.N01 || []), ...(it.C01 || []), ...(it.S01 || [])] : (it[line] || []);
    return `<option value="">(표준계정 없이 줄만)</option>${xs.map(([k, lab, kind]) =>
      `<option value="${k}"${k === cur ? ' selected' : ''}>${esc(lab)}${kind === 'c' ? ' (차감)' : ''}</option>`).join('')}`;
  }
  const areaOptions = (cur) => am.std.areas.map(([k, n]) => `<option value="${k}"${k === cur ? ' selected' : ''}>${esc(n)}</option>`).join('');
  const lname = (k) => ((am.std.lines.find((x) => x[0] === k) || [])[1] || '');

  function askRow(a) {
    const p = am.pend[a.k];
    let c;
    if (a.st === 'ask') {
      c = `<div class="chips amcands">${a.cands.map((x) => {
        const on = p && p.line === x.line && (p.std || '') === (x.std || '');
        const same = x.slabel.replace(/\s+/g, '') === x.lname.replace(/\s+/g, '');
        return `<button class="chip${on ? ' on' : ''}" data-pk="${esc(a.k)}" data-line="${esc(x.line)}" data-std="${esc(x.std)}">${esc(x.lname)}${x.slabel && !same ? `<small>${esc(x.slabel)}</small>` : ''}</button>`;
      }).join('')}</div>`;
    } else {
      c = `<select data-pl="${esc(a.k)}"><option value="">줄 고르기…</option>${lineOptions(p ? p.line : '')}</select>`;
    }
    return `<tr><td class="l">${esc(a.name)}<small>${sub([a.code, a.head])}</small></td><td>${won(a.bal)}</td>
      <td class="l amwhy">${esc(a.why)}</td><td class="l">${c}</td></tr>`;
  }
  function askDraw() {
    const r = am.res, el = $('#amAskCard'), g = r.groups || {}, o = r.opts;
    const xs = r.accts.filter((a) => a.st !== 'ok');
    const bulk = [];
    if (g.cn) bulk.push(`<button data-bulk="cn:cur">이름에 장기·비유동이 없는 ${fmt(g.cn)}개를 모두 유동으로</button>`);
    if (o.cn) bulk.push('<button class="ghost" data-bulk="cn:">모두 유동으로 한 것 되돌리기</button>');
    if (g.fin) bulk.push(`<button data-bulk="fin:oth">${fmt(g.fin)}개를 모두 기타손익으로</button><button data-bulk="fin:fin">모두 금융손익으로</button>`);
    if (o.fin) bulk.push(`<button class="ghost" data-bulk="fin:">모두 ${o.fin === 'oth' ? '기타손익' : '금융손익'}으로 한 것 되돌리기</button>`);
    const np = Object.keys(am.picks).length;
    if (!xs.length && !bulk.length && !np) { el.classList.add('hidden'); return; }
    el.classList.remove('hidden');
    el.innerHTML = `<div class="cardhead"><span class="kicker">고르기</span> 고를 것 ${fmt(r.cnt.ask)} · 못 맞춤 ${fmt(r.cnt.none)}
        <span class="muted">후보를 누른 뒤 '반영'을 누르면 다시 매핑합니다 · 고를 것·못 맞춤 계정은 리드시트에 넣지 않음</span></div>
      ${bulk.length ? `<div class="ambulk">${bulk.join('')}</div>` : ''}
      ${xs.length ? `<div class="scroll amaskwrap"><table class="bktable amask"><tr><th class="l">계정</th><th>잔액 (차변 +)</th><th class="l">까닭</th><th class="l">후보</th></tr>
        ${xs.slice(0, 300).map(askRow).join('')}</table></div>` : '<p class="muted">고를 계정이 없습니다.</p>'}
      ${xs.length > 300 ? `<div class="note">앞 300개만 올렸습니다 — 나머지는 아래 매핑표에서 '고를 것'·'못 맞춤'으로 거른 뒤 줄을 눌러 고르세요.</div>` : ''}
      <div class="scbar"><button class="primary alt" data-apply${nPend() ? '' : ' disabled'}>고른 것 ${fmt(nPend())}개 반영</button>
        ${np ? `<button class="ghost" id="amClear">직접 고른 것 ${fmt(np)}개 모두 지우기</button>` : ''}</div>`;
  }
  function flagDraw() {
    const r = am.res, el = $('#amFlagCard');
    const xs = r.accts.filter((a) => a.flags.length).sort((a, b) => FORDER.indexOf(a.flags[0]) - FORDER.indexOf(b.flags[0]));
    if (!xs.length) {
      el.innerHTML = '<div class="cardhead"><span class="kicker">확인</span> 확인할 것 없음 <span class="muted">반대 잔액·가계정 잔액·제목과 다른 계정이 없습니다</span></div>';
      return;
    }
    const by = {};
    xs.forEach((a) => a.flags.forEach((f) => { by[f] = (by[f] || 0) + 1; }));
    el.innerHTML = `<div class="cardhead"><span class="kicker">확인</span> 확인할 것 ${fmt(xs.length)}개 계정
        <span class="muted">${FORDER.filter((f) => by[f]).map((f) => `${FNAME[f]} ${fmt(by[f])}`).join(' · ')}</span></div>
      <div class="scroll amaskwrap"><table class="bktable amask amflag"><tr><th class="l">계정</th><th>잔액 (차변 +)</th><th class="l">무엇</th><th class="l">표시 줄</th></tr>
      ${xs.slice(0, 300).map((a) => `<tr><td class="l">${esc(a.name)}<small>${sub([a.code, a.head])}</small></td><td>${won(a.bal)}</td>
        <td class="l amwhy"><div class="amfl">${a.flags.map((f) => pill(FNAME[f], FTONE[f])).join('')}</div><small>${esc(a.ftext.join(' · '))}</small></td>
        <td class="l">${a.line ? `${esc(a.line)} ${esc(a.lname)}` : pill('고를 것', 'warn')}${a.slabel ? `<small>${esc(a.slabel)}</small>` : ''}</td></tr>`).join('')}</table></div>
      ${xs.length > 300 ? '<div class="note">앞 300개만 올렸습니다 — 조서 엑셀 \'확인할 것\' 시트에 모두 있습니다.</div>' : ''}`;
  }
  function leadHtml(r) {
    const L = r.lead;
    const row = (x) => (x.t === 'line'
      ? `<tr class="amln${am.line === x.k ? ' on' : ''}" data-ln="${x.k}"><td class="l"><b>${x.k}</b> ${esc(x.name)}<small>계정 ${fmt(x.n)}개</small></td><td>${fmt(x.amt)}</td></tr>`
      : `<tr class="am${x.t}"><td class="l">${esc(x.name)}</td><td>${fmt(x.amt)}</td></tr>`);
    return `<div class="cardhead"><span class="kicker">리드시트</span> 표시 줄별 합계
        <span class="muted">줄을 누르면 아래 매핑표가 그 줄의 계정으로 바뀝니다 · 차감 계정은 본 계정 줄 안에서 뺌</span></div>
      <div class="amlead"><div><h3 class="jth">재무상태표</h3><div class="scroll"><table class="bktable amleadt">${L.bs.map(row).join('')}</table></div></div>
        <div><h3 class="jth">손익계산서</h3><div class="scroll"><table class="bktable amleadt">${L.pl.map(row).join('')}</table></div>
        ${L.nM ? `<div class="note">제조원가 계정 ${fmt(L.nM)}개 합계 ${fmt(L.M)} — 재고자산·매출원가로 넘어가기 전 계정이라 손익 합계에 넣지 않음
          <button class="ghost mini" data-ln="M01">계정 보기</button></div>` : ''}</div></div>`;
  }
  function areaHtml(r) {
    const rows = r.areas.map((x) => `<tr class="amar${am.area === x.k ? ' on' : ''}" data-ar="${x.k}"><td class="l">${esc(x.name)}</td><td data-h="계정">${fmt(x.n)}</td>`
      + `<td data-h="자산">${z(x.A)}</td><td data-h="부채">${z(x.L)}</td><td data-h="자본">${z(x.E)}</td><td data-h="수익">${z(x.I)}</td><td data-h="비용">${z(x.X)}</td></tr>`).join('');
    return `<div class="cardhead"><span class="kicker">감사 영역</span> 영역별 계정·금액
        <span class="muted">영역 묶음은 회계기준이 정한 것이 아니라 내 해석 — 줄을 누르면 매핑표가 그 영역으로 바뀌고, 계정마다 바꿀 수 있음</span></div>
      <div class="scroll amareawrap"><table class="bktable amarea"><tr><th class="l">감사 영역</th><th>계정</th><th>자산</th><th>부채</th><th>자본</th><th>수익</th><th>비용</th></tr>${rows}</table></div>`;
  }
  function draw() {
    const r = am.res, el = $('#amResult');
    el.classList.remove('hidden');
    if (am.line && !r.accts.some((a) => a.line === am.line)) am.line = '';
    if (am.area && !r.areas.some((x) => x.k === am.area)) am.area = '';
    el.innerHTML = `<div class="card">${sumHtml(r)}</div>
      <div class="card" id="amAskCard"></div>
      <div class="card" id="amFlagCard"></div>
      <div class="card">${leadHtml(r)}</div>
      <div class="card">${areaHtml(r)}</div>
      <div class="card" id="amListCard">
        <div class="cardhead"><span class="kicker">매핑표</span> <span id="amListN"></span>
          <span class="muted">시산표 순서 · 줄을 누르면 표시 줄·표준계정·감사 영역을 직접 고를 수 있음</span>
          <button class="primary alt mini" data-apply${nPend() ? '' : ' disabled'}>고른 것 ${fmt(nPend())}개 반영</button></div>
        <div class="ambar"><div class="chips" id="amChips"></div><input id="amQ" placeholder="계정 이름·코드로 찾기" value="${esc(am.q)}" autocomplete="off"></div>
        <div id="amListBody"></div></div>`;
    askDraw();
    flagDraw();
    listBody();
  }

  /* ---------------------------------------------------------------- 매핑표 */
  function listRows() {
    const r = am.res;
    let xs = r.accts;
    if (am.f === 'ask') xs = xs.filter((a) => a.st === 'ask');
    else if (am.f === 'none') xs = xs.filter((a) => a.st === 'none');
    else if (am.f === 'flag') xs = xs.filter((a) => a.flags.length);
    else if (am.f === 'pick') xs = xs.filter((a) => a.how === '직접 고름');
    else if (am.f === 'pend') xs = xs.filter((a) => a.k in am.pend);
    if (am.line) xs = xs.filter((a) => a.line === am.line && a.st === 'ok');
    if (am.area) xs = xs.filter((a) => a.area === am.area && a.st === 'ok');
    if (am.q) {
      const q = am.q.replace(/\s+/g, '').toLowerCase();
      xs = xs.filter((a) => `${a.name}${a.code}${a.slabel}${a.lname}`.replace(/\s+/g, '').toLowerCase().includes(q));
    }
    return xs;
  }
  function rowHtml(a) {
    const open = am.open.has(a.k), p = a.k in am.pend;
    const uniq = [...new Set(a.cands.map((c) => c.lname))];
    const line = a.st === 'ok'
      ? `<b>${esc(a.line)}</b> ${esc(a.lname)}${a.slabel ? `<small>${esc(a.slabel)}</small>` : (a.opts.length ? `<small>표준계정 ${a.opts.length}개 가운데 고를 수 있음</small>` : '')}`
      : `${a.st === 'ask' ? pill('고를 것', 'warn') : pill('못 맞춤', 'bad')}${uniq.length ? `<small>${esc(uniq.join(' · '))}</small>` : ''}`;
    const fl = a.flags.map((f) => pill(FNAME[f], FTONE[f])).join('');
    return `<tr class="bkrow amrow${open ? ' on' : ''}${p ? ' pend' : ''}" data-k="${esc(a.k)}">
      <td class="l">${esc(a.name)}<small>${sub([a.code, a.head])}</small></td>
      <td>${won(a.bal)}${a.amt == null ? '' : `<small>표시 ${esc(fmt(a.amt))}</small>`}</td>
      <td class="l">${line}</td><td class="l">${esc(a.aname)}</td>
      <td class="l">${esc(a.how)}${fl ? `<div class="amfl">${fl}</div>` : ''}</td>
      <td>${p ? pill(am.pend[a.k] ? '반영 전' : '지우기 전', 'info') : ''}</td></tr>${open ? detail(a) : ''}`;
  }
  function detail(a) {
    const p = am.pend[a.k] || am.picks[a.k] || null;
    const line = (p && p.line) || a.line || (a.cands[0] || {}).line || 'A01';
    const std = p ? (p.std || '') : (a.line === line ? a.std : '');
    const area = (p && p.area) || a.area || '';
    const has = a.k in am.picks || am.pend[a.k];
    return `<tr class="bkdetail"><td colspan="6"><div class="amdet">
      <div class="amwhy2">${esc(a.why || a.how)}${a.ref ? `<small>IFRS 참조 ${esc(a.ref)}</small>` : ''}${a.ftext.length ? `<small>${esc(a.ftext.join(' · '))}</small>` : ''}</div>
      <div class="bkform amedit" data-k="${esc(a.k)}">
        <label>표시 줄<select data-e="line">${lineOptions(line)}</select></label>
        <label class="grow">표준계정<select data-e="std">${stdOptions(line, std)}</select></label>
        <label>감사 영역<select data-e="area">${areaOptions(area)}</select></label>
        <button class="primary alt" data-act="keep">이대로 고름</button>
        ${has ? '<button class="ghost" data-act="undo">직접 고른 것 지우기</button>' : ''}
      </div></div></td></tr>`;
  }
  function listBody() {
    const r = am.res, xs = listRows();
    const cnt = { '': r.n, ask: r.cnt.ask, none: r.cnt.none, flag: r.accts.filter((a) => a.flags.length).length, pick: r.cnt.pick, pend: nPend() };
    const tags = [];
    if (am.line) tags.push(`<button class="chip on" data-off="line">줄 ${esc(am.line)} ${esc(lname(am.line))} ×</button>`);
    if (am.area) tags.push(`<button class="chip on" data-off="area">영역 ${esc((am.std.areas.find((x) => x[0] === am.area) || [])[1] || am.area)} ×</button>`);
    $('#amChips').innerHTML = [['', '전체'], ['ask', '고를 것'], ['none', '못 맞춤'], ['flag', '확인할 것'], ['pick', '직접 고름'], ['pend', '반영 전']]
      .filter(([k]) => !k || cnt[k] || am.f === k)
      .map(([k, nm]) => `<button class="chip${am.f === k ? ' on' : ''}" data-f="${k}">${nm} <small>${fmt(cnt[k])}</small></button>`).join('') + tags.join('');
    $('#amListN').textContent = `계정 ${fmt(xs.length)}개`;
    const head = '<tr><th class="l">계정</th><th>잔액 (차변 +)</th><th class="l">표시 줄 · 표준계정</th><th class="l">감사 영역</th><th class="l">맞춘 방법</th><th></th></tr>';
    const more = xs.length > am.shown ? `<button class="ghost" id="amMore">다음 ${fmt(Math.min(STEP, xs.length - am.shown))}개 보기 (${fmt(am.shown)} / ${fmt(xs.length)})</button>` : '';
    $('#amListBody').innerHTML = xs.length
      ? `<div class="scroll amlistwrap"><table class="bktable amlist">${head}${xs.slice(0, am.shown).map(rowHtml).join('')}</table></div>${more}`
      : '<p class="muted">맞는 계정이 없습니다.</p>';
  }
  function pendDraw() {
    $('#amResult').querySelectorAll('[data-apply]').forEach((b) => { b.disabled = !nPend(); b.textContent = `고른 것 ${fmt(nPend())}개 반영`; });
  }
  function apply() {
    Object.entries(am.pend).forEach(([k, v]) => { if (v) am.picks[k] = v; else delete am.picks[k]; });
    am.pend = {};
    am.open = new Set();
    run();
  }

  $('#amResult').addEventListener('click', (e) => {
    const t = e.target;
    const pk = t.closest('[data-pk]');
    if (pk) {
      const k = pk.dataset.pk, cur = am.pend[k];
      if (cur && cur.line === pk.dataset.line && (cur.std || '') === pk.dataset.std) delete am.pend[k];
      else am.pend[k] = { line: pk.dataset.line, std: pk.dataset.std };
      pk.parentElement.querySelectorAll('[data-pk]').forEach((b) => b.classList.toggle('on', !!am.pend[k] && b.dataset.line === am.pend[k].line && b.dataset.std === (am.pend[k].std || '')));
      pendDraw();
      return;
    }
    const bk = t.closest('[data-bulk]');
    if (bk) { const [w, v] = bk.dataset.bulk.split(':'); am[w] = v; run(); return; }
    if (t.closest('[data-apply]')) { apply(); return; }
    if (t.id === 'amClear') { Object.keys(am.picks).forEach((k) => { am.pend[k] = null; }); apply(); return; }
    const ln = t.closest('[data-ln]');
    if (ln) {
      am.line = am.line === ln.dataset.ln ? '' : ln.dataset.ln; am.area = ''; am.f = ''; am.shown = STEP;
      $('#amResult').querySelectorAll('tr.amln').forEach((x) => x.classList.toggle('on', x.dataset.ln === am.line));
      $('#amResult').querySelectorAll('tr.amar').forEach((x) => x.classList.remove('on'));
      listBody();
      if (am.line) $('#amListCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    const ar = t.closest('tr.amar');
    if (ar) {
      am.area = am.area === ar.dataset.ar ? '' : ar.dataset.ar; am.line = ''; am.f = ''; am.shown = STEP;
      $('#amResult').querySelectorAll('tr.amar').forEach((x) => x.classList.toggle('on', x.dataset.ar === am.area));
      $('#amResult').querySelectorAll('tr.amln').forEach((x) => x.classList.remove('on'));
      listBody();
      if (am.area) $('#amListCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    const f = t.closest('[data-f]');
    if (f) { am.f = f.dataset.f; am.shown = STEP; listBody(); return; }
    const off = t.closest('[data-off]');
    if (off) {
      am[off.dataset.off] = ''; am.shown = STEP;
      $('#amResult').querySelectorAll('tr.amln, tr.amar').forEach((x) => x.classList.remove('on'));
      listBody();
      return;
    }
    if (t.id === 'amMore') { am.shown += STEP; listBody(); return; }
    const act = t.closest('[data-act]');
    if (act) {
      const ed = act.closest('.amedit'), k = ed.dataset.k;
      if (act.dataset.act === 'keep') {
        am.pend[k] = { line: ed.querySelector('[data-e="line"]').value, std: ed.querySelector('[data-e="std"]').value, area: ed.querySelector('[data-e="area"]').value };
      } else if (k in am.picks) am.pend[k] = null;
      else delete am.pend[k];
      am.open.delete(k);
      listBody();
      pendDraw();
      return;
    }
    if (t.closest('.amedit, a, input, select')) return;
    const tr = t.closest('tr.amrow');
    if (!tr) return;
    const k = tr.dataset.k;
    if (am.open.has(k)) am.open.delete(k); else am.open.add(k);
    const nx = tr.nextElementSibling;
    if (nx && nx.classList.contains('bkdetail')) nx.remove();
    tr.classList.toggle('on', am.open.has(k));
    if (am.open.has(k)) tr.insertAdjacentHTML('afterend', detail(am.res.accts.find((x) => x.k === k)));
  });
  $('#amResult').addEventListener('change', (e) => {
    const t = e.target;
    if (t.dataset.pl != null) {
      if (t.value) am.pend[t.dataset.pl] = { line: t.value, std: '' }; else delete am.pend[t.dataset.pl];
      pendDraw();
      return;
    }
    if (t.dataset.e === 'line') {
      const ed = t.closest('.amedit');
      ed.querySelector('[data-e="std"]').innerHTML = stdOptions(t.value, '');
    }
  });
  $('#amResult').addEventListener('input', (e) => {
    if (e.target.id !== 'amQ') return;
    am.q = e.target.value.trim(); am.shown = STEP;
    listBody();
  });
})();
