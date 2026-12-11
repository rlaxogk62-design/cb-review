/* ⑱ 증빙 대사 화면 — 계산은 vouch.py (표본 건마다 증빙 PDF에서 금액 · 날짜 · 거래처 · 증빙 번호를 찾아 파일 · 쪽 · 자리를 알려 줌). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 고른 파일은 이 화면에서 읽어 /api/vouch/run 으로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * 처음 한 번만 파일을 보내고, 열 · 기준을 바꿔 다시 찾을 때는 메모리에 남은 파일 번호(id)만 보낸다.
 * 쪽 보기는 글자층 낱말을 제자리에 다시 그리고 찾은 자리를 칠한다. PC는 쪽 그림(/api/vouch/img)을 받아 그 위에 칠한다.
 * 확인 표시 · 메모는 이 화면의 변수에만 두고 조서 엑셀에 싣는다 (새로 고치면 사라짐). app.js의 $, esc, fmt, toast, api, saveFile을 쓴다.
 */
'use strict';
(function () {
  const box = $('#vcTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';

  const WEB = !!window.CBR_WEB;
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const ST = { ok: '일치', part: '일부', miss: '못 찾음', unseen: '못 봄' };
  const TONE = { ok: 'good', part: 'warn', miss: 'bad', unseen: 'line0' };
  const FIL = [['all', '모두'], ['ok', '일치'], ['part', '일부'], ['miss', '못 찾음'], ['unseen', '못 봄'], ['undone', '확인 안 한 것']];
  const HIT = [['amt', '금액'], ['date', '날짜'], ['cust', '거래처'], ['doc', '증빙 번호']];
  const SRC = { text: '글자층', ocr: '글자 인식', none: '글자 없음' };
  const STEP = 300;
  const MAX_MB = 200;
  const vc = { sample: null, pdfs: [], id: '', send: true, res: null, need: null, map: null, sheet: '', marks: {}, open: new Set(), big: new Set(),
    fil: 'all', limit: STEP, pages: {}, urls: {}, running: false, timer: null, rulesTouched: false, rulesSig: '' };

  const num = (v) => (Number.isInteger(v) ? fmt(v) : Number(v).toLocaleString('ko-KR', { maximumFractionDigits: 4 }));   // 12,345.5 같은 소수 금액은 그대로
  const won = (v) => (v == null || v === '' ? '<span class="muted">—</span>' : esc(num(v)));
  const pill = (t, tone) => `<span class="bkpill ${tone || ''}">${esc(t)}</span>`;
  const cut = (s, n) => { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; };
  const pct = (v) => `${(v * 100).toFixed(3)}%`;
  const size = (b) => (b < 1024 * 1024 ? `${fmt(Math.max(1, Math.round(b / 1024)))}KB` : `${(b / 1048576).toFixed(1)}MB`);

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">증빙 · 표본 대사</div>
    <h1>표본 건마다 증빙 PDF에서 금액 · 날짜 · 거래처 찾기</h1>
    <p>표본 목록과 증빙 PDF(세금계산서 · 거래명세서 · 계약서 · 입금표 등)를 넣으면 건마다 <b>같은 금액이 적힌 쪽</b>을 찾고,
      그 쪽에 날짜 · 거래처 · 증빙 번호가 있는지 맞대어 <b>파일 · 쪽 · 자리</b>를 칠해 보여 줍니다.
      찾지 못한 것은 비슷한 값으로 바꿔 맞추지 않고 '못 찾음'으로 둡니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="jtfiles vcfiles">
      <div><label class="ctpick" data-pick="sample"><input type="file" id="vcSample" accept=".xlsx,.xlsm,.csv,.txt,.tsv"><span>표본 목록</span></label>
        <span id="vcSampleName" class="muted">엑셀 · CSV — 번호 · 일자 · 거래처 · 금액 · 증빙 파일 이름 (⑩ 표본감사 조서 엑셀은 '표본' 시트)</span>
        <button class="ghost hidden" data-clr="sample">빼기</button></div>
      <div><label class="ctpick" data-pick="pdfs"><input type="file" id="vcPdfs" accept=".pdf,application/pdf" multiple><span>증빙 PDF</span></label>
        <span id="vcPdfName" class="muted">여러 개를 한꺼번에 고를 수 있고, 더 고르면 앞의 것에 보탭니다</span>
        <button class="ghost hidden" data-clr="pdfs">모두 빼기</button></div>
      <div id="vcPdfList" class="vcpdflist hidden"></div>
    </div>
    <div class="bkform vcopts">
      <label>날짜 폭 <small class="muted">일 · 같은 날이 없을 때</small><input id="vcDays" value="3" autocomplete="off" inputmode="numeric"></label>
      <label class="vccheck"><input type="checkbox" id="vcVat"> 부가세를 더하거나 뺀 금액도 찾기</label>
    </div>
    <div class="scbar"><button id="vcGo" class="primary alt">대사하기</button><button id="vcXlsx" disabled>조서 엑셀</button><span id="vcProg" class="muted"></span></div>
    <div class="note">넣은 파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다 — PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다.
      ${WEB ? '<b>웹판은 글자가 들어 있는 PDF만 읽습니다</b> — 스캔한 PDF는 PC 대시보드에서 넣어 주세요(윈도우 글자 인식).'
    : '글자가 없는 쪽(스캔)은 윈도우 글자 인식으로 읽습니다 — 숫자를 틀리게 읽을 수 있으니 칠한 자리를 그림에서 확인하세요.'}
      새로 고치면 확인 표시와 메모가 사라지니 조서 엑셀을 받아 두세요.</div>
  </div>
  <details id="vcRules" class="card lsrules" open>
    <summary><span class="kicker">기준</span><span>무엇을 어떻게 찾나 — 찾는 것 6가지 · 판정 · 근거 조항</span><span id="vcRulesWhen" class="lsrules-when"></span></summary>
    <div id="vcRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>
  <div id="vcMapBox" class="card hidden"></div>
  <div id="vcResult" class="hidden"></div>`;

  /* ---------------------------------------------------------------- 기준표 (vouch.criteria — 계산이 쓰는 같은 글) */
  function rulesDraw(o) {
    const sig = JSON.stringify(o);
    if (sig === vc.rulesSig) return;
    vc.rulesSig = sig;
    $('#vcRulesWhen').textContent = `원문 대조 ${o.checked}`;
    const checks = o.checks.map((x) => `<tr><td><b>${esc(x.name)}</b></td><td data-h="어떻게">${esc(x.how)}</td><td data-h="차이로 보는 것">${esc(x.diff)}</td></tr>`).join('');
    const verdicts = o.verdicts.map((x) => `<tr><td>${pill(x.name, TONE[x.k])}</td><td data-h="뜻">${esc(x.say)}</td></tr>`).join('');
    const roles = o.roles.map((r) => `<li><b>${esc(r.role)}</b>${r.need ? ' <small>(꼭)</small>' : ''} — ${esc(r.ex)}</li>`).join('');
    $('#vcRulesBody').innerHTML = `
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>찾는 것</th><th>어떻게</th><th>차이로 보는 것</th></tr>${checks}</table></div>
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>판정</th><th>뜻</th></tr>${verdicts}</table></div>
      <ul class="vcwhy">${o.why.map((x) => `<li><b>${esc(x.p)}</b> — ${esc(x.say)}</li>`).join('')}</ul>
      <details><summary>표본 목록에서 읽는 열</summary><ul>${roles}</ul></details>
      <details><summary>고칠 수 있는 기준</summary><ul>${o.opts.map((x) => `<li><b>${esc(x.name)}</b> — ${esc(x.say)}</li>`).join('')}</ul></details>
      <details><summary>PDF를 읽는 법</summary><ul>${o.read.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <p class="lsrules-say"><small class="muted">근거: ${esc(o.src)}</small></p>`;
  }
  $('#vcRules > summary').addEventListener('click', () => { vc.rulesTouched = true; });
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).vouch;      // 웹: 빌드 때 넣어 둔 표를 먼저 그린다
  if (pre) rulesDraw(pre);
  api('/api/vouch/rules').then(rulesDraw).catch(() => {
    if (!pre) $('#vcRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------------------------------------------------------------- 넣기 */
  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  function dropUrls() {
    Object.values(vc.urls).forEach((u) => URL.revokeObjectURL(u));
    vc.urls = {};
  }
  function reset() {
    dropUrls();
    Object.assign(vc, { id: '', send: true, res: null, need: null, marks: {}, open: new Set(), big: new Set(), fil: 'all', limit: STEP, pages: {} });
    $('#vcXlsx').disabled = true;
    $('#vcResult').classList.add('hidden');
    $('#vcMapBox').classList.add('hidden');
    $('#vcProg').textContent = '';
  }
  function filesSay() {
    const s = vc.sample, ps = vc.pdfs;
    const sn = $('#vcSampleName'), pn = $('#vcPdfName');
    sn.textContent = s ? `${s.name} · ${size(s.size)}` : '엑셀 · CSV — 번호 · 일자 · 거래처 · 금액 · 증빙 파일 이름 (⑩ 표본감사 조서 엑셀은 \'표본\' 시트)';
    sn.classList.toggle('picked', !!s);
    box.querySelector('[data-clr="sample"]').classList.toggle('hidden', !s);
    const tot = ps.reduce((a, f) => a + f.size, 0);
    pn.textContent = ps.length ? `${fmt(ps.length)}개 · ${size(tot)}` : '여러 개를 한꺼번에 고를 수 있고, 더 고르면 앞의 것에 보탭니다';
    pn.classList.toggle('picked', ps.length > 0);
    box.querySelector('[data-clr="pdfs"]').classList.toggle('hidden', !ps.length);
    const list = $('#vcPdfList');
    list.classList.toggle('hidden', !ps.length);
    list.innerHTML = ps.length ? `<details${ps.length <= 6 ? ' open' : ''}><summary>넣은 증빙 PDF ${fmt(ps.length)}개</summary><ul>${ps.map((f, i) =>
      `<li><span>${esc(f.name)}</span> <small class="muted">${size(f.size)}</small> <button class="ghost" data-del="${i}">빼기</button></li>`).join('')}</ul></details>` : '';
  }
  $('#vcSample').addEventListener('change', (e) => {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    vc.sample = f; vc.map = null; vc.sheet = '';
    filesSay(); reset();
  });
  $('#vcPdfs').addEventListener('change', (e) => {
    const add = [...e.target.files];
    e.target.value = '';
    if (!add.length) return;
    const have = new Set(vc.pdfs.map((f) => `${f.name}|${f.size}`));
    const bad = add.filter((f) => !/\.pdf$/i.test(f.name));
    add.filter((f) => /\.pdf$/i.test(f.name) && !have.has(`${f.name}|${f.size}`)).forEach((f) => vc.pdfs.push(f));
    if (bad.length) toast(`PDF가 아닌 파일 ${bad.length}개는 넣지 않았습니다 — 그림 · 엑셀 증빙은 PDF로 바꿔 넣어 주세요.`, true, 7000);
    filesSay(); reset();
  });
  box.querySelector('.vcfiles').addEventListener('click', (e) => {
    const k = e.target.dataset.clr, d = e.target.dataset.del;
    if (k === 'sample') { vc.sample = null; vc.map = null; vc.sheet = ''; }
    else if (k === 'pdfs') vc.pdfs = [];
    else if (d != null) vc.pdfs.splice(+d, 1);
    else return;
    filesSay(); reset();
  });
  $('#vcGo').addEventListener('click', () => run());
  $('#vcXlsx').addEventListener('click', xlsx);
  const opts = () => ({ days: $('#vcDays').value.trim(), vat: $('#vcVat').checked });
  async function allFiles() {
    const pdfs = [];
    for (const f of vc.pdfs) pdfs.push({ name: f.name, b64: await readB64(f) });
    return { sample: { name: vc.sample.name, b64: await readB64(vc.sample) }, pdfs };
  }
  function tick(t0, say) {
    clearInterval(vc.timer);
    const f = () => { $('#vcProg').textContent = `${say} ${Math.round((Date.now() - t0) / 1000)}초`; };
    f();
    vc.timer = setInterval(f, 1000);
  }
  async function run() {
    if (vc.running) return;
    if (!vc.sample) { toast('표본 목록 파일을 넣어 주세요.', true); return; }
    if (!vc.pdfs.length) { toast('증빙 PDF를 하나 이상 넣어 주세요.', true); return; }
    if (vc.pdfs.reduce((a, f) => a + f.size, 0) > MAX_MB * 1048576) { toast(`증빙 PDF 크기 합계가 ${MAX_MB}MB를 넘습니다 — 나눠 넣어 주세요.`, true); return; }
    vc.running = true; $('#vcGo').disabled = true;
    try {
      const body = { opts: opts(), map: vc.map, sheet: vc.sheet };
      const fresh = !(vc.id && !vc.send);
      if (!fresh) body.id = vc.id;
      else { tick(Date.now(), '파일을 읽는 중…'); body.files = await allFiles(); }
      tick(Date.now(), fresh ? `PDF를 읽고 건마다 찾는 중… (${WEB ? '쪽이 많으면 몇 분' : '스캔 쪽이 있으면 글자 인식에 쪽마다 몇 초'})` : '다시 찾는 중…');
      let r;
      try {
        r = await post('/api/vouch/run', body);
      } catch (e) {
        if (body.id && /메모리에 없습니다/.test(e.message)) {          // 대시보드를 다시 켰으면 파일을 한 번 더 보낸다
          delete body.id;
          body.files = await allFiles();
          r = await post('/api/vouch/run', body);
        } else throw e;
      }
      vc.id = r.id; vc.send = false;
      clearInterval(vc.timer);
      if (r.need && r.need.length) {
        vc.res = null; vc.need = r;
        $('#vcProg').textContent = '';
        $('#vcXlsx').disabled = true;
        $('#vcResult').classList.add('hidden');
        if (!vc.rulesTouched) $('#vcRules').open = false;
        mapDraw(r.sample, true);
        $('#vcMapBox').scrollIntoView({ behavior: 'smooth', block: 'start' });
        return;
      }
      vc.res = r; vc.need = null;
      vc.open = new Set(); vc.big = new Set(); vc.limit = STEP;
      $('#vcProg').textContent = `${r.made} · ${r.sec}초`;
      if (!vc.rulesTouched) $('#vcRules').open = false;
      $('#vcXlsx').disabled = false;
      mapDraw(r.sample, false);
      draw();
    } catch (e) {
      clearInterval(vc.timer);
      $('#vcProg').textContent = '';
      toast(e.message, true, 9000);
    } finally {
      vc.running = false; $('#vcGo').disabled = false;
    }
  }
  async function xlsx() {
    if (!vc.res || !vc.res.rid || vc.running) return;
    const b = $('#vcXlsx'), keep = $('#vcProg').textContent;
    b.disabled = true;
    tick(Date.now(), '조서 엑셀을 만드는 중…');
    try {
      const r = await post('/api/vouch/xlsx', { id: vc.res.rid, marks: vc.marks });
      await saveFile(r, '증빙대사.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { clearInterval(vc.timer); $('#vcProg').textContent = keep; b.disabled = false; }
  }

  /* ---------------------------------------------------------------- 열 맞추기 (표본 목록) */
  function mapDraw(S, need) {
    const el = $('#vcMapBox');
    el.classList.remove('hidden');
    const cur = S.map || {};
    const sels = S.roles.map(([k, nm]) => `<label>${esc(nm)}${k === 'amt' ? ' <small class="muted">(꼭)</small>' : ''}<select data-role="${k}"><option value="">(없음)</option>${S.cols.map((c) =>
      `<option value="${c.j}"${cur[k] === c.j ? ' selected' : ''}>${esc(cut(c.head, 18))}${c.ex.length ? ` — ${esc(cut(c.ex.join(' · '), 26))}` : ''}</option>`).join('')}</select></label>`).join('');
    el.innerHTML = `<details class="lsrules jtmap"${need ? ' open' : ''}><summary><span class="kicker">열</span><span>열 맞추기 — ${esc(cut(S.name, 40))}</span>
        <span class="lsrules-when">${need ? '' : '알아본 열이 틀리면 고쳐서 다시 대사'}</span></summary>
      <div class="jtsrchead">${S.sheet ? `시트 ${esc(S.sheet)} · ` : ''}제목 ${S.head_row}째 줄${need ? '' : ` · ${fmt(S.n)}건`}</div>
      ${need ? '<div class="alert warn">금액 열을 찾지 못했습니다 — 아래에서 골라 주세요.</div>' : ''}
      ${S.sheets && S.sheets.length > 1 ? `<div class="bkform"><label>시트<select data-sheet="1">${S.sheets.map((x) => `<option${x === S.sheet ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label></div>` : ''}
      <div class="jtmapgrid">${sels}</div>
      <div class="scbar"><button class="primary alt" id="vcReMap">이 열로 다시 대사</button>
        <span class="muted">꼭: 금액 · 증빙 파일 열이 있으면 그 파일에서만, 없으면 넣은 모든 PDF에서 찾습니다</span></div>
    </details>`;
  }
  $('#vcMapBox').addEventListener('change', (e) => {
    if (!e.target.dataset.sheet) return;
    vc.sheet = e.target.value; vc.map = null;
    run();
  });
  $('#vcMapBox').addEventListener('click', (e) => {
    if (e.target.id !== 'vcReMap') return;
    const m = {};
    $('#vcMapBox').querySelectorAll('[data-role]').forEach((s) => { if (s.value !== '') m[s.dataset.role] = +s.value; });
    vc.map = m;
    run();
  });

  /* ---------------------------------------------------------------- 결과 */
  const fname = (f) => ((vc.res.files[f] || {}).name || `${f + 1}번째 파일`);
  function draw() {
    const R = vc.res, el = $('#vcResult');
    el.classList.remove('hidden');
    const S = R.sample;
    const say = R.say.length ? `<div class="alert warn"><ul>${R.say.slice(0, 30).map((s) => `<li>${esc(s)}</li>`).join('')}${R.say.length > 30 ? `<li>그 밖에 ${fmt(R.say.length - 30)}개 — 조서 엑셀 '요약'에</li>` : ''}</ul></div>` : '';
    const fl = R.files.map((f) => `<div><b>${esc(f.name)}</b><small>${fmt(f.pages)}쪽 — 글자층 ${fmt(f.text)} · 글자 인식 ${fmt(f.ocr)} · 글자 없음 ${fmt(f.none)}${f.note ? ` · ${esc(f.note)}` : ''}</small></div>`).join('');
    el.innerHTML = `<div class="card">
      <div class="cardhead"><span class="kicker">결과</span> 증빙 대사 <span class="muted" id="vcHeadSay"></span></div>
      <div class="ftdocs vcdocs"><div><b>표본 목록</b> ${esc(S.name)}<small>${fmt(S.n)}건${S.sheet ? ` · 시트 ${esc(S.sheet)}` : ''} · 제목 ${S.head_row}째 줄${S.total ? ` · 합계 줄 ${fmt(S.total)}개 뺌` : ''}</small></div>
        ${R.files.length > 6 ? `<details><summary>증빙 PDF ${fmt(R.files.length)}개 · ${fmt(R.pages_n)}쪽</summary><div class="ftdocs">${fl}</div></details>` : fl}</div>
      ${say}
      <div id="vcList"></div>
    </div>`;
    listDraw();
  }
  function shown(x) {
    if (vc.fil === 'all') return true;
    if (vc.fil === 'undone') return !(vc.marks[x.id] || {}).ok;
    return x.st === vc.fil;
  }
  function listDraw() {
    const R = vc.res;
    const cnt = (k) => (k === 'all' ? R.rows.length : k === 'undone' ? R.rows.filter((x) => !(vc.marks[x.id] || {}).ok).length : R.count[k] || 0);
    const rows = R.rows.filter(shown);
    const body = rows.length
      ? `<div class="scroll vclistwrap"><table class="bktable vclist"><tr><th class="l">판정</th><th class="l">번호 · 일자</th><th class="l">거래처</th><th>금액</th><th class="l">찾은 곳</th><th class="l">까닭</th><th>확인함</th></tr>
        ${rows.slice(0, vc.limit).map(rowHtml).join('')}</table></div>
        ${rows.length > vc.limit ? `<div class="scbar"><button class="ghost" id="vcMore">${fmt(Math.min(STEP, rows.length - vc.limit))}건 더 보기</button><span class="muted">${fmt(vc.limit)} / ${fmt(rows.length)}건</span></div>` : ''}`
      : '<p class="muted">이 거름에 맞는 건이 없습니다.</p>';
    $('#vcList').innerHTML = `<div class="chips vcfil">${FIL.map(([k, nm]) => `<button class="chip${vc.fil === k ? ' on' : ''}" data-f="${k}">${esc(nm)}<small>${fmt(cnt(k))}</small></button>`).join('')}</div>${body}`;
    headSay();
    vc.open.forEach((id) => { const x = R.rows.find((r) => r.id === id); if (x) viewLoad(x); });
  }
  function headSay() {
    const el = $('#vcHeadSay'), R = vc.res;
    if (!el || !R) return;
    const n = R.rows.filter((x) => (vc.marks[x.id] || {}).ok).length;
    el.textContent = `${R.made} · 확인함 ${fmt(n)} / ${fmt(R.rows.length)}`;
  }
  function rowHtml(x) {
    const m = vc.marks[x.id] || {};
    const open = vc.open.has(x.id);
    const b = x.best;
    const got = b ? HIT.filter(([k]) => b.hits[k]).map(([, nm]) => nm) : [];
    return `<tr class="bkrow vcrow${open ? ' on' : ''}${m.ok ? ' done' : ''}" data-id="${esc(x.id)}">
      <td class="l">${pill(ST[x.st], TONE[x.st])}</td>
      <td class="l vcno"><b>${esc(x.no || `${x.ln}째 줄`)}</b><small>${esc(x.date || x.dtext || '')}</small></td>
      <td class="l vccust" data-h="거래처">${esc(x.cust || '—')}</td>
      <td class="vcamt" data-h="금액">${won(x.amt)}</td>
      <td class="l vcwhere" data-h="찾은 곳">${b ? `${esc(cut(b.fname, 32))} · ${fmt(b.n)}쪽<small>${esc(SRC[b.src] || '')}${got.length ? ` · 찾음 ${esc(got.join(' · '))}` : ''}</small>` : '<span class="muted">—</span>'}</td>
      <td class="l vcsay" data-h="까닭">${esc(x.say.join(' · ') || '모두 찾음')}</td>
      <td><label class="ftok"><input type="checkbox" data-ok="${esc(x.id)}"${m.ok ? ' checked' : ''}> 확인함</label></td></tr>
      ${open ? detail(x) : ''}`;
  }
  function wantOf(x, k) {
    if (k === 'amt') return x.amt != null && x.amt !== 0 ? num(x.amt) : '';
    if (k === 'date') return x.date || x.dtext;
    if (k === 'cust') return x.cust;
    return x.doc;
  }
  function hitLine(x, k, nm) {
    const want = wantOf(x, k);
    const h = x.best && x.best.hits[k];
    if (h) {
      return `<div class="vchit ${k}"><b>${esc(nm)}</b> ${esc(h.txt)}${h.why ? ` <small class="vcwhy2">(${esc(h.why)})</small>` : ''}
        <small class="vcsnip">표본 ${esc(want || '—')} · 쪽 글: ${esc(h.snip)}</small></div>`;
    }
    if (!want) return '';
    return `<div class="vchit miss"><b>${esc(nm)}</b> <span>${x.best ? '이 쪽에서 못 찾음' : '못 찾음'}</span><small class="vcsnip">표본 ${esc(want)}</small></div>`;
  }
  function detail(x) {
    const m = vc.marks[x.id] || {};
    const b = x.best;
    const big = vc.big.has(x.id);
    const where = (x.where || []).filter(([f, n]) => !(b && b.f === f && b.n === n));
    return `<tr class="bkdetail"><td colspan="7"><div class="ftdet vcdet">
      <div class="ftwhy">${esc(x.say.join(' · ') || '금액과 표본 목록에 있는 것을 한 쪽에서 모두 찾음')}</div>
      <div class="vchits">${HIT.map(([k, nm]) => hitLine(x, k, nm)).join('')}</div>
      ${where.length ? `<p class="muted vcother">같은 금액이 있는 다른 쪽: ${where.map(([f, n]) => `${esc(cut(fname(f), 30))} ${fmt(n)}쪽`).join(' · ')}${x.amt_pages > x.where.length ? ' …' : ''}</p>` : ''}
      ${b ? `<div class="vcview" data-view="${esc(x.id)}"><p class="muted">쪽을 그리는 중…</p></div>
        <div class="scbar vcviewbar"><button class="ghost" data-big="${esc(x.id)}">${big ? '작게 보기' : '크게 보기'}</button>
          <button class="ghost" data-open="${b.f}:${b.n}">원본 PDF에서 ${fmt(b.n)}쪽 열기</button>
          <span class="vclegend"><span><i class="amt"></i>금액</span><span><i class="date"></i>날짜</span><span><i class="cust"></i>거래처</span><span><i class="doc"></i>증빙 번호</span></span></div>` : ''}
      <label class="ftmemo">메모 (조서 엑셀에 들어감)<input data-memo="${esc(x.id)}" value="${esc(m.memo || '')}" placeholder="원본 확인 · 회사 답변 · 대체 절차" autocomplete="off"></label>
    </div></td></tr>`;
  }

  /* ---------------------------------------------------------------- 쪽 보기 — 글자층 낱말을 제자리에 다시 그리고 찾은 자리를 칠함 (PC는 쪽 그림 위에) */
  async function viewLoad(x) {
    const el = box.querySelector(`[data-view="${CSS.escape(x.id)}"]`);
    if (!el || !x.best) return;
    const key = `${x.best.f}:${x.best.n}`;
    try {
      const pg = vc.pages[key] || (vc.pages[key] = await api(`/api/vouch/page?id=${encodeURIComponent(vc.res.id)}&f=${x.best.f}&n=${x.best.n}`));
      viewDraw(el, pg, x);
    } catch (e) {
      el.innerHTML = `<p class="muted">쪽을 그리지 못했습니다 — ${esc(e.message)}</p>`;
    }
  }
  function viewDraw(el, pg, x) {
    const hits = x.best.hits, big = vc.big.has(x.id);
    const words = pg.words.map(([t, X, Y, , H]) => `<span style="left:${pct(X)};top:${pct(Y)};font-size:${(H * 82).toFixed(2)}cqh">${esc(t)}</span>`).join('');
    const marks = HIT.flatMap(([k]) => (hits[k] ? hits[k].boxes.map((b) => `<i class="vcbox ${k}" style="left:${pct(b[0])};top:${pct(b[1])};width:${pct(b[2])};height:${pct(b[3])}"></i>`) : [])).join('');
    const img = pg.img ? `<img alt="" src="/api/vouch/img?id=${encodeURIComponent(vc.res.id)}&f=${pg.f}&n=${pg.n}">` : '';
    el.innerHTML = `<div class="vcpagewrap${big ? ' big' : ''}"><div class="vcpage" style="aspect-ratio:${pg.W} / ${pg.H}">${img}<div class="vcwords">${words}</div>${marks}</div></div>
      <small class="muted vcpagesay">${esc(fname(pg.f))} · ${fmt(pg.n)}쪽 · ${esc(SRC[pg.src] || '')} — ${pg.src === 'ocr' ? '글자 인식으로 읽은 쪽이라 숫자를 틀리게 읽었을 수 있습니다. 칠한 자리를 그림에서 확인하세요.'
    : pg.img ? '쪽 그림을 받는 동안은 글자층을 다시 그린 모양이 보입니다.' : '글자층을 제자리에 다시 그린 모양입니다 — 글꼴 · 선 · 도장은 보이지 않으니 원본은 아래 단추로 여세요.'}</small>`;
    const page = el.querySelector('.vcpage'), wrap = el.querySelector('.vcpagewrap');
    const im = el.querySelector('img');
    const focus = () => {
      const first = page.querySelector('.vcbox.amt') || page.querySelector('.vcbox');
      if (!first) return;
      wrap.scrollTop = Math.max(0, first.offsetTop - wrap.clientHeight / 3);
      wrap.scrollLeft = Math.max(0, first.offsetLeft - wrap.clientWidth / 3);
    };
    if (im) {
      im.addEventListener('load', () => {
        page.classList.add('loaded');
        const say = el.querySelector('.vcpagesay');
        if (say && pg.src !== 'ocr') say.textContent = `${fname(pg.f)} · ${fmt(pg.n)}쪽 · ${SRC[pg.src] || ''} — 쪽 그림 위에 찾은 자리를 칠했습니다.`;
      });
      im.addEventListener('error', () => { im.remove(); });
    }
    setTimeout(focus, 30);                     // 화면이 그려진 뒤 금액 자리로 (requestAnimationFrame은 가려진 탭에서 돌지 않음)
  }
  function openPdf(f, n) {
    const file = vc.pdfs[f];
    if (!file) { toast('그 PDF를 찾지 못했습니다 — 파일을 다시 넣어 주세요.', true); return; }
    const u = vc.urls[f] || (vc.urls[f] = URL.createObjectURL(file));
    window.open(`${u}#page=${n}`, '_blank', 'noopener');
  }

  $('#vcResult').addEventListener('click', (e) => {
    const fb = e.target.closest('.vcfil .chip');
    if (fb) { vc.fil = fb.dataset.f; vc.limit = STEP; listDraw(); return; }
    if (e.target.id === 'vcMore') { vc.limit += STEP; listDraw(); return; }
    const bg = e.target.closest('[data-big]');
    if (bg) {
      const id = bg.dataset.big;
      if (vc.big.has(id)) vc.big.delete(id); else vc.big.add(id);
      bg.textContent = vc.big.has(id) ? '작게 보기' : '크게 보기';
      const x = vc.res.rows.find((r) => r.id === id);
      if (x) viewLoad(x);
      return;
    }
    const op = e.target.closest('[data-open]');
    if (op) { const [f, n] = op.dataset.open.split(':').map(Number); openPdf(f, n); return; }
    if (e.target.closest('label.ftok, .ftmemo, a, button, input, .bkdetail')) return;
    const tr = e.target.closest('tr.vcrow');
    if (!tr) return;
    const id = tr.dataset.id, x = vc.res.rows.find((r) => r.id === id);
    if (vc.open.has(id)) vc.open.delete(id); else vc.open.add(id);
    const nx = tr.nextElementSibling;
    if (nx && nx.classList.contains('bkdetail')) nx.remove();
    tr.classList.toggle('on', vc.open.has(id));
    if (vc.open.has(id)) { tr.insertAdjacentHTML('afterend', detail(x)); viewLoad(x); }
  });
  $('#vcResult').addEventListener('change', (e) => {
    const id = e.target.dataset.ok;
    if (id == null) return;
    (vc.marks[id] || (vc.marks[id] = {})).ok = e.target.checked;
    const tr = e.target.closest('tr');
    if (tr) tr.classList.toggle('done', e.target.checked);
    headSay();
    const und = box.querySelector('.vcfil [data-f="undone"] small');
    if (und) und.textContent = fmt(vc.res.rows.filter((x) => !(vc.marks[x.id] || {}).ok).length);
  });
  $('#vcResult').addEventListener('input', (e) => {
    const id = e.target.dataset.memo;
    if (id == null) return;
    (vc.marks[id] || (vc.marks[id] = {})).memo = e.target.value;
  });
})();
