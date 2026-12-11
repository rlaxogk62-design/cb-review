/* ⑲ 금융거래조회서 화면 — 계산은 confirm.py (진행표 · 계좌 대사 · 회신에서 더 볼 것 · 조회서 초안). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 고른 파일은 이 화면에서 읽어 /api/confirm/run 으로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * 처음 한 번만 파일을 보내고, 열 · 기준 · 진행표 날짜를 바꿔 다시 셀 때는 메모리에 남은 파일 번호(id)만 보낸다.
 * 쪽 보기는 ⑱ 증빙 대사와 같은 모양(vc 칸 이름 · tools.css) — 글자층 낱말을 제자리에 다시 그리고 찾은 자리를 칠한다. PC는 쪽 그림(/api/confirm/img) 위에 칠한다.
 * 확인 표시 · 메모 · 진행표에서 고친 날짜는 이 화면의 변수에만 두고 조서 엑셀에 싣는다 (새로 고치면 사라짐). app.js의 $, esc, fmt, toast, api, saveFile을 쓴다.
 */
'use strict';
(function () {
  const box = $('#cfTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';

  const WEB = !!window.CBR_WEB;
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const ST = { ok: '일치', diff: '차이', part: '확인할 것', miss: '회신에 없음', unseen: '못 봄' };
  const TONE = { ok: 'good', diff: 'bad', part: 'warn', miss: 'bad', unseen: '' };
  const BS = { draft: '초안', wait: '회신 기다림', remind: '재발송 대상', wait2: '재발송 후 기다림', none: '회신 없음 — 대체 절차', got: '회신 받음' };
  const BTONE = { draft: '', wait: '', remind: 'warn', wait2: '', none: 'bad', got: 'good' };
  const DN = { sent: '발송일', resent: '재발송일', recv: '회신일' };
  const FIL = [['all', '모두'], ['ok', '일치'], ['diff', '차이'], ['part', '확인할 것'], ['miss', '회신에 없음'], ['unseen', '못 봄'], ['undone', '확인 안 한 것']];
  const SRC = { text: '글자층', ocr: '글자 인식', none: '글자 없음' };
  const STEP = 300;
  const MAX_MB = 200;
  const cf = { book: null, pdfs: [], id: '', send: true, res: null, map: null, sheet: '', marks: {}, open: new Set(), big: new Set(), fil: 'all', limit: STEP,
    pages: {}, urls: {}, running: false, again: false, timer: null, etimer: null, rulesTouched: false, rulesSig: '', edits: {} };

  const num = (v) => (Number.isInteger(v) ? fmt(v) : Number(v).toLocaleString('ko-KR', { maximumFractionDigits: 4 }));
  const won = (v) => (v == null || v === '' ? '<span class="muted">—</span>' : esc(num(v)));
  const pill = (t, tone) => `<span class="bkpill ${tone || ''}">${esc(t)}</span>`;
  const cut = (s, n) => { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; };
  const pct = (v) => `${(v * 100).toFixed(3)}%`;
  const size = (b) => (b < 1024 * 1024 ? `${fmt(Math.max(1, Math.round(b / 1024)))}KB` : `${(b / 1048576).toFixed(1)}MB`);
  const today = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
  const BOOK_HINT = '엑셀 · CSV — 금융기관 · 지점 · 계좌번호 · 종류 · 통화 · 장부 잔액 · 발송일 · 재발송일 · 회신일 (이 탭의 조서 엑셀을 다시 넣어도 됨)';
  const PDF_HINT = '없어도 됩니다 — 여러 개를 한꺼번에 고를 수 있고, 더 고르면 앞의 것에 보탭니다';

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">조회 · 금융기관</div>
    <h1>금융거래조회서 — 조회서 초안 · 발송 회신 상태 · 회신 대사</h1>
    <p>계좌 목록(금융기관 · 계좌번호 · 장부 잔액)을 넣으면 금융기관마다 <b>조회서 초안</b>을 만들고, 발송 · 재발송 · 회신 날짜로 <b>어디까지 왔는지</b> 보여 줍니다.
      회신 PDF를 넣으면 계좌마다 <b>회신의 계좌번호 줄에서 장부 잔액</b>을 찾고, 계좌 목록에 없는 번호와 대출 · 보증 · 담보 같은 글을 따로 모읍니다.
      찾지 못한 것은 다른 숫자로 바꿔 맞추지 않습니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="jtfiles vcfiles cffiles">
      <div><label class="ctpick"><input type="file" id="cfBook" accept=".xlsx,.xlsm,.csv,.txt,.tsv"><span>계좌 목록</span></label>
        <span id="cfBookName" class="muted">${BOOK_HINT}</span>
        <button class="ghost hidden" data-clr="book">빼기</button></div>
      <div><label class="ctpick"><input type="file" id="cfPdfs" accept=".pdf,application/pdf" multiple><span>회신 PDF</span></label>
        <span id="cfPdfName" class="muted">${PDF_HINT}</span>
        <button class="ghost hidden" data-clr="pdfs">모두 빼기</button></div>
      <div id="cfPdfList" class="vcpdflist hidden"></div>
    </div>
    <div class="bkform vcopts cfopts">
      <label>기준일 <small class="muted">보고기간말</small><input type="date" id="cfAsof"></label>
      <label>오늘 <small class="muted">경과일을 셀 날</small><input type="date" id="cfToday" value="${today()}"></label>
      <label>재발송 기준 <small class="muted">발송 후 일</small><input id="cfRemind" value="14" autocomplete="off" inputmode="numeric"></label>
      <label>회신 없음 기준 <small class="muted">재발송 후 일</small><input id="cfGive" value="14" autocomplete="off" inputmode="numeric"></label>
    </div>
    <details class="cfdraftopts"><summary>조회서 초안에 적을 회사 · 감사인 <small class="muted">초안 엑셀에만 들어갑니다</small></summary>
      <div class="bkform cfopts">
        <label>회사명<input id="cfCo" autocomplete="off"></label>
        <label>감사인<input id="cfAud" autocomplete="off"></label>
        <label class="cfwide">주소 <small class="muted">회신 받을 곳</small><input id="cfAddr" autocomplete="off"></label>
        <label>담당자<input id="cfWho" autocomplete="off"></label>
        <label>연락처<input id="cfTel" autocomplete="off"></label>
        <label class="vccheck"><input type="checkbox" id="cfShowAmt"> 조회서에 장부 잔액 적기</label>
      </div>
    </details>
    <div class="scbar"><button id="cfGo" class="primary alt">대사하기</button><button id="cfXlsx" disabled>조서 엑셀</button>
      <button id="cfDraft" disabled>조회서 초안 엑셀</button><span id="cfProg" class="muted"></span></div>
    <div class="note">넣은 파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다 — PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다.
      이 화면은 조회서를 보내지 않습니다 — 초안을 만들고, 발송 · 회신 날짜는 진행표에 적습니다.
      ${WEB ? '<b>웹판은 글자가 들어 있는 PDF만 읽습니다</b> — 스캔한 회신은 PC 대시보드에서 넣어 주세요(윈도우 글자 인식).'
    : '글자가 없는 쪽(스캔)은 윈도우 글자 인식으로 읽습니다 — 숫자를 틀리게 읽을 수 있으니 칠한 자리를 그림에서 확인하세요.'}
      새로 고치면 확인 표시 · 메모 · 고친 날짜가 사라지니 조서 엑셀을 받아 두세요.</div>
  </div>
  <details id="cfRules" class="card lsrules" open>
    <summary><span class="kicker">기준</span><span>무엇을 어떻게 보나 — 보는 것 7가지 · 판정 · 진행 상태 · 근거 조항</span><span id="cfRulesWhen" class="lsrules-when"></span></summary>
    <div id="cfRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>
  <div id="cfMapBox" class="card hidden"></div>
  <div id="cfResult" class="hidden"></div>`;

  /* ---------------------------------------------------------------- 기준표 (confirm.criteria — 계산이 쓰는 같은 글) */
  function rulesDraw(o) {
    const sig = JSON.stringify(o);
    if (sig === cf.rulesSig) return;
    cf.rulesSig = sig;
    $('#cfRulesWhen').textContent = `원문 대조 ${o.checked}`;
    const checks = o.checks.map((x) => `<tr><td><b>${esc(x.name)}</b></td><td data-h="어떻게">${esc(x.how)}</td><td data-h="차이로 보는 것">${esc(x.diff)}</td></tr>`).join('');
    const verdicts = o.verdicts.map((x) => `<tr><td>${pill(x.name, TONE[x.k])}</td><td data-h="뜻">${esc(x.say)}</td></tr>`).join('');
    const sts = o.statuses.map((x) => `<tr><td>${pill(x.name, BTONE[x.k])}</td><td data-h="뜻">${esc(x.say)}</td></tr>`).join('');
    const roles = o.roles.map((r) => `<li><b>${esc(r.role)}</b>${r.need ? ' <small>(꼭)</small>' : ''} — ${esc(r.ex)}</li>`).join('');
    $('#cfRulesBody').innerHTML = `
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>보는 것</th><th>어떻게</th><th>차이로 보는 것</th></tr>${checks}</table></div>
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>계좌 판정</th><th>뜻</th></tr>${verdicts}</table></div>
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>진행 상태</th><th>뜻</th></tr>${sts}</table></div>
      <ul class="vcwhy">${o.why.map((x) => `<li><b>${esc(x.p)}</b> — ${esc(x.say)}</li>`).join('')}</ul>
      <details><summary>계좌 목록에서 읽는 열</summary><ul>${roles}</ul></details>
      <details><summary>고칠 수 있는 기준</summary><ul>${o.opts.map((x) => `<li><b>${esc(x.name)}</b> — ${esc(x.say)}</li>`).join('')}</ul></details>
      <details><summary>읽는 법</summary><ul>${o.read.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <details><summary>이 화면이 하지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <p class="lsrules-say"><small class="muted">근거: ${esc(o.src)}</small></p>`;
  }
  $('#cfRules > summary').addEventListener('click', () => { cf.rulesTouched = true; });
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).confirm;     // 웹: 빌드 때 넣어 둔 표를 먼저 그린다
  if (pre) rulesDraw(pre);
  api('/api/confirm/rules').then(rulesDraw).catch(() => {
    if (!pre) $('#cfRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------------------------------------------------------------- 넣기 */
  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  function dropUrls() {
    Object.values(cf.urls).forEach((u) => URL.revokeObjectURL(u));
    cf.urls = {};
  }
  function reset() {
    dropUrls();
    Object.assign(cf, { id: '', send: true, res: null, marks: {}, open: new Set(), big: new Set(), fil: 'all', limit: STEP, pages: {}, edits: {} });
    $('#cfXlsx').disabled = true;
    $('#cfDraft').disabled = true;
    $('#cfResult').classList.add('hidden');
    $('#cfMapBox').classList.add('hidden');
    $('#cfProg').textContent = '';
  }
  function filesSay() {
    const b = cf.book, ps = cf.pdfs;
    const bn = $('#cfBookName'), pn = $('#cfPdfName');
    bn.textContent = b ? `${b.name} · ${size(b.size)}` : BOOK_HINT;
    bn.classList.toggle('picked', !!b);
    box.querySelector('[data-clr="book"]').classList.toggle('hidden', !b);
    const tot = ps.reduce((a, f) => a + f.size, 0);
    pn.textContent = ps.length ? `${fmt(ps.length)}개 · ${size(tot)}` : PDF_HINT;
    pn.classList.toggle('picked', ps.length > 0);
    box.querySelector('[data-clr="pdfs"]').classList.toggle('hidden', !ps.length);
    const list = $('#cfPdfList');
    list.classList.toggle('hidden', !ps.length);
    list.innerHTML = ps.length ? `<details${ps.length <= 6 ? ' open' : ''}><summary>넣은 회신 PDF ${fmt(ps.length)}개</summary><ul>${ps.map((f, i) =>
      `<li><span>${esc(f.name)}</span> <small class="muted">${size(f.size)}</small> <button class="ghost" data-del="${i}">빼기</button></li>`).join('')}</ul></details>` : '';
  }
  $('#cfBook').addEventListener('change', (e) => {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    cf.book = f; cf.map = null; cf.sheet = '';
    filesSay(); reset();
  });
  $('#cfPdfs').addEventListener('change', (e) => {
    const add = [...e.target.files];
    e.target.value = '';
    if (!add.length) return;
    const have = new Set(cf.pdfs.map((f) => `${f.name}|${f.size}`));
    const bad = add.filter((f) => !/\.pdf$/i.test(f.name));
    add.filter((f) => /\.pdf$/i.test(f.name) && !have.has(`${f.name}|${f.size}`)).forEach((f) => cf.pdfs.push(f));
    if (bad.length) toast(`PDF가 아닌 파일 ${bad.length}개는 넣지 않았습니다 — 그림 회신은 PDF로 바꿔 넣어 주세요.`, true, 7000);
    filesSay(); reset();
  });
  box.querySelector('.cffiles').addEventListener('click', (e) => {
    const k = e.target.dataset.clr, d = e.target.dataset.del;
    if (k === 'book') { cf.book = null; cf.map = null; cf.sheet = ''; }
    else if (k === 'pdfs') cf.pdfs = [];
    else if (d != null) cf.pdfs.splice(+d, 1);
    else return;
    filesSay(); reset();
  });
  $('#cfGo').addEventListener('click', () => run());
  $('#cfXlsx').addEventListener('click', xlsx);
  $('#cfDraft').addEventListener('click', draftXlsx);
  const opts = () => ({ asof: $('#cfAsof').value, today: $('#cfToday').value, remind: $('#cfRemind').value.trim(), give: $('#cfGive').value.trim() });
  async function allFiles() {
    const pdfs = [];
    for (const f of cf.pdfs) pdfs.push({ name: f.name, b64: await readB64(f) });
    return { book: { name: cf.book.name, b64: await readB64(cf.book) }, pdfs };
  }
  function tick(t0, say) {
    clearInterval(cf.timer);
    const f = () => { $('#cfProg').textContent = `${say} ${Math.round((Date.now() - t0) / 1000)}초`; };
    f();
    cf.timer = setInterval(f, 1000);
  }
  async function run() {
    if (cf.running) { cf.again = true; return; }
    if (!cf.book) { toast('계좌 목록 파일을 넣어 주세요.', true); return; }
    if (cf.pdfs.reduce((a, f) => a + f.size, 0) > MAX_MB * 1048576) { toast(`회신 PDF 크기 합계가 ${MAX_MB}MB를 넘습니다 — 나눠 넣어 주세요.`, true); return; }
    cf.running = true; $('#cfGo').disabled = true;
    try {
      const body = { opts: opts(), map: cf.map, sheet: cf.sheet, edits: cf.edits };
      const fresh = !(cf.id && !cf.send);
      if (!fresh) body.id = cf.id;
      else { tick(Date.now(), '파일을 읽는 중…'); body.files = await allFiles(); }
      tick(Date.now(), fresh && cf.pdfs.length ? `회신을 읽고 계좌마다 찾는 중… (${WEB ? '쪽이 많으면 몇 분' : '스캔 쪽이 있으면 글자 인식에 쪽마다 몇 초'})` : '세는 중…');
      let r;
      try {
        r = await post('/api/confirm/run', body);
      } catch (e) {
        if (body.id && /메모리에 없습니다/.test(e.message)) {          // 대시보드를 다시 켰으면 파일을 한 번 더 보낸다
          delete body.id;
          body.files = await allFiles();
          r = await post('/api/confirm/run', body);
        } else throw e;
      }
      cf.id = r.id; cf.send = false;
      clearInterval(cf.timer);
      if (r.need && r.need.length) {
        cf.res = null;
        $('#cfProg').textContent = '';
        $('#cfXlsx').disabled = true; $('#cfDraft').disabled = true;
        $('#cfResult').classList.add('hidden');
        if (!cf.rulesTouched) $('#cfRules').open = false;
        mapDraw(r.book, r.need);
        $('#cfMapBox').scrollIntoView({ behavior: 'smooth', block: 'start' });
        return;
      }
      const first = !cf.res;
      cf.res = r;
      cf.limit = Math.max(cf.limit, STEP);
      $('#cfProg').textContent = `${r.made} · ${r.sec}초`;
      if (!cf.rulesTouched) $('#cfRules').open = false;
      $('#cfXlsx').disabled = false; $('#cfDraft').disabled = false;
      mapDraw(r.book, null);
      draw(first);
    } catch (e) {
      clearInterval(cf.timer);
      $('#cfProg').textContent = '';
      toast(e.message, true, 9000);
    } finally {
      cf.running = false; $('#cfGo').disabled = false;
      if (cf.again) { cf.again = false; run(); }
    }
  }
  async function xlsx() {
    if (!cf.res || !cf.res.rid || cf.running) return;
    const b = $('#cfXlsx'), keep = $('#cfProg').textContent;
    b.disabled = true;
    tick(Date.now(), '조서 엑셀을 만드는 중…');
    try {
      const r = await post('/api/confirm/xlsx', { id: cf.res.rid, marks: cf.marks });
      await saveFile(r, '금융거래조회.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { clearInterval(cf.timer); $('#cfProg').textContent = keep; b.disabled = false; }
  }
  async function draftXlsx() {
    if (!cf.res || !cf.res.rid || cf.running) return;
    const b = $('#cfDraft'), keep = $('#cfProg').textContent;
    b.disabled = true;
    tick(Date.now(), '조회서 초안을 만드는 중…');
    try {
      const d = { co: $('#cfCo').value, aud: $('#cfAud').value, addr: $('#cfAddr').value, who: $('#cfWho').value, tel: $('#cfTel').value, show_amt: $('#cfShowAmt').checked };
      const r = await post('/api/confirm/draft', { id: cf.res.rid, draft: d });
      await saveFile(r, '조회서초안.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { clearInterval(cf.timer); $('#cfProg').textContent = keep; b.disabled = false; }
  }

  /* ---------------------------------------------------------------- 열 맞추기 (계좌 목록) */
  function mapDraw(S, need) {
    const el = $('#cfMapBox');
    el.classList.remove('hidden');
    const cur = S.map || {};
    const must = new Set(['bank', 'acct', 'amt']);
    const sels = S.roles.map(([k, nm]) => `<label>${esc(nm)}${must.has(k) ? ' <small class="muted">(꼭)</small>' : ''}<select data-role="${k}"><option value="">(없음)</option>${S.cols.map((c) =>
      `<option value="${c.j}"${cur[k] === c.j ? ' selected' : ''}>${esc(cut(c.head, 18))}${c.ex.length ? ` — ${esc(cut(c.ex.join(' · '), 26))}` : ''}</option>`).join('')}</select></label>`).join('');
    el.innerHTML = `<details class="lsrules jtmap"${need ? ' open' : ''}><summary><span class="kicker">열</span><span>열 맞추기 — ${esc(cut(S.name, 40))}</span>
        <span class="lsrules-when">${need ? '' : '알아본 열이 틀리면 고쳐서 다시 대사'}</span></summary>
      <div class="jtsrchead">${S.sheet ? `시트 ${esc(S.sheet)} · ` : ''}제목 ${S.head_row}째 줄${need ? '' : ` · ${fmt(S.n)}줄`}</div>
      ${need ? `<div class="alert warn">${esc(need.join(' · '))} 열을 찾지 못했습니다 — 아래에서 골라 주세요.</div>` : ''}
      ${S.sheets && S.sheets.length > 1 ? `<div class="bkform"><label>시트<select data-sheet="1">${S.sheets.map((x) => `<option${x === S.sheet ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label></div>` : ''}
      <div class="jtmapgrid">${sels}</div>
      <div class="scbar"><button class="primary alt" id="cfReMap">이 열로 다시 대사</button>
        <span class="muted">꼭: 금융기관 · 계좌번호 · 장부 잔액 — 날짜 열이 있으면 진행 상태를 셉니다</span></div>
    </details>`;
  }
  $('#cfMapBox').addEventListener('change', (e) => {
    if (!e.target.dataset.sheet) return;
    cf.sheet = e.target.value; cf.map = null;
    run();
  });
  $('#cfMapBox').addEventListener('click', (e) => {
    if (e.target.id !== 'cfReMap') return;
    const m = {};
    $('#cfMapBox').querySelectorAll('[data-role]').forEach((s) => { if (s.value !== '') m[s.dataset.role] = +s.value; });
    cf.map = m;
    run();
  });

  /* ---------------------------------------------------------------- 결과 */
  const fname = (f) => ((cf.res.files[f] || {}).name || `${f + 1}번째 파일`);
  function draw(first) {
    const R = cf.res, el = $('#cfResult');
    el.classList.remove('hidden');
    const K = R.book;
    const say = R.say.length ? `<div class="alert warn"><ul>${R.say.slice(0, 30).map((s) => `<li>${esc(s)}</li>`).join('')}${R.say.length > 30 ? `<li>그 밖에 ${fmt(R.say.length - 30)}개 — 조서 엑셀 '요약'에</li>` : ''}</ul></div>` : '';
    const fl = R.files.map((f) => `<div><b>${esc(f.name)}</b><small>${fmt(f.pages)}쪽 — 글자층 ${fmt(f.text)} · 글자 인식 ${fmt(f.ocr)} · 글자 없음 ${fmt(f.none)} · ${f.banks.length
      ? esc(f.banks.map(([n, h]) => `${n} (${h})`).join(' · ')) : '이은 금융기관 없음'}${f.asof === false ? ' · 기준일 날짜 없음' : ''}${f.note ? ` · ${esc(f.note)}` : ''}</small></div>`).join('');
    const bsum = Object.entries(BS).filter(([k]) => R.bcount[k]).map(([k, nm]) => `<span>${pill(nm, BTONE[k])} ${fmt(R.bcount[k])}곳</span>`).join('');
    el.innerHTML = `<div class="card">
      <div class="cardhead"><span class="kicker">결과</span> 금융거래조회서 <span class="muted" id="cfHeadSay"></span></div>
      <div class="ftdocs vcdocs"><div><b>계좌 목록</b> ${esc(K.name)}<small>${fmt(K.n)}줄 · 금융기관 ${fmt(R.banks.length)}곳${K.sheet ? ` · 시트 ${esc(K.sheet)}` : ''} · 제목 ${K.head_row}째 줄${K.total ? ` · 합계 줄 ${fmt(K.total)}개 뺌` : ''}</small></div>
        ${R.files.length > 6 ? `<details><summary>회신 PDF ${fmt(R.files.length)}개 · ${fmt(R.pages_n)}쪽</summary><div class="ftdocs">${fl}</div></details>` : fl}</div>
      ${say}
    </div>
    <div class="card"><div class="cardhead"><span class="kicker">진행표</span> 금융기관 ${fmt(R.banks.length)}곳 <span class="muted">오늘 ${esc(R.opts.today)} · 날짜를 고치면 바로 다시 셉니다</span></div>
      <div class="cfbsum">${bsum}</div>
      <div class="scroll cfbankwrap"><table class="bktable cfbank"><tr><th class="l">금융기관</th><th>계좌 · 장부 잔액</th><th>발송일</th><th>재발송일</th><th>회신일</th><th class="l">상태</th><th class="l">살펴볼 것</th></tr>
        ${R.banks.map(bankRow).join('')}</table></div>
    </div>
    <div class="card"><div class="cardhead"><span class="kicker">계좌</span> 계좌 대사 <span class="muted">줄을 누르면 회신에서 찾은 자리를 보여 줍니다</span></div><div id="cfList"></div></div>
    <div class="card"><div class="cardhead"><span class="kicker">살펴볼 것</span> 회신에서 더 볼 것 <span class="muted">계좌 목록에 없는 번호 ${fmt(R.unrec.length)}개 · 약정 · 담보 글 ${fmt(R.kws.length)}줄</span></div>
      <div id="cfMore"></div></div>`;
    listDraw();
    moreDraw();
    if (first) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  function bankRow(b) {
    const files = b.files.map((i) => `${esc(cut(fname(i), 28))} (${esc(b.fhow[String(i)] || '')})`).join(' · ');
    const cnt = Object.entries(b.cnt).filter(([k, v]) => v && k !== 'ok').map(([k, v]) => `${ST[k]} ${v}`);
    const look = b.flags.concat(cnt);
    return `<tr class="cfbrow${b.edited ? ' edited' : ''}" data-k="${esc(b.k)}">
      <td class="l cfbname"><b>${esc(b.bank)}</b>${b.branch ? `<small>${esc(b.branch)}</small>` : ''}</td>
      <td class="cfbn" data-h="계좌 · 장부 잔액">${fmt(b.n)}개<small>${esc(num(b.sum))}${b.nosum ? ` · 잔액 빈 줄 ${fmt(b.nosum)}` : ''}</small></td>
      ${['sent', 'resent', 'recv'].map((k) => `<td class="cfbd" data-h="${DN[k]}"><input type="date" data-d="${k}" value="${esc(b[k])}" aria-label="${esc(b.bank)} ${DN[k]}"></td>`).join('')}
      <td class="l cfbst" data-h="상태">${pill(BS[b.st], BTONE[b.st])}<small>${esc(b.how)}${b.edited ? ' · 진행표에서 고침' : ''}</small></td>
      <td class="l cfblook" data-h="살펴볼 것">${look.length ? esc(look.join(' · ')) : '<span class="muted">—</span>'}${files ? `<small>회신 파일: ${files}</small>` : ''}</td></tr>`;
  }
  function shown(x) {
    if (cf.fil === 'all') return true;
    if (cf.fil === 'undone') return !(cf.marks[x.id] || {}).ok;
    return x.st === cf.fil;
  }
  function listDraw() {
    const R = cf.res;
    const cnt = (k) => (k === 'all' ? R.rows.length : k === 'undone' ? R.rows.filter((x) => !(cf.marks[x.id] || {}).ok).length : R.count[k] || 0);
    const rows = R.rows.filter(shown);
    const body = rows.length
      ? `<div class="scroll vclistwrap"><table class="bktable vclist cflist"><tr><th class="l">판정</th><th class="l">금융기관 · 계좌번호</th><th class="l">종류 · 통화</th><th>장부 잔액</th><th class="l">찾은 곳</th><th class="l">까닭</th><th>확인함</th></tr>
        ${rows.slice(0, cf.limit).map(rowHtml).join('')}</table></div>
        ${rows.length > cf.limit ? `<div class="scbar"><button class="ghost" id="cfMoreRows">${fmt(Math.min(STEP, rows.length - cf.limit))}줄 더 보기</button><span class="muted">${fmt(cf.limit)} / ${fmt(rows.length)}줄</span></div>` : ''}`
      : '<p class="muted">이 거름에 맞는 계좌가 없습니다.</p>';
    $('#cfList').innerHTML = `<div class="chips vcfil cffil">${FIL.map(([k, nm]) => `<button class="chip${cf.fil === k ? ' on' : ''}" data-f="${k}">${esc(nm)}<small>${fmt(cnt(k))}</small></button>`).join('')}</div>${body}`;
    headSay();
    cf.open.forEach((id) => { if (id[0] === 'a') viewLoad(id); });
  }
  function headSay() {
    const el = $('#cfHeadSay'), R = cf.res;
    if (!el || !R) return;
    const n = R.rows.filter((x) => (cf.marks[x.id] || {}).ok).length;
    el.textContent = `${R.made} · 계좌 확인함 ${fmt(n)} / ${fmt(R.rows.length)}`;
  }
  function rowHtml(x) {
    const m = cf.marks[x.id] || {};
    const open = cf.open.has(x.id);
    const b = x.best;
    return `<tr class="bkrow vcrow cfrow${open ? ' on' : ''}${m.ok ? ' done' : ''}" data-id="${esc(x.id)}">
      <td class="l">${pill(ST[x.st], TONE[x.st])}</td>
      <td class="l vcno"><b>${esc(x.bank || '—')}${x.branch ? ` <small class="cfinl">${esc(x.branch)}</small>` : ''}</b><small>${esc(x.acct || '—')}</small></td>
      <td class="l vccust" data-h="종류 · 통화">${esc([x.kind, x.cur].filter(Boolean).join(' · ') || '—')}</td>
      <td class="vcamt" data-h="장부 잔액">${won(x.amt)}</td>
      <td class="l vcwhere" data-h="찾은 곳">${b ? `${esc(cut(b.fname, 32))} · ${fmt(b.n)}쪽<small>${esc(SRC[b.src] || '')}${b.amt ? ` · 잔액 ${esc(b.amt.txt)}` : ''}</small>` : '<span class="muted">—</span>'}</td>
      <td class="l vcsay" data-h="까닭">${esc(x.say.join(' · ') || '계좌번호 줄에서 장부 잔액을 찾음')}</td>
      <td><label class="ftok"><input type="checkbox" data-ok="${esc(x.id)}"${m.ok ? ' checked' : ''}> 확인함</label></td></tr>
      ${open ? detail(x, 7) : ''}`;
  }
  function hitLine(cls, nm, h, want) {
    return `<div class="vchit ${cls}"><b>${esc(nm)}</b> ${esc(h.txt)}${h.how === 'mask' ? ' <small class="vcwhy2">(가린 번호)</small>' : ''}
      <small class="vcsnip">${want ? `장부 ${esc(want)} · ` : ''}쪽 글: ${esc(h.snip)}</small></div>`;
  }
  const memo = (id) => `<label class="ftmemo">메모 (조서 엑셀에 들어감)<input data-memo="${esc(id)}" value="${esc((cf.marks[id] || {}).memo || '')}" placeholder="회신 원본 확인 · 회사 답변 · 대체 절차" autocomplete="off"></label>`;
  function viewBox(id, f, n, legend) {
    const big = cf.big.has(id);
    return `<div class="vcview" data-view="${esc(id)}"><p class="muted">쪽을 그리는 중…</p></div>
      <div class="scbar vcviewbar"><button class="ghost" data-big="${esc(id)}">${big ? '작게 보기' : '크게 보기'}</button>
        <button class="ghost" data-open="${f}:${n}">원본 PDF에서 ${fmt(n)}쪽 열기</button>
        <span class="vclegend">${legend.map(([c, t]) => `<span><i class="${c}"></i>${esc(t)}</span>`).join('')}</span></div>`;
  }
  function detail(x, span) {
    const b = x.best;
    let hits = '', view = '';
    if (b) {
      const lines = [hitLine('cust', '계좌번호', b.acct, x.acct)];
      if (b.amt) lines.push(hitLine('amt', '장부 잔액', b.amt, x.amt != null ? num(x.amt) : ''));
      else if (x.amt != null) {
        lines.push(`<div class="vchit miss"><b>장부 잔액</b> <span>계좌번호 줄에서 못 찾음</span><small class="vcsnip">장부 ${esc(num(x.amt))}${b.nums.length
          ? ` · 회신 줄의 금액: ${esc(b.nums.map((h) => h.txt).join(' · '))}` : ' · 회신 줄에 금액이 없음'}</small></div>`);
      }
      if (x.found > 1) lines.push(`<p class="muted vcother">같은 계좌번호가 회신 ${fmt(x.found)}곳에 있음 — 잔액이 맞는 곳을 먼저 보여 줌</p>`);
      hits = `<div class="vchits">${lines.join('')}</div>`;
      view = viewBox(x.id, b.f, b.n, [['cust', '계좌번호'], ['amt', '장부 잔액'], ['doc', '회신 줄의 다른 금액']]);
    }
    return `<tr class="bkdetail"><td colspan="${span}"><div class="ftdet vcdet">
      <div class="ftwhy">${esc(x.say.join(' · ') || '회신의 계좌번호 줄에서 장부 잔액과 같은 숫자를 찾음')}</div>
      ${hits}${view}${memo(x.id)}
    </div></td></tr>`;
  }

  /* ---------------------------------------------------------------- 회신에서 더 볼 것 (계좌 목록에 없는 번호 · 약정 · 담보 글) */
  function moreDraw() {
    const R = cf.res;
    const urow = (u) => moreRow(u, `<b>${esc(u.txt)}</b>${u.times > 1 ? `<small>같은 번호 ${fmt(u.times)}번</small>` : ''}`);
    const krow = (k) => moreRow(k, `<b>${esc(k.kw)}</b>`);
    const tbl = (head, rows) => `<div class="scroll cfmorewrap"><table class="bktable cfmore"><tr><th class="l">회신 파일 · 쪽</th><th class="l">${head}</th><th class="l">그 줄 글</th><th>확인함</th></tr>${rows}</table></div>`;
    $('#cfMore').innerHTML = `
      <h3 class="cfh3">계좌 목록에 없는 번호 <small class="muted">${fmt(R.unrec.length)}개</small></h3>
      <p class="muted cfsay">회신에 계좌번호 모양으로 적혀 있는데 계좌 목록에 없는 번호입니다 — 계좌인지, 장부에서 빠진 계좌인지 눈으로 확인하세요 (ISA 500 문단 11).</p>
      ${R.unrec.length ? tbl('번호', R.unrec.map(urow).join('')) : `<p class="muted">${R.files.length ? '없음' : '회신 PDF를 넣지 않았습니다'}</p>`}
      <h3 class="cfh3">약정 · 담보 글 <small class="muted">${fmt(R.kws.length)}줄</small></h3>
      <p class="muted cfsay">대출 · 보증 · 담보 같은 낱말과 금액이 한 줄에 있는 곳입니다 — 장부와 주석(담보 · 지급보증 · 약정 사항)에 있는지 확인하세요.</p>
      ${R.kws.length ? tbl('낱말', R.kws.map(krow).join('')) : `<p class="muted">${R.files.length ? '없음' : '회신 PDF를 넣지 않았습니다'}</p>`}`;
    cf.open.forEach((id) => { if (id[0] !== 'a') viewLoad(id); });
  }
  function moreRow(u, what) {
    const m = cf.marks[u.id] || {};
    const open = cf.open.has(u.id);
    return `<tr class="bkrow cfmrow${open ? ' on' : ''}${m.ok ? ' done' : ''}" data-id="${esc(u.id)}">
      <td class="l cfmf">${esc(cut(u.fname, 30))} · ${fmt(u.n)}쪽<small>${esc(SRC[u.src] || '')}</small></td>
      <td class="l cfmw" data-h="">${what}</td>
      <td class="l cfml" data-h="그 줄 글">${esc(u.line)}</td>
      <td><label class="ftok"><input type="checkbox" data-ok="${esc(u.id)}"${m.ok ? ' checked' : ''}> 확인함</label></td></tr>
      ${open ? moreDetail(u) : ''}`;
  }
  function moreDetail(u) {
    const legend = u.id[0] === 'u' ? [['doc', '계좌 목록에 없는 번호']] : [['date', '낱말'], ['amt', '금액']];
    return `<tr class="bkdetail"><td colspan="4"><div class="ftdet vcdet">${viewBox(u.id, u.f, u.n, legend)}${memo(u.id)}</div></td></tr>`;
  }

  /* ---------------------------------------------------------------- 쪽 보기 — ⑱과 같은 모양 */
  function itemOf(id) {
    const R = cf.res;
    if (!R) return null;
    if (id[0] === 'a') {
      const x = R.rows.find((r) => r.id === id);
      if (!x || !x.best) return null;
      const b = x.best;
      return { f: b.f, n: b.n, marks: [['cust', b.acct.boxes]].concat(b.amt ? [['amt', b.amt.boxes]] : [], b.nums.map((h) => ['doc', h.boxes])) };
    }
    const u = (id[0] === 'u' ? R.unrec : R.kws).find((r) => r.id === id);
    if (!u) return null;
    return { f: u.f, n: u.n, marks: id[0] === 'u' ? [['doc', u.hit.boxes]] : [['date', u.hit.boxes]].concat(u.nums.map((h) => ['amt', h.boxes])) };
  }
  async function viewLoad(id) {
    const el = box.querySelector(`[data-view="${CSS.escape(id)}"]`);
    const it = itemOf(id);
    if (!el || !it) return;
    const key = `${it.f}:${it.n}`;
    try {
      const pg = cf.pages[key] || (cf.pages[key] = await api(`/api/confirm/page?id=${encodeURIComponent(cf.res.id)}&f=${it.f}&n=${it.n}`));
      viewDraw(el, pg, it, cf.big.has(id));
    } catch (e) {
      el.innerHTML = `<p class="muted">쪽을 그리지 못했습니다 — ${esc(e.message)}</p>`;
    }
  }
  function viewDraw(el, pg, it, big) {
    const words = pg.words.map(([t, X, Y, , H]) => `<span style="left:${pct(X)};top:${pct(Y)};font-size:${(H * 82).toFixed(2)}cqh">${esc(t)}</span>`).join('');
    const marks = it.marks.flatMap(([k, bs]) => bs.map((b) => `<i class="vcbox ${k}" style="left:${pct(b[0])};top:${pct(b[1])};width:${pct(b[2])};height:${pct(b[3])}"></i>`)).join('');
    const img = pg.img ? `<img alt="" src="/api/confirm/img?id=${encodeURIComponent(cf.res.id)}&f=${pg.f}&n=${pg.n}">` : '';
    el.innerHTML = `<div class="vcpagewrap${big ? ' big' : ''}"><div class="vcpage" style="aspect-ratio:${pg.W} / ${pg.H}">${img}<div class="vcwords">${words}</div>${marks}</div></div>
      <small class="muted vcpagesay">${esc(fname(pg.f))} · ${fmt(pg.n)}쪽 · ${esc(SRC[pg.src] || '')} — ${pg.src === 'ocr' ? '글자 인식으로 읽은 쪽이라 숫자를 틀리게 읽었을 수 있습니다. 칠한 자리를 그림에서 확인하세요.'
    : pg.img ? '쪽 그림을 받는 동안은 글자층을 다시 그린 모양이 보입니다.' : '글자층을 제자리에 다시 그린 모양입니다 — 글꼴 · 선 · 도장은 보이지 않으니 원본은 아래 단추로 여세요.'}</small>`;
    const page = el.querySelector('.vcpage'), wrap = el.querySelector('.vcpagewrap');
    const im = el.querySelector('img');
    const focus = () => {
      const first = page.querySelector('.vcbox');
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
    setTimeout(focus, 30);                     // 화면이 그려진 뒤 찾은 자리로 (requestAnimationFrame은 가려진 탭에서 돌지 않음)
  }
  function openPdf(f, n) {
    const file = cf.pdfs[f];
    if (!file) { toast('그 PDF를 찾지 못했습니다 — 파일을 다시 넣어 주세요.', true); return; }
    const u = cf.urls[f] || (cf.urls[f] = URL.createObjectURL(file));
    window.open(`${u}#page=${n}`, '_blank', 'noopener');
  }

  $('#cfResult').addEventListener('click', (e) => {
    const fb = e.target.closest('.cffil .chip');
    if (fb) { cf.fil = fb.dataset.f; cf.limit = STEP; listDraw(); return; }
    if (e.target.id === 'cfMoreRows') { cf.limit += STEP; listDraw(); return; }
    const bg = e.target.closest('[data-big]');
    if (bg) {
      const id = bg.dataset.big;
      if (cf.big.has(id)) cf.big.delete(id); else cf.big.add(id);
      bg.textContent = cf.big.has(id) ? '작게 보기' : '크게 보기';
      viewLoad(id);
      return;
    }
    const op = e.target.closest('[data-open]');
    if (op) { const [f, n] = op.dataset.open.split(':').map(Number); openPdf(f, n); return; }
    if (e.target.closest('label.ftok, .ftmemo, a, button, input, .bkdetail')) return;
    const tr = e.target.closest('tr.cfrow, tr.cfmrow');
    if (!tr) return;
    const id = tr.dataset.id;
    if (cf.open.has(id)) cf.open.delete(id); else cf.open.add(id);
    const nx = tr.nextElementSibling;
    if (nx && nx.classList.contains('bkdetail')) nx.remove();
    tr.classList.toggle('on', cf.open.has(id));
    if (!cf.open.has(id)) return;
    if (id[0] === 'a') {
      const x = cf.res.rows.find((r) => r.id === id);
      tr.insertAdjacentHTML('afterend', detail(x, 7));
    } else {
      const u = (id[0] === 'u' ? cf.res.unrec : cf.res.kws).find((r) => r.id === id);
      tr.insertAdjacentHTML('afterend', moreDetail(u));
    }
    viewLoad(id);
  });
  $('#cfResult').addEventListener('change', (e) => {
    const d = e.target.dataset.d;
    if (d) {                                   // 진행표 날짜 — 고친 것만 담아 두고 잠시 뒤 다시 센다
      const k = e.target.closest('tr').dataset.k;
      (cf.edits[k] || (cf.edits[k] = {}))[d] = e.target.value;
      clearTimeout(cf.etimer);
      cf.etimer = setTimeout(run, 400);
      return;
    }
    const id = e.target.dataset.ok;
    if (id == null) return;
    (cf.marks[id] || (cf.marks[id] = {})).ok = e.target.checked;
    const tr = e.target.closest('tr');
    if (tr) tr.classList.toggle('done', e.target.checked);
    headSay();
    const und = box.querySelector('.cffil [data-f="undone"] small');
    if (und) und.textContent = fmt(cf.res.rows.filter((x) => !(cf.marks[x.id] || {}).ok).length);
  });
  $('#cfResult').addEventListener('input', (e) => {
    const id = e.target.dataset.memo;
    if (id == null) return;
    (cf.marks[id] || (cf.marks[id] = {})).memo = e.target.value;
  });
})();
