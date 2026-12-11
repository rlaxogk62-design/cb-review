/* ⑳ 자료 요청(PBC) 관리 화면 — 계산은 pbc.py (자료마다 상태 · 영역 · 담당자 상태판 · 독촉 메일 초안 · 작년 목록 이월). PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 고른 파일은 이 화면에서 읽어 /api/pbc/run 으로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * 처음 한 번만 파일을 보내고, 열 · 기준 · 받은 날을 바꿔 다시 셀 때는 메모리에 남은 파일 번호(id)만 보낸다.
 * 메일은 보내지 않는다 — 초안 글을 복사 단추로 클립보드에만 담는다. 화면에서 넣은 받은 날 · 메모는 이 화면의 변수에만 두고 조서 엑셀에 싣는다.
 * app.js의 $, esc, fmt, toast, api, saveFile을 쓴다.
 */
'use strict';
(function () {
  const box = $('#pbTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';

  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const ST = { late: '기한 넘음', soon: '기한 임박', part: '일부 받음', open: '받지 않음', todo: '요청 전', done: '받음', na: '해당 없음', unseen: '못 봄' };
  const TONE = { late: 'bad', soon: 'warn', part: '', open: '', todo: '', done: 'good', na: '', unseen: '' };
  const WTONE = { na: '', part: '', done: 'good', open: '', todo: '' };
  const FIL = [['all', '모두'], ['late', '기한 넘음'], ['soon', '기한 임박'], ['part', '일부 받음'], ['open', '받지 않음'], ['todo', '요청 전'],
    ['done', '받음'], ['na', '해당 없음'], ['unseen', '못 봄'], ['flag', '살펴볼 것 있음']];
  const STEP = 300;
  const cf = { book: null, id: '', send: true, res: null, map: null, sheet: '', marks: {}, open: new Set(), fil: 'all', area: null, owner: null,
    limit: STEP, running: false, again: false, timer: null, etimer: null, otimer: null, rulesTouched: false, rulesSig: '', edits: {} };

  const pill = (t, tone) => `<span class="bkpill ${tone || ''}">${esc(t)}</span>`;
  const cut = (s, n) => { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; };
  const size = (b) => (b < 1024 * 1024 ? `${fmt(Math.max(1, Math.round(b / 1024)))}KB` : `${(b / 1048576).toFixed(1)}MB`);
  const today = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
  const dash = '<span class="muted">—</span>';
  const HINT = '엑셀 · CSV — 번호 · 영역 · 요청 자료 · 회사 담당자 · 담당자 메일 · 요청일 · 기한 · 받은 날 · 상태 (이 탭의 조서 엑셀을 다시 넣어도 됨)';

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">자료 요청 · PBC</div>
    <h1>자료 요청(PBC) 관리 — 상태판 · 기한 넘은 자료 · 독촉 메일 초안</h1>
    <p>회사에 요청한 자료 목록을 넣으면 자료마다 <b>받았는지와 기한</b>을 보고, 영역 · 회사 담당자마다 어디까지 왔는지 보여 줍니다.
      기한이 지난 자료는 담당자마다 <b>독촉 메일 초안</b>으로 모읍니다 — 메일은 보내지 않습니다.
      작년 목록을 넣으면 기한을 옮겨 <b>올해 목록</b>을 만듭니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="jtfiles pbfiles">
      <div><label class="ctpick"><input type="file" id="pbBook" accept=".xlsx,.xlsm,.csv,.txt,.tsv"><span>요청 목록</span></label>
        <span id="pbBookName" class="muted">${HINT}</span>
        <button class="ghost hidden" data-clr="book">빼기</button></div>
    </div>
    <div class="bkform pbopts">
      <label>오늘 <small class="muted">지난 날을 셀 날</small><input type="date" id="pbToday" value="${today()}"></label>
      <label>기한 임박 <small class="muted">기한까지 일</small><input id="pbSoon" value="3" autocomplete="off" inputmode="numeric"></label>
      <label class="vccheck"><input type="checkbox" id="pbSoonIn"> 독촉 초안에 기한 임박도 넣기</label>
    </div>
    <details class="pbmore"><summary>작년 목록 이월 <small class="muted">넣은 목록을 작년 것으로 보고 올해 목록을 만듭니다</small></summary>
      <div class="bkform pbopts">
        <label class="vccheck"><input type="checkbox" id="pbRoll"> 넣은 목록을 작년 목록으로 보고 이월</label>
        <label>기한 옮김 <small class="muted">개월</small><input id="pbMonths" value="12" autocomplete="off" inputmode="numeric"></label>
      </div>
    </details>
    <details class="pbmore"><summary>독촉 메일에 적을 것 <small class="muted">비우면 그 말을 빼고 씁니다</small></summary>
      <div class="bkform pbopts">
        <label>회사명<input id="pbCo" autocomplete="off"></label>
        <label>보고기간말<input type="date" id="pbPeriod"></label>
        <label>감사인<input id="pbAud" autocomplete="off"></label>
        <label>보내는 사람<input id="pbWho" autocomplete="off"></label>
        <label>연락처<input id="pbTel" autocomplete="off"></label>
        <label>회신 요청일<input type="date" id="pbReply"></label>
      </div>
    </details>
    <div class="scbar"><button id="pbGo" class="primary alt">상태 보기</button><button id="pbXlsx" disabled>조서 엑셀</button><span id="pbProg" class="muted"></span></div>
    <div class="note">넣은 파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다 — PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다.
      이 화면은 메일을 보내지 않습니다 — 독촉 초안을 복사해 직접 보내세요. 받은 날을 화면에서 넣으면 바로 다시 셉니다.
      새로 고치면 넣은 받은 날 · 메모가 사라지니 조서 엑셀을 받아 두세요(다시 넣으면 이어집니다).</div>
  </div>
  <details id="pbRules" class="card lsrules" open>
    <summary><span class="kicker">기준</span><span>무엇을 어떻게 보나 — 보는 것 7가지 · 상태 · 상태 글 낱말 · 근거 조항</span><span id="pbRulesWhen" class="lsrules-when"></span></summary>
    <div id="pbRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>
  <div id="pbMapBox" class="card hidden"></div>
  <div id="pbResult" class="hidden"></div>`;

  /* ---------------------------------------------------------------- 기준표 (pbc.criteria — 계산이 쓰는 같은 글) */
  function rulesDraw(o) {
    const sig = JSON.stringify(o);
    if (sig === cf.rulesSig) return;
    cf.rulesSig = sig;
    $('#pbRulesWhen').textContent = `원문 대조 ${o.checked}`;
    const checks = o.checks.map((x) => `<tr><td><b>${esc(x.name)}</b></td><td data-h="어떻게">${esc(x.how)}</td><td data-h="알리는 것">${esc(x.diff)}</td></tr>`).join('');
    const verdicts = o.verdicts.map((x) => `<tr><td>${pill(x.name, TONE[x.k])}</td><td data-h="뜻">${esc(x.say)}</td></tr>`).join('');
    const words = o.words.map((x) => `<tr><td>${pill(x.name, WTONE[x.k])}</td><td data-h="낱말">${esc(x.ws)}</td></tr>`).join('');
    const roles = o.roles.map((r) => `<li><b>${esc(r.role)}</b>${r.need ? ' <small>(꼭)</small>' : ''} — ${esc(r.ex)}</li>`).join('');
    $('#pbRulesBody').innerHTML = `
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>보는 것</th><th>어떻게</th><th>알리는 것</th></tr>${checks}</table></div>
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>상태</th><th>뜻</th></tr>${verdicts}</table></div>
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>상태 글 → 받았는지</th><th>낱말</th></tr>${words}</table></div>
      <ul class="vcwhy">${o.why.map((x) => `<li><b>${esc(x.p)}</b> — ${esc(x.say)}</li>`).join('')}</ul>
      <details><summary>요청 목록에서 읽는 열</summary><ul>${roles}</ul></details>
      <details><summary>고칠 수 있는 기준</summary><ul>${o.opts.map((x) => `<li><b>${esc(x.name)}</b> — ${esc(x.say)}</li>`).join('')}</ul></details>
      <details><summary>읽는 법</summary><ul>${o.read.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <details><summary>이 화면이 하지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>
      <p class="lsrules-say"><small class="muted">근거: ${esc(o.src)}</small></p>`;
  }
  $('#pbRules > summary').addEventListener('click', () => { cf.rulesTouched = true; });
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).pbc;     // 웹: 빌드 때 넣어 둔 표를 먼저 그린다
  if (pre) rulesDraw(pre);
  api('/api/pbc/rules').then(rulesDraw).catch(() => {
    if (!pre) $('#pbRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------------------------------------------------------------- 넣기 */
  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  function reset() {
    Object.assign(cf, { id: '', send: true, res: null, marks: {}, open: new Set(), fil: 'all', area: null, owner: null, limit: STEP, edits: {} });
    $('#pbXlsx').disabled = true;
    $('#pbResult').classList.add('hidden');
    $('#pbMapBox').classList.add('hidden');
    $('#pbProg').textContent = '';
  }
  function fileSay() {
    const b = cf.book, bn = $('#pbBookName');
    bn.textContent = b ? `${b.name} · ${size(b.size)}` : HINT;
    bn.classList.toggle('picked', !!b);
    box.querySelector('[data-clr="book"]').classList.toggle('hidden', !b);
  }
  $('#pbBook').addEventListener('change', (e) => {
    const f = e.target.files[0];
    e.target.value = '';
    if (!f) return;
    cf.book = f; cf.map = null; cf.sheet = '';
    fileSay(); reset();
  });
  box.querySelector('[data-clr="book"]').addEventListener('click', () => { cf.book = null; cf.map = null; cf.sheet = ''; fileSay(); reset(); });
  $('#pbGo').addEventListener('click', () => run());
  $('#pbXlsx').addEventListener('click', xlsx);
  // 기준 · 메일에 적을 것을 바꾸면 결과가 있을 때만 잠시 뒤 다시 센다 (파일은 다시 보내지 않음)
  box.querySelectorAll('.pbopts input').forEach((el) => el.addEventListener('change', () => {
    if (!cf.res) return;
    clearTimeout(cf.otimer);
    cf.otimer = setTimeout(run, 300);
  }));
  $('#pbRoll').addEventListener('change', () => {          // 이월을 켜거나 끄면 목록의 뜻이 바뀌므로 화면에서 넣은 받은 날을 비운다 (메모는 남김)
    if (!Object.keys(cf.edits).length) return;
    cf.edits = {};
    toast('이월을 바꿔 화면에서 넣은 받은 날을 비웠습니다 — 메모는 남습니다.', false, 5000);
  });
  const opts = () => ({ today: $('#pbToday').value, soon: $('#pbSoon').value.trim(), soon_in: $('#pbSoonIn').checked,
    roll: $('#pbRoll').checked, months: $('#pbMonths').value.trim() });
  const draftOpts = () => ({ co: $('#pbCo').value, period: $('#pbPeriod').value, aud: $('#pbAud').value, who: $('#pbWho').value,
    tel: $('#pbTel').value, reply: $('#pbReply').value });
  function tick(t0, say) {
    clearInterval(cf.timer);
    const f = () => { $('#pbProg').textContent = `${say} ${Math.round((Date.now() - t0) / 1000)}초`; };
    f();
    cf.timer = setInterval(f, 1000);
  }
  async function run() {
    if (cf.running) { cf.again = true; return; }
    if (!cf.book) { toast('요청 목록 파일을 넣어 주세요.', true); return; }
    cf.running = true; $('#pbGo').disabled = true;
    try {
      const body = { opts: opts(), draft: draftOpts(), map: cf.map, sheet: cf.sheet, edits: cf.edits };
      const fresh = !(cf.id && !cf.send);
      if (!fresh) body.id = cf.id;
      else { tick(Date.now(), '파일을 읽는 중…'); body.files = { book: { name: cf.book.name, b64: await readB64(cf.book) } }; }
      tick(Date.now(), '세는 중…');
      let r;
      try {
        r = await post('/api/pbc/run', body);
      } catch (e) {
        if (body.id && /메모리에 없습니다/.test(e.message)) {          // 대시보드를 다시 켰으면 파일을 한 번 더 보낸다
          delete body.id;
          body.files = { book: { name: cf.book.name, b64: await readB64(cf.book) } };
          r = await post('/api/pbc/run', body);
        } else throw e;
      }
      cf.id = r.id; cf.send = false;
      clearInterval(cf.timer);
      if (r.need && r.need.length) {
        cf.res = null;
        $('#pbProg').textContent = '';
        $('#pbXlsx').disabled = true;
        $('#pbResult').classList.add('hidden');
        if (!cf.rulesTouched) $('#pbRules').open = false;
        mapDraw(r.book, r.need);
        $('#pbMapBox').scrollIntoView({ behavior: 'smooth', block: 'start' });
        return;
      }
      const first = !cf.res;
      cf.res = r;
      $('#pbProg').textContent = `${r.made} · ${r.sec}초`;
      if (!cf.rulesTouched) $('#pbRules').open = false;
      $('#pbXlsx').disabled = false;
      mapDraw(r.book, null);
      draw(first);
    } catch (e) {
      clearInterval(cf.timer);
      $('#pbProg').textContent = '';
      toast(e.message, true, 9000);
    } finally {
      cf.running = false; $('#pbGo').disabled = false;
      if (cf.again) { cf.again = false; run(); }
    }
  }
  async function xlsx() {
    if (!cf.res || !cf.res.rid || cf.running) return;
    const b = $('#pbXlsx'), keep = $('#pbProg').textContent;
    b.disabled = true;
    tick(Date.now(), '조서 엑셀을 만드는 중…');
    try {
      const r = await post('/api/pbc/xlsx', { id: cf.res.rid, marks: cf.marks });
      await saveFile(r, '자료요청.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { clearInterval(cf.timer); $('#pbProg').textContent = keep; b.disabled = false; }
  }

  /* ---------------------------------------------------------------- 열 맞추기 (요청 목록) */
  function mapDraw(S, need) {
    const el = $('#pbMapBox');
    el.classList.remove('hidden');
    const cur = S.map || {};
    const sels = S.roles.map(([k, nm]) => `<label>${esc(nm)}${k === 'item' ? ' <small class="muted">(꼭)</small>' : ''}<select data-role="${k}"><option value="">(없음)</option>${S.cols.map((c) =>
      `<option value="${c.j}"${cur[k] === c.j ? ' selected' : ''}>${esc(cut(c.head, 18))}${c.ex.length ? ` — ${esc(cut(c.ex.join(' · '), 26))}` : ''}</option>`).join('')}</select></label>`).join('');
    el.innerHTML = `<details class="lsrules jtmap"${need ? ' open' : ''}><summary><span class="kicker">열</span><span>열 맞추기 — ${esc(cut(S.name, 40))}</span>
        <span class="lsrules-when">${need ? '' : '알아본 열이 틀리면 고쳐서 다시 셈'}</span></summary>
      <div class="jtsrchead">${S.sheet ? `시트 ${esc(S.sheet)} · ` : ''}제목 ${S.head_row}째 줄${need ? '' : ` · ${fmt(S.n)}줄`}</div>
      ${need ? `<div class="alert warn">${esc(need.join(' · '))} 열을 찾지 못했습니다 — 아래에서 골라 주세요.</div>` : ''}
      ${S.sheets && S.sheets.length > 1 ? `<div class="bkform"><label>시트<select data-sheet="1">${S.sheets.map((x) => `<option${x === S.sheet ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label></div>` : ''}
      <div class="jtmapgrid">${sels}</div>
      <div class="scbar"><button class="primary alt" id="pbReMap">이 열로 다시 셈</button>
        <span class="muted">꼭: 요청 자료 — 기한 · 받은 날 · 상태 열이 있어야 기한 넘음과 받았는지를 셉니다</span></div>
    </details>`;
  }
  $('#pbMapBox').addEventListener('change', (e) => {
    if (!e.target.dataset.sheet) return;
    cf.sheet = e.target.value; cf.map = null;
    run();
  });
  $('#pbMapBox').addEventListener('click', (e) => {
    if (e.target.id !== 'pbReMap') return;
    const m = {};
    $('#pbMapBox').querySelectorAll('[data-role]').forEach((s) => { if (s.value !== '') m[s.dataset.role] = +s.value; });
    cf.map = m;
    run();
  });

  /* ---------------------------------------------------------------- 결과 */
  function draw(first) {
    const R = cf.res, el = $('#pbResult');
    el.classList.remove('hidden');
    const K = R.book;
    const say = R.say.length ? `<div class="alert warn"><ul>${R.say.slice(0, 30).map((s) => `<li>${esc(s)}</li>`).join('')}${R.say.length > 30 ? `<li>그 밖에 ${fmt(R.say.length - 30)}개 — 조서 엑셀 '요약'에</li>` : ''}</ul></div>` : '';
    const sum = Object.entries(ST).filter(([k]) => R.count[k]).map(([k, nm]) => `<span>${pill(nm, TONE[k])} ${fmt(R.count[k])}건</span>`).join('');
    if (cf.area != null && !R.areas.some((b) => b.k === cf.area)) cf.area = null;
    if (cf.owner != null && !R.owners.some((b) => b.k === cf.owner)) cf.owner = null;
    el.innerHTML = `<div class="card">
      <div class="cardhead"><span class="kicker">결과</span> 자료 요청 ${R.rolled ? '— 작년 목록 이월' : ''} <span class="muted" id="pbHeadSay">${esc(R.made)}</span></div>
      <div class="ftdocs pbdocs"><div><b>요청 목록</b> ${esc(K.name)}<small>${fmt(K.n)}줄 · 영역 ${fmt(R.areas.length)}곳 · 회사 담당자 ${fmt(R.owners.length)}명${K.sheet ? ` · 시트 ${esc(K.sheet)}` : ''} · 제목 ${K.head_row}째 줄${K.total ? ` · 합계 줄 ${fmt(K.total)}개 뺌` : ''}${R.rolled ? ` · 기한 ${fmt(R.opts.months)}개월 옮김` : ''}</small></div></div>
      ${say}
    </div>
    <div class="card"><div class="cardhead"><span class="kicker">상태판</span> 자료 ${fmt(R.items.length)}건 <span class="muted">오늘 ${esc(R.opts.today)} · 기한 임박 ${fmt(R.opts.soon)}일 · 줄을 누르면 아래 목록을 그 영역 · 담당자로 거릅니다</span></div>
      <div class="pbsum">${sum}</div>
      <h3 class="cfh3">영역별 <small class="muted">${fmt(R.areas.length)}곳</small></h3>
      ${boardHtml(R.areas, 'area')}
      <h3 class="cfh3">회사 담당자별 <small class="muted">기한 넘음이 많은 순서</small></h3>
      ${boardHtml(R.owners, 'owner')}
    </div>
    <div class="card"><div class="cardhead"><span class="kicker">자료</span> 자료 목록 <span class="muted">받은 날을 넣으면 바로 다시 셉니다 · 줄을 누르면 자세히</span></div><div id="pbList"></div></div>
    <div class="card"><div class="cardhead"><span class="kicker">독촉</span> 독촉 메일 초안 <span class="muted">보내지 않습니다 — 복사해서 직접 보내세요</span></div><div id="pbMails"></div></div>`;
    listDraw();
    mailsDraw();
    if (first) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  function boardHtml(rows, key) {
    if (!rows.length) return '<p class="muted">없음</p>';
    const tr = (b) => {
      const c = b.cnt, rest = c.open + c.part + c.todo;
      const on = (key === 'area' ? cf.area : cf.owner) === b.k;
      return `<tr class="pbbrow${on ? ' on' : ''}" data-${key}="${esc(b.k)}">
        <td class="l pbname"><b>${esc(b.name)}</b>${key === 'owner' && b.mail ? `<small>${esc(b.mail)}</small>` : ''}</td>
        <td class="pbn" data-h="전체">${fmt(b.n)}</td>
        <td class="l pbend" data-h="끝남 (받음 · 해당 없음)"><span class="pbbar" aria-hidden="true"><i style="width:${Math.min(100, b.pct)}%"></i></span><small>${fmt(b.end)}건 · ${b.pct}%</small></td>
        <td class="pbn" data-h="기한 넘음">${c.late ? pill(fmt(c.late), 'bad') : dash}</td>
        <td class="pbn" data-h="기한 임박">${c.soon ? pill(fmt(c.soon), 'warn') : dash}</td>
        <td class="pbn" data-h="그 밖에 받지 않음">${rest ? fmt(rest) : dash}</td>
        <td class="pbn" data-h="못 봄">${c.unseen ? fmt(c.unseen) : dash}</td>
        <td class="pbn" data-h="가장 오래 넘음">${b.maxlate ? `${fmt(b.maxlate)}일` : dash}</td></tr>`;
    };
    return `<div class="scroll pbboardwrap"><table class="bktable pbboard"><tr><th class="l">${key === 'area' ? '영역' : '회사 담당자'}</th><th>전체</th><th class="l">끝남</th>
      <th>기한 넘음</th><th>기한 임박</th><th>그 밖에 받지 않음</th><th>못 봄</th><th>가장 오래 넘음</th></tr>${rows.map(tr).join('')}</table></div>`;
  }
  function shown(x) {
    if (cf.area != null && x.area !== cf.area) return false;
    if (cf.owner != null && x.owner !== cf.owner) return false;
    if (cf.fil === 'all') return true;
    if (cf.fil === 'flag') return x.flags.length > 0;
    return x.st === cf.fil;
  }
  function listDraw() {
    const R = cf.res;
    const base = R.items.filter((x) => (cf.area == null || x.area === cf.area) && (cf.owner == null || x.owner === cf.owner));
    const cnt = (k) => (k === 'all' ? base.length : k === 'flag' ? base.filter((x) => x.flags.length).length : base.filter((x) => x.st === k).length);
    const rows = R.items.filter(shown);
    const sel = (key, list, cur, nm) => `<label>${nm}<select data-pick="${key}"><option value="">(모두)</option>${list.map((b) =>
      `<option value="k:${esc(b.k)}"${cur === b.k ? ' selected' : ''}>${esc(cut(b.name, 24))} · ${fmt(b.n)}</option>`).join('')}</select></label>`;     // 빈 영역 · 담당자도 고를 수 있게 값 앞에 k:
    const body = rows.length
      ? `<div class="scroll pblistwrap"><table class="bktable pblist"><tr><th class="l">상태</th><th class="l">요청 자료</th><th class="l">회사 담당자</th><th class="l">요청일 → 기한</th><th>받은 날</th><th class="l">까닭 · 살펴볼 것</th></tr>
        ${rows.slice(0, cf.limit).map(rowHtml).join('')}</table></div>
        ${rows.length > cf.limit ? `<div class="scbar"><button class="ghost" id="pbMoreRows">${fmt(Math.min(STEP, rows.length - cf.limit))}줄 더 보기</button><span class="muted">${fmt(cf.limit)} / ${fmt(rows.length)}줄</span></div>` : ''}`
      : '<p class="muted">이 거름에 맞는 자료가 없습니다.</p>';
    $('#pbList').innerHTML = `<div class="bkform pbpick">${sel('area', R.areas, cf.area, '영역')}${sel('owner', R.owners, cf.owner, '회사 담당자')}</div>
      <div class="chips vcfil pbfil">${FIL.map(([k, nm]) => `<button class="chip${cf.fil === k ? ' on' : ''}" data-f="${k}">${esc(nm)}<small>${fmt(cnt(k))}</small></button>`).join('')}</div>${body}`;
  }
  function rowHtml(x) {
    const open = cf.open.has(x.id);
    return `<tr class="bkrow pbrow${open ? ' on' : ''}${x.edited ? ' edited' : ''}" data-id="${esc(x.id)}">
      <td class="l pbst">${pill(ST[x.st], TONE[x.st])}${x.late ? `<small>${fmt(x.late)}일 지남</small>` : ''}</td>
      <td class="l pbitem"><b>${x.no ? `${esc(x.no)}. ` : ''}${esc(x.item)}</b>${x.area ? `<small>${esc(x.area)}</small>` : ''}</td>
      <td class="l pbwho" data-h="회사 담당자">${x.owner ? esc(x.owner) : dash}</td>
      <td class="l pbdue" data-h="요청일 → 기한">${x.req ? esc(x.req) : (x.bad && x.bad.req ? `<span class="warn">'${esc(cut(x.bad.req, 14))}'</span>` : dash)} → <b>${x.due ? esc(x.due)
        : (x.bad && x.bad.due ? `<span class="warn">'${esc(cut(x.bad.due, 14))}' 읽지 못함</span>` : '기한 없음')}</b></td>
      <td class="pbrecv" data-h="받은 날"><input type="date" data-recv="${esc(x.id)}" value="${esc(x.recv)}" aria-label="${esc(x.item)} 받은 날">
        <button class="ghost pbtoday" data-today="${esc(x.id)}">오늘</button></td>
      <td class="l pblook" data-h="까닭 · 살펴볼 것">${esc(x.say)}${x.flags.length ? `<small>${esc(x.flags.join(' · '))}</small>` : ''}</td></tr>
      ${open ? detail(x) : ''}`;
  }
  function detail(x) {
    const f = [['상태 글', x.status], ['메모', x.note], ['감사인 담당', x.aud], ['담당자 메일', x.mail], ['작년 상태', x.pst], ['작년 메모', x.pnote],
      ['목록 줄', `${x.ln}째 줄`]].filter(([, v]) => v);
    return `<tr class="bkdetail"><td colspan="6"><div class="ftdet pbdet">
      <dl class="pbfields">${f.map(([k, v]) => `<div><dt>${esc(k)}</dt><dd>${esc(v)}</dd></div>`).join('')}</dl>
      ${x.edited ? '<p class="muted">받은 날을 이 화면에서 고쳤습니다 — 조서 엑셀 \'요청 목록\'에 그 날짜로 적습니다.</p>' : ''}
      <label class="ftmemo">메모 (조서 엑셀에 들어감)<input data-memo="${esc(x.id)}" value="${esc((cf.marks[x.id] || {}).memo || '')}" placeholder="회사 답변 · 다시 요청한 날 · 대신 받은 자료" autocomplete="off"></label>
    </div></td></tr>`;
  }
  function mailsDraw() {
    const R = cf.res, el = $('#pbMails');
    if (!R.mails.length) {
      el.innerHTML = `<p class="muted">${R.rolled ? '이월한 목록은 아직 요청 전이라 독촉 초안이 없습니다.' : '요청한 자료 가운데 기한이 지난 것이 없어 독촉 초안이 없습니다.'}</p>`;
      return;
    }
    el.innerHTML = R.mails.map((m, i) => `<div class="pbmail">
      <div class="pbmailhead"><b>${esc(m.name)}</b>${m.mail ? ` <span class="muted">${esc(m.mail)}</span>` : ' <span class="muted">메일 주소 없음</span>'}
        <span class="pbmailn">${m.late ? pill(`기한 넘음 ${fmt(m.late)}`, 'bad') : ''}${m.soon ? ` ${pill(`기한 임박 ${fmt(m.soon)}`, 'warn')}` : ''}</span></div>
      <div class="pbsubj"><small class="muted">제목</small> ${esc(m.subject)}</div>
      <textarea class="pbbody" readonly rows="${Math.min(22, m.body.split('\n').length + 1)}" aria-label="${esc(m.name)} 독촉 메일 본문">${esc(m.body)}</textarea>
      <div class="scbar"><button class="ghost" data-copy="s${i}">제목 복사</button><button class="ghost" data-copy="b${i}">본문 복사</button>
        ${m.mail ? `<button class="ghost" data-copy="m${i}">메일 주소 복사</button>` : ''}</div>
    </div>`).join('');
  }
  async function copy(text, area) {               // 브라우저가 클립보드를 막으면 본문 글을 골라 두어 Ctrl+C만 누르게 한다
    try {
      await navigator.clipboard.writeText(text);
      toast('복사했습니다 — 메일 프로그램에 붙여 넣으세요.');
      return;
    } catch (e) { /* 아래 길로 */ }
    const t = document.createElement('textarea');
    t.value = text;
    t.style.position = 'fixed'; t.style.opacity = '0';
    document.body.appendChild(t);
    t.select();
    let done = false;
    try { done = document.execCommand('copy'); } catch (e2) { done = false; }
    t.remove();
    if (done) toast('복사했습니다 — 메일 프로그램에 붙여 넣으세요.');
    else if (area) { area.focus(); area.select(); toast('브라우저가 복사를 막아 본문을 골라 두었습니다 — Ctrl+C로 복사하세요.', true, 6000); }
    else toast('브라우저가 복사를 막았습니다 — 글을 골라 직접 복사하세요.', true, 6000);
  }

  function setRecv(id, v) {                     // 받은 날 — 고친 것만 담아 두고 잠시 뒤 다시 센다
    cf.edits[id] = { recv: v };
    clearTimeout(cf.etimer);
    cf.etimer = setTimeout(run, 400);
  }
  $('#pbResult').addEventListener('click', (e) => {
    const cp = e.target.closest('[data-copy]');
    if (cp) {
      const k = cp.dataset.copy, m = cf.res.mails[+k.slice(1)];
      if (m) copy(k[0] === 's' ? m.subject : k[0] === 'b' ? m.body : m.mail, k[0] === 'b' ? cp.closest('.pbmail').querySelector('textarea.pbbody') : null);
      return;
    }
    const fb = e.target.closest('.pbfil .chip');
    if (fb) { cf.fil = fb.dataset.f; cf.limit = STEP; listDraw(); return; }
    if (e.target.id === 'pbMoreRows') { cf.limit += STEP; listDraw(); return; }
    const td = e.target.closest('[data-today]');
    if (td) {
      const inp = td.parentElement.querySelector('input[data-recv]');
      if (inp) inp.value = cf.res.opts.today;
      setRecv(td.dataset.today, cf.res.opts.today);
      return;
    }
    const br = e.target.closest('tr.pbbrow');
    if (br) {
      if (br.dataset.area != null) cf.area = cf.area === br.dataset.area ? null : br.dataset.area;
      else cf.owner = cf.owner === br.dataset.owner ? null : br.dataset.owner;
      cf.limit = STEP;
      $('#pbResult').querySelectorAll('tr.pbbrow').forEach((t) => t.classList.toggle('on', (t.dataset.area != null ? cf.area === t.dataset.area : cf.owner === t.dataset.owner)));
      listDraw();
      $('#pbList').scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    if (e.target.closest('.ftmemo, a, button, input, select, textarea, .bkdetail')) return;
    const tr = e.target.closest('tr.pbrow');
    if (!tr) return;
    const id = tr.dataset.id;
    if (cf.open.has(id)) cf.open.delete(id); else cf.open.add(id);
    const nx = tr.nextElementSibling;
    if (nx && nx.classList.contains('bkdetail')) nx.remove();
    tr.classList.toggle('on', cf.open.has(id));
    if (cf.open.has(id)) tr.insertAdjacentHTML('afterend', detail(cf.res.items.find((x) => x.id === id)));
  });
  $('#pbResult').addEventListener('change', (e) => {
    const id = e.target.dataset.recv;
    if (id != null) { setRecv(id, e.target.value); return; }
    const pk = e.target.dataset.pick;
    if (pk) {
      cf[pk] = e.target.value === '' ? null : e.target.value.slice(2);
      cf.limit = STEP;
      $('#pbResult').querySelectorAll('tr.pbbrow').forEach((t) => t.classList.toggle('on', (t.dataset.area != null ? cf.area === t.dataset.area : cf.owner === t.dataset.owner)));
      listDraw();
    }
  });
  $('#pbResult').addEventListener('input', (e) => {
    const id = e.target.dataset.memo;
    if (id == null) return;
    (cf.marks[id] || (cf.marks[id] = {})).memo = e.target.value;
  });
})();
