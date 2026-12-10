/* ⑩ 표본감사(MUS) 화면 — 법인 MUS 엑셀(v6)의 수식·매크로를 옮긴 계산(mus.py)을 부른다. PC·웹 모두 (app.js의 musInit이 탭을 처음 열 때 붙인다).
 * 흐름: 모집단 넣기 → 금액 열 → 변수(PM·위험) → 표본(시드) → 확인금액 → 평가(UEL) → 입력 확인 → 조서 엑셀
 * 모집단 줄·금액·확인금액·추출 기록은 이 파일의 변수에만 둔다 — 저장하지 않고 /api/mus/… 만 부른다 (PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 — 밖으로 나가지 않음).
 * 잠금: 조서를 받은 뒤(또는 확인금액을 넣은 뒤) 표본이 바뀌는 변경은 바로 반영하지 않고 미리보기로 보여 준다 → [되돌리기]·[새로 뽑기].
 * app.js의 $, esc, fmt, toast, api, saveFile, ptHtmlGrid, ptTextGrid를 쓴다.
 */
'use strict';
(function () {
  const box = $('#musTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const css = document.createElement('link');
  css.rel = 'stylesheet'; css.href = window.CBR_WEB ? 'css/mus.css?v=' + ((window.CBR_CONFIG || {}).version || '') : '/static/mus.css';
  document.head.appendChild(css);

  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const VARS = ['ir', 'crs', 'sap', 'ofe', 'beta', 'ratio'];
  const KEYS = ['pm', ...VARS];
  const pc = (x, d = 4) => (x == null ? '' : (x * 100).toFixed(d) + '%');
  const pcShort = (x) => (x == null ? '' : +(x * 100).toFixed(4) + '%');
  const won = (v) => (v == null ? '' : fmt(v));
  /** 탭으로 나눈 글자 → 칸 격자. ⑧의 ptTextGrid와 달리 빈 줄을 남긴다 — 원본 행 번호가 붙여 넣은 범위의 줄 번호와 같아야 해서 */
  const textGrid = (t) => { const ls = String(t || '').replace(/\r/g, '').split('\n'); if (ls.length && ls[ls.length - 1] === '') ls.pop(); return ls.map((l) => l.split('\t')); };
  const now = () => { const d = new Date(), p = (n) => String(n).padStart(2, '0'); return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`; };
  const shown = (k, v) => (k === 'beta' || k === 'ratio' ? pcShort(v) : k === 'pm' ? `${won(v)}원` : String(v ?? ''));
  /** 금액 글자 → 숫자. 빈칸이면 undefined, 숫자로 못 읽으면 null. 쉼표·원·₩, (1,000)·△1,000은 음수 */
  function amt(s) {
    let t = String(s ?? '').trim().replace(/[,\s원₩]/g, '');
    if (!t) return undefined;
    let neg = false;
    if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1); }
    if (/^[△▲]/.test(t)) { neg = true; t = t.slice(1); }
    if (!/^[+-]?(\d+(\.\d*)?|\.\d+)$/.test(t)) return null;
    const v = Number(t);
    return neg ? -v : v;
  }

  let M = null;                       // 선택 목록·기본값·칸 이름 (POST /api/mus/meta — 엔진과 같은 곳에서)
  /* live = 화면 입력칸에 있는 값, cur = 지금 보이는 결과(mu.out)를 낸 값. 잠금 중에 바꾼 값은 live에만 있고, [되돌리기]는 cur로 돌린다 */
  const live = { pop: null, book: null, src: {}, col: null, colHow: '', rule: 'fixed', inp: { pm: null }, srcOf: { pm: null } };
  let cur = null;
  const mu = {
    seq: 0, rseq: 0, out: null, pending: null, key: null, seed: null, seedHow: '', typedSeed: null,
    account: '', ident: {}, audits: {}, auditText: {}, completed: false, confirmed: false, confirmedAt: null, confirmedDefs: 0, log: [], dl: null, dlSnap: null, fileB64: null, sig: '',
  };
  const snap = (x) => ({ ...x, src: { ...x.src }, inp: { ...x.inp }, srcOf: { ...x.srcOf } });
  const sameInputs = (a, b) => a && b && a.pop === b.pop && a.book === b.book && a.col === b.col && a.rule === b.rule && KEYS.every((k) => a.inp[k] === b.inp[k]);
  const hasAudits = () => Object.keys(mu.audits).length > 0;

  /* ------------------------------------------------------------ 틀 */
  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">감사 실행 · 표본</div>
    <h1>MUS 표본과 오류 상한(UEL)</h1>
    <p>모집단 명세를 붙여 넣거나 엑셀·CSV 파일을 넣으면 법인 MUS 엑셀(v6)과 같은 수식으로 <b>표본수·표본추출간격</b>을 정하고 건을 뽑습니다.
      뽑힌 건의 확인금액을 넣으면 <b>오류 상한(UEL)</b>을 TM과 견줘 결론을 내고, 엑셀과 같은 칸·수식의 조서를 만듭니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card" id="muIn">
    <div class="cardhead"><span class="kicker">1</span> 모집단</div>
    <textarea id="muPaste" rows="3" wrap="off" spellcheck="false" autocomplete="off"
      placeholder="엑셀에서 명세 범위를 제목 줄과 함께 복사해 여기에 붙여 넣으세요. 붙여 넣으면 바로 읽습니다."></textarea>
    <div class="ctbar" style="margin-top:10px">
      <label class="ctpick"><input id="muFile" type="file" accept=".xlsx,.xlsm,.csv,.xls,.xlsb"><span>파일 고르기</span></label>
      <span class="muted">엑셀(.xlsx)·CSV · 이 도구에서 받은 조서 엑셀을 넣으면 그 조서에서 이어서 합니다 · 파일을 이 칸에 끌어다 놓아도 됩니다</span>
    </div>
    <div id="muSheet" class="bkform hidden" style="margin-top:10px"><label>시트<select id="muSheetPick"></select></label></div>
    <div id="muSrc"></div>
    <div class="note">넣은 명세와 확인금액은 이 화면에만 있습니다 — 저장하지 않고 바깥을 부르지 않으며, 새로 고치면 사라집니다. 조서 엑셀을 받아 두면 그 파일로 이어서 할 수 있습니다.
      .xls·.xlsb는 엑셀에서 .xlsx로 저장하거나 범위를 복사해 붙여 넣어 주세요. 금액은 원 단위 정수만 받습니다.</div>
  </div>
  <div class="card hidden" id="muColCard">
    <div class="cardhead"><span class="kicker">2</span> 금액 열 <span id="muColHow" class="muted"></span></div>
    <div class="scroll"><table class="res mucol" id="muCol"></table></div>
    <div class="note">숫자가 자료 줄의 절반 이상인 열이 후보입니다. 제목에 금액·매출액·공급가액·잔액·amount가 있으면 먼저 고르고, 수량·단가·세액·코드·번호·날짜가 있으면 고르지 않습니다.
      자동으로 하나를 정하지 못하면 직접 골라 주세요. 빈 금액 칸은 0원으로 봅니다.</div>
  </div>
  <div class="card hidden" id="muVarCard">
    <div class="cardhead"><span class="kicker">3</span> 변수 <span class="muted">빨간 점 = 기본값을 아직 확인하지 않은 칸</span></div>
    <div class="mugrid" id="muVars"></div>
    <div id="muStop"></div>
    <table class="res mudesign" id="muDesign"></table>
    <div class="note">기본값은 표본수가 커지는 쪽(TM = PM × 0.7, 조정 β 5%)이고 기대오류 비율 20%는 계획 가정입니다 — 모두 바꿀 수 있고, [입력 확인] 때 한 번 더 묻습니다.
      표본수는 엑셀 매크로(PoissonSample)처럼 −ln(조정 β) ÷ 허용오류율에서 시작해 GAMMA.DIST(n × 허용오류율, 1 + 기대오류율 × n, 1) ≥ 1 − 조정 β가 될 때까지 1씩 늘립니다.</div>
  </div>
  <div class="card hidden" id="muSampleCard">
    <div class="cardhead"><span class="kicker">4</span> 표본 <span id="muSeedHow" class="muted"></span></div>
    <div class="mustats" id="muStats"></div>
    <div class="bkform" style="margin-top:12px">
      <label>시드 <em class="mucell">MUS!C17</em><input id="muSeed" inputmode="numeric" autocomplete="off"></label>
      <span class="muted" id="muSeedNote" style="padding-bottom:9px"></span>
    </div>
    <div class="scroll" style="margin-top:12px"><table class="res mutab" id="muTable"></table></div>
    <div class="note">시드부터 간격마다 한 건씩, 누적 금액이 그 자리를 지나는 줄을 뽑습니다(엑셀 추출 시트와 같은 방식). 간격보다 큰 건은 반드시 뽑히고, 한 줄이 여러 번 걸려도 한 건입니다.
      시드는 직접 넣을 수 있습니다(엑셀 대조 때는 엑셀 C17 값). 확인금액 칸에 여러 줄을 붙여 넣으면 그 줄부터 아래로 채웁니다.</div>
  </div>
  <div class="card hidden" id="muEvalCard">
    <div class="cardhead"><span class="kicker">5</span> 평가 <span id="muEvalTag"></span></div>
    <div id="muEval"></div>
  </div>
  <div class="card hidden" id="muDoneCard">
    <div class="cardhead"><span class="kicker">6</span> 입력 확인 · 조서 <span id="muStatus" class="tag"></span></div>
    <div class="scbar">
      <button id="muConfirm" class="primary alt">입력 확인</button>
      <span id="muConfTag" class="muconf hidden" role="status"></span>
      <button id="muComplete">감사 완료</button>
      <button id="muXlsx">조서 엑셀 받기</button>
      <span id="muDoneMsg" class="muted"></span>
    </div>
    <div id="muAudLine" class="muaudl"></div>
    <div id="muAsk" class="muask hidden"></div>
    <div class="note">조서는 입력 확인을 한 뒤에 받을 수 있습니다. 상태는 확인금액이 하나도 없으면 <b>잠정</b>, 일부만 있으면 <b>입력 중</b>, 모두 넣고 [감사 완료]를 누르면 <b>최종</b>입니다.
      조서를 받은 뒤에는 표본이나 결론을 바꾸는 변경을 바로 반영하지 않고 무엇이 달라지는지 먼저 보여 줍니다. 받은 조서에 엑셀에서 확인금액을 적어 다시 넣으면 이어서 합니다.</div>
    <div class="mulogh">추출 기록</div>
    <div id="muConfLine" class="muconfl"></div>
    <div class="scroll"><table class="res mulog" id="muLog"></table></div>
    <details class="mufix"><summary>엑셀 원본과 다르게 계산한 곳</summary><div class="scroll"><table class="res" id="muFix"></table></div></details>
  </div>
  <div id="muPend" class="mupend hidden" role="status"></div>`;

  /* ------------------------------------------------------------ 모집단 넣기 */
  const paste = $('#muPaste', box);
  paste.addEventListener('paste', (e) => {
    const cd = e.clipboardData;
    if (!cd) return;
    e.preventDefault();
    const grid = ptHtmlGrid(cd.getData('text/html')) || textGrid(cd.getData('text/plain'));
    paste.value = '';
    if (!grid || !grid.length) return srcMsg('붙여 넣은 내용이 없습니다.', true);
    mu.fileB64 = null;
    readSrc({ rows: grid }, { kind: '붙여넣기', name: '붙여넣기' });
  });
  paste.addEventListener('keydown', (e) => { if (e.key === 'Enter' && paste.value.trim()) { e.preventDefault(); readSrc({ rows: textGrid(paste.value) }, { kind: '붙여넣기', name: '붙여넣기' }); paste.value = ''; } });
  $('#muFile', box).addEventListener('change', (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) readFile(f); });
  const card1 = $('#muIn', box);
  card1.addEventListener('dragover', (e) => { e.preventDefault(); card1.classList.add('mudrop'); });
  card1.addEventListener('dragleave', () => card1.classList.remove('mudrop'));
  card1.addEventListener('drop', (e) => { e.preventDefault(); card1.classList.remove('mudrop'); const f = e.dataTransfer.files[0]; if (f) readFile(f); });
  $('#muSheetPick', box).addEventListener('change', (e) => {
    if (!mu.fileB64) return;
    readSrc({ data_b64: mu.fileB64, ext: live.src.ext, sheet: e.target.value }, { ...live.src, sheet: e.target.value });
  });

  function readFile(f) {
    const ext = (f.name.split('.').pop() || '').toLowerCase();
    const fr = new FileReader();
    fr.onload = () => {
      mu.fileB64 = String(fr.result).split(',')[1] || '';
      readSrc({ data_b64: mu.fileB64, ext }, { kind: '파일', name: f.name, ext });
    };
    fr.onerror = () => srcMsg('파일을 읽지 못했습니다.', true);
    srcMsg('파일을 읽는 중…');
    fr.readAsDataURL(f);
  }
  function srcMsg(t, err) { $('#muSrc', box).innerHTML = t ? `<div class="${err ? 'mustop' : 'note'}">${esc(t)}</div>` : ''; }

  async function readSrc(body, src) {
    const my = ++mu.rseq;
    srcMsg('읽는 중…');
    let r;
    try { r = await post('/api/mus/read', body); } catch (e) { if (my === mu.rseq) srcMsg(e.message, true); return; }
    if (my !== mu.rseq) return;
    if (r.error) return srcMsg(r.error, true);
    if (r.kind === 'book') return startBook(r, src);
    live.pop = r; live.book = null;
    live.src = { ...src, sheet: r.sheet || src.sheet || '', sheets: r.sheets || null };
    live.col = r.pick;
    live.colHow = r.pick != null ? `자동 — ${r.pick_how}` : '';
    if (!cur) { mu.log = []; mu.confirmed = false; mu.confirmedAt = null; mu.confirmedDefs = 0; }
    renderSource(); renderCols(); renderVars();
    if (live.col == null) { show(); return; }
    calc(mu.log.length ? '모집단을 다시 넣음' : '처음 뽑음');
  }

  /** 받은 조서에서 이어서 — 표본·시드·기록은 조서의 다시 읽기용 값, 변수는 MUS 시트(엑셀에서 고쳤으면 고친 값), 확인금액은 표본 시트 */
  function startBook(r, src) {
    const rec = r.rec;
    live.book = r; live.pop = null;
    live.src = { ...src, sheet: '', sheets: null };
    live.col = rec.col.j; live.colHow = rec.col.how || '';
    live.rule = rec.rule || 'fixed';
    live.inp = {};
    KEYS.forEach((k) => { live.inp[k] = r.book_inp[k]; live.srcOf[k] = r.changed.includes(k) ? '조서' : (rec.sources || {})[k] || '조서'; });
    mu.account = r.book_inp.account || rec.account || '';
    mu.ident = { ...(r.ident || {}) };              // 표지의 회사·보고기간말·조서번호 (서명 칸은 다시 읽지 않는다)
    mu.audits = {}; mu.auditText = {};
    r.audits.forEach((a) => { mu.audits[a.i] = a.audit; mu.auditText[a.i] = fmt(a.audit, Number.isInteger(a.audit) ? 0 : 2); });
    mu.log = (rec.log || []).map((e) => ({ ...e }));
    mu.seed = rec.seed; mu.key = rec.key; mu.seedHow = rec.seed_how || '';
    mu.confirmed = true; mu.confirmedAt = null; mu.confirmedDefs = 0; mu.completed = rec.status === '최종'; mu.dl = null; mu.dlSnap = null; mu.pending = null; mu.sig = '';
    cur = null;
    renderSource(); renderCols(); renderVars();
    calc('');
  }

  function renderSource() {
    const el = $('#muSrc', box), p = live.pop, b = live.book;
    const sh = $('#muSheet', box);
    sh.classList.toggle('hidden', !(live.src.sheets && live.src.sheets.length > 1));
    if (live.src.sheets && live.src.sheets.length > 1) {
      $('#muSheetPick', box).innerHTML = live.src.sheets.map((n) => `<option${n === live.src.sheet ? ' selected' : ''}>${esc(n)}</option>`).join('');
    }
    if (b) {
      const rec = b.rec, ch = b.changed;
      el.innerHTML = `<div class="mubanner">받은 조서에서 이어서 합니다 — ${esc(live.src.name || '')} · 만든 시각 ${esc(rec.made)} · 그때 상태 ${esc(rec.status)} · 표본 ${fmt(rec.sel.length)}건 · 시드 ${fmt(rec.seed)}.
        표본은 조서에 적힌 그대로이고, 다시 뽑으려면 모집단을 넣어야 합니다.${b.audits_changed ? ` 엑셀에서 확인금액 ${fmt(b.audits_changed)}건이 바뀌었습니다.` : ''}
        ${ch.length ? `<br>엑셀 MUS 시트에서 바뀐 변수: ${ch.map((k) => `${esc(M.label[k])} ${esc(shown(k, rec.inp[k]))} → ${esc(shown(k, b.book_inp[k]))}`).join(' · ')}` : ''}</div>`;
      return;
    }
    if (!p) { el.innerHTML = ''; return; }
    const where = live.src.kind === '파일' ? `${esc(live.src.name)}${live.src.sheet ? ` · 시트 '${esc(live.src.sheet)}'` : ''}`
      : '붙여넣기 (원본 행 = 붙여 넣은 범위의 몇째 줄 — 엑셀 1행부터 복사하면 엑셀 행 번호와 같음)';
    el.innerHTML = `<div class="note">${where} · 제목 줄 ${p.header_row}행 · 자료 ${fmt(p.rows.length)}줄 · 열 ${fmt(p.header.length)}개${(p.notes || []).map((t) => ' · ' + esc(t)).join('')}</div>`;
  }

  /* ------------------------------------------------------------ 금액 열 */
  function renderCols() {
    const card = $('#muColCard', box), p = live.pop;
    card.classList.toggle('hidden', !p && !live.book);
    if (live.book) {
      const c = live.book.rec.col;
      $('#muColHow', box).textContent = '조서에 적힌 열';
      $('#muCol', box).innerHTML = `<tr><td class="txt">${esc(c.name)} (${esc(colLetter(c.j))}열) — ${esc(c.how || '')}</td></tr>`;
      return;
    }
    if (!p) return;
    const cand = p.cols.filter((c) => c.cand), other = p.cols.filter((c) => !c.cand);
    $('#muColHow', box).textContent = live.col == null ? `직접 골라 주세요 (${p.pick_how})` : live.colHow;
    $('#muCol', box).innerHTML = `<tr><th></th><th class="txt">열</th><th class="txt">제목</th><th>합계</th><th class="txt">칸</th><th class="txt">비고</th></tr>`
      + cand.map((c) => `<tr class="${c.j === live.col ? 'on' : ''}"><td><input type="radio" name="muColPick" value="${c.j}"${c.j === live.col ? ' checked' : ''} aria-label="${esc(c.name)} 열 고르기"></td>
        <td class="txt">${esc(c.letter)}</td><td class="txt">${esc(c.name)}</td><td>${fmt(c.sum)}</td>
        <td class="txt">숫자 ${fmt(c.count)}${c.blank ? ` · 빈칸 ${fmt(c.blank)}` : ''}${c.bad ? ` · <span class="warnc">못 읽음 ${fmt(c.bad)}</span>` : ''}${c.frac ? ` · <span class="warnc">소수 ${fmt(c.frac)}</span>` : ''}</td>
        <td class="txt">${c.why ? `고르지 않음: ${esc(c.why)}` : c.bonus ? '제목에 금액 낱말' : ''}</td></tr>`).join('')
      + (other.length ? `<tr><td></td><td class="txt muted" colspan="5">후보가 아닌 열: ${other.map((c) => esc(c.letter + ' ' + c.name)).join(', ')}</td></tr>` : '');
    if (!cand.length) $('#muCol', box).innerHTML += '<tr><td></td><td class="txt warnc" colspan="5">금액 열 후보가 없습니다 — 숫자가 든 열이 있는지, 제목 줄을 같이 넣었는지 확인해 주세요.</td></tr>';
  }
  $('#muCol', box).addEventListener('change', (e) => {
    if (e.target.name !== 'muColPick') return;
    live.col = Number(e.target.value);
    live.colHow = live.col === live.pop.pick ? `자동 — ${live.pop.pick_how}` : '직접 고름';
    renderCols();
    calc('금액 열 변경');
  });
  function colLetter(j) { let s = ''; j += 1; while (j) { const r = (j - 1) % 26; s = String.fromCharCode(65 + r) + s; j = Math.floor((j - 1) / 26); } return s; }

  /* ------------------------------------------------------------ 변수 */
  function buildVars() {
    const opt = (k, v) => `<option value="${esc(String(v))}">${esc(k === 'beta' || k === 'ratio' ? pcShort(v) : v)}</option>`;
    const cell = (k) => `<em class="mucell">${esc(M.cell[k])}</em>`;
    const hint = { company: '회사 이름', period_end: '예: 2026-12-31', wp_no: '예: F-3' };
    $('#muVars', box).innerHTML = `
      ${(M.ident || []).map(([k, n, ref]) => `<label><span class="mul">${esc(n)}<em class="mucell">${esc(ref)}</em></span>
        <input data-ident="${esc(k)}" autocomplete="off" placeholder="${esc(hint[k] || '')}"></label>`).join('')}
      <label><span class="mul">계정과목${cell('account')}</span><input id="muAccount" autocomplete="off" placeholder="예: 매출"></label>
      <label><span class="mul">${esc(M.label.pm)}${cell('pm')}</span><input id="muPm" inputmode="numeric" autocomplete="off" placeholder="원"></label>
      ${VARS.map((k) => `<label><span class="mul">${esc(M.label[k])}<i class="mudot hidden" data-dot="${k}" title="기본값 — 아직 확인하지 않음"></i>${cell(k)}</span>
        <select data-k="${k}">${M.choices[k].map((v) => opt(k, v)).join('')}</select></label>`).join('')}
      <label><span class="mul">계산 규칙</span><select id="muRule"><option value="fixed">고친 규칙 (기본)</option><option value="excel">엑셀 규칙 (엑셀과 대조할 때)</option></select></label>`;
    $('#muAccount', box).addEventListener('input', (e) => { mu.account = e.target.value; });
    box.querySelectorAll('#muVars input[data-ident]').forEach((el) => el.addEventListener('input', () => { mu.ident[el.dataset.ident] = el.value; }));
    const pm = $('#muPm', box);
    pm.addEventListener('input', () => {
      const v = amt(pm.value);
      live.inp.pm = v === undefined ? null : v;
      live.srcOf.pm = '직접 입력';
      later('PM 변경', 450);
    });
    pm.addEventListener('blur', () => { const v = amt(pm.value); if (typeof v === 'number') pm.value = fmt(v, Number.isInteger(v) ? 0 : 2); });
    box.querySelectorAll('#muVars select[data-k]').forEach((s) => s.addEventListener('change', () => {
      const k = s.dataset.k;
      live.inp[k] = k === 'beta' || k === 'ratio' ? Number(s.value) : s.value;
      live.srcOf[k] = '직접 입력';
      renderVars();
      calc(`${M.label[k]} 변경`);
    }));
    $('#muRule', box).addEventListener('change', (e) => { live.rule = e.target.value; calc('계산 규칙 변경'); });
    const seed = $('#muSeed', box);
    const seedGo = () => {
      const v = amt(seed.value);
      if (v === undefined || v === mu.seed) { seed.value = mu.seed ?? ''; return; }
      const top = mu.out && mu.out.ok ? mu.out.seed_top : null;
      if (v === null || !Number.isInteger(v) || v < 1 || (top && v > top)) {
        toast(`시드는 1 이상${top ? ` ${fmt(top)} 이하의` : ''} 정수로 넣어 주세요 (간격의 정수 부분까지).`, true, 5000);
        seed.value = mu.seed ?? '';
        return;
      }
      mu.typedSeed = v;
      calc('시드를 직접 넣음');
    };
    seed.addEventListener('change', seedGo);
    seed.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); seed.blur(); } });
  }
  function renderVars() {
    const card = $('#muVarCard', box);
    card.classList.toggle('hidden', !live.pop && !live.book);
    if (!$('#muPm', box)) return;
    const pm = $('#muPm', box);
    if (document.activeElement !== pm) pm.value = live.inp.pm == null ? '' : fmt(live.inp.pm, Number.isInteger(live.inp.pm) ? 0 : 2);
    if (document.activeElement !== $('#muAccount', box)) $('#muAccount', box).value = mu.account;
    box.querySelectorAll('#muVars input[data-ident]').forEach((el) => { if (document.activeElement !== el) el.value = mu.ident[el.dataset.ident] || ''; });
    VARS.forEach((k) => {
      const s = box.querySelector(`#muVars select[data-k="${k}"]`);
      s.value = String(live.inp[k]);
      box.querySelector(`[data-dot="${k}"]`).classList.toggle('hidden', live.srcOf[k] !== '기본값');
    });
    $('#muRule', box).value = live.rule;
    $('#muRule', box).disabled = !!live.book;
  }

  /* ------------------------------------------------------------ 계산 */
  let timer = 0;
  function later(reason, ms = 300) { clearTimeout(timer); timer = setTimeout(() => calc(reason), ms); }
  function body() {
    const inp = {};
    KEYS.forEach((k) => { inp[k] = live.inp[k]; });
    const audits = Object.entries(mu.audits).map(([i, a]) => ({ i: Number(i), audit: a }));
    if (live.book) return { resume: live.book.rec, inp, audits, completed: mu.completed };
    return { amounts: live.pop.amounts[String(live.col)], inp, rule: live.rule, keep: mu.key != null ? [mu.key, mu.seed] : null,
      seed: mu.typedSeed, audits, completed: mu.completed };
  }
  async function calc(reason) {
    clearTimeout(timer);
    if (!(live.book || (live.pop && live.col != null))) { show(); return; }
    const my = ++mu.seq;
    let o;
    try { o = await post('/api/mus/plan', body()); } catch (e) { if (my === mu.seq) toast(e.message, true, 6000); return; }
    if (my !== mu.seq) return;
    mu.typedSeed = null;
    const redraw = o.ok && mu.key != null && (o.key !== mu.key || o.seed !== mu.seed) && !live.book;
    const changed = cur && !sameInputs(live, cur);
    if (changed && ((mu.dl && !sameInputs(live, mu.dlSnap)) || (redraw && hasAudits()))) {
      mu.pending = { o, reason, redraw };
      show();                                  // 미리보기 동안 확인금액 칸·조서 버튼을 잠근다
      return;
    }
    commit(o, reason);
  }
  function commit(o, reason) {
    const fresh = o.ok && !live.book && (mu.key == null || o.key !== mu.key || o.seed !== mu.seed);
    const wipe = fresh && mu.key != null && hasAudits();
    if (wipe) { mu.audits = {}; mu.auditText = {}; mu.completed = false; }   // 다른 표본으로 확인금액을 옮기지 않는다
    if (fresh) {
      mu.seedHow = o.seed_how;
      mu.log.push({ no: mu.log.length + 1, at: now(), why: mu.log.length ? (reason || '다시 뽑음') : '처음 뽑음', phase: mu.confirmed ? '확인 뒤' : '확인 전',
        seed: o.seed, interval: o.interval, n: o.n, count: o.sample_count, sum: o.sample_sum });
    }
    if (o.ok) { mu.key = o.key; mu.seed = o.seed; }
    if (o.complete_blocked) {
      mu.completed = false;
      toast(`확인금액 ${fmt(o.audits_missing)}건이 비어 있어 감사 완료를 풀었습니다 — 4번 표본 표의 확인금액 칸을 채워 주세요.`, true, 6000);
    }
    mu.out = o;
    mu.pending = null;
    cur = snap(live);
    if (mu.dl && !sameInputs(live, mu.dlSnap)) { mu.dl = null; mu.dlSnap = null; toast('받은 조서와 달라졌습니다 — 조서를 다시 받아 주세요.', false, 5000); }
    show();
    if (wipe) calc('');                        // 지운 확인금액 없이 평가를 다시 (시드는 그대로 유지)
  }

  /* ------------------------------------------------------------ 미리보기 (잠금 중 바꾼 값) */
  function renderPending() {
    const el = $('#muPend', box), p = mu.pending;
    el.classList.toggle('hidden', !p);
    if (!p) { el.innerHTML = ''; return; }
    const a = mu.out || {}, b = p.o, lines = [];
    if (!b.ok) lines.push(`이 값이면 계산이 멈춥니다 — ${esc((b.stop || {}).msg || '')}`);
    else {
      if (a.tm !== b.tm) lines.push(`TM ${won(a.tm)} → ${won(b.tm)}원`);
      if (a.n !== b.n) lines.push(`표본수 ${fmt(a.n)} → ${fmt(b.n)}건 · 간격 ${fmt(a.interval, 2)} → ${fmt(b.interval, 2)}`);
      if (p.redraw) lines.push(`표본을 새로 뽑습니다 (시드 ${fmt(mu.seed)} → ${fmt(b.seed)}, 뽑힌 ${fmt(b.sample_count)}건)${hasAudits() ? ` — 넣은 확인금액 ${fmt(Object.keys(mu.audits).length)}건은 새 표본으로 옮기지 않고 지웁니다` : ''}`);
      else lines.push(`표본은 그대로입니다 — UEL ${won(Math.round(a.uel))} → ${won(Math.round(b.uel))}원, 결론 ${a.accept === b.accept ? '그대로' : b.accept ? '기각 → 수용' : '수용 → 기각'}`);
    }
    const why = mu.dl ? `조서를 받은 뒤(${esc(mu.dl.slice(11, 16))})라 바로 바꾸지 않았습니다.` : '확인금액을 넣은 표본이 바뀌는 변경이라 바로 바꾸지 않았습니다.';
    el.innerHTML = `<div><b>${why}</b><br>${lines.join('<br>')}</div>
      <div class="mupendb"><button id="muBack">되돌리기</button><button id="muGo" class="primary">${p.redraw ? '새로 뽑기' : '이대로 바꾸기'}</button></div>`;
    $('#muBack', box).onclick = revert;
    $('#muGo', box).onclick = () => { const q = mu.pending; if (q) commit(q.o, q.reason); };
  }
  function revert() {
    if (!cur) return;
    Object.assign(live, snap(cur));
    mu.pending = null;
    renderSource(); renderCols(); show();
  }

  /* ------------------------------------------------------------ 결과 그리기 */
  function show() {
    renderVars(); renderPending();
    const o = mu.out, ok = !!(o && o.ok);
    const ready = !!(live.book || (live.pop && live.col != null));
    $('#muStop', box).innerHTML = o && !o.ok && o.stop ? stopHtml(o) : '';
    renderDesign(ready ? o : null);
    $('#muSampleCard', box).classList.toggle('hidden', !ok || !ready);
    $('#muEvalCard', box).classList.toggle('hidden', !ok || !ready);
    $('#muDoneCard', box).classList.toggle('hidden', !ready || !o);
    if (ok && ready) { renderSample(o); renderEval(o); }
    if (ready && o) renderDone(o);
  }
  function stopHtml(o) {
    let extra = '';
    const p = o.pop || {}, pop = cur && cur.pop;
    if (pop && (p.bad || []).length) extra = ` 원본 행 ${p.bad.slice(0, 8).map((i) => pop.rowno[i]).join(', ')}${p.bad_count > 8 ? ' …' : ''}.`;
    if (pop && (p.frac || []).length) extra = ` 원본 행 ${p.frac.slice(0, 8).map((i) => pop.rowno[i]).join(', ')}${p.frac_count > 8 ? ' …' : ''}.`;
    const back = o.stop.field === 'inputs' && live.book ? ' <button id="muRec" class="mini">조서 기록 값으로 되돌리기</button>' : '';
    setTimeout(() => { const b = $('#muRec', box); if (b) b.onclick = () => { KEYS.forEach((k) => { live.inp[k] = live.book.rec.inp[k]; live.srcOf[k] = '조서'; }); calc(''); }; });
    return `<div class="mustop">계산을 멈췄습니다 — ${esc(o.stop.msg)}${esc(extra)}${back}</div>`;
  }
  /** 모집단 건수 풀이 — 넣은 줄 = 표본 대상 + 따로 둔 줄. 고친 규칙은 0원(빈 금액 칸 포함)·음수 줄을 표본 대상에서 따로 둔다.
   *  받은 조서에서 이어 할 때는 조서 기록의 따로 둔 줄 수만 있다(0원·음수를 나누지 않음) */
  function popParts(o) {
    const p = (o && o.pop) || {}, rec = cur && cur.book ? cur.book.rec : null;
    const ex = rec ? (((rec.ex || {}).count) || 0) : (p.ex_count || 0);
    const q = { used: p.count, ex, total: p.total || p.count + ex, zero: null, neg: null, blank: 0 };
    if (!rec && cur && cur.pop) {
      const xs = p.excluded || [];
      q.zero = xs.filter((x) => x.why === '0원').length;
      q.neg = xs.length - q.zero;
      q.blank = Math.min(q.zero, ((cur.pop.cols || []).find((c) => c.j === cur.col) || {}).blank || 0);
    }
    return q;
  }
  const popSplit = (q) => (q.zero == null ? `0원·음수 ${fmt(q.ex)}줄`
    : `0원 ${fmt(q.zero)}줄${q.blank ? `(금액 칸이 빈 ${fmt(q.blank)}줄 포함)` : ''}·음수 ${fmt(q.neg)}줄`);
  function renderDesign(o) {
    const t = $('#muDesign', box);
    if (!o || o.tm == null) { t.innerHTML = ''; return; }
    const p = o.pop || {}, q = popParts(o), fixed = (o.rule || live.rule) === 'fixed';
    // 건수(D10)는 엑셀처럼 넣은 줄 모두. 고친 규칙이 따로 둔 0원·음수 줄은 바로 아래 줄에서 풀어 준다 (PV·표본은 남은 줄로)
    const cntSub = fixed && q.ex ? `그중 표본 대상 ${fmt(q.used)}건 — ${popSplit(q)}은 고친 규칙으로 따로 두고 뽑지 않습니다.`
      + (q.zero ? ' 0원 줄은 원본 엑셀에서도 뽑히지 않는 줄입니다.' : '') : '';
    const rows = [
      ['모집단 금액 (PV)', won(p.pv) + '원', 'MUS!C10', ''],
      ['모집단 건수', fmt(q.total) + '건', 'MUS!D10', '넣은 줄 모두 (엑셀 D10과 같게)', cntSub],
      ['ADR', o.adr, 'MUS!K5', '고유위험수준·기타추가증거로 정함'],
      ['TM (허용오류)', won(o.tm) + '원', 'MUS!C11', `PM × ${o.tm_factor}`],
      ['허용오류율', pc(o.pt), 'MUS!D11', 'TM ÷ PV'],
      ['기대오류율', pc(o.pe), 'MUS!D12', `허용오류율 × ${pcShort(live.inp.ratio)}`],
      ['기대오류금액', won(Math.round(o.em)) + '원', 'MUS!C12', 'PV × 기대오류율'],
      ['조정 β', pc(o.adj_beta), 'MUS!E13', `β × ${o.e2} × (√2)^${o.f2}`],
      ['표본수', o.n != null ? fmt(o.n) + '건' : '', 'MUS!C15', o.n != null ? `검산: ${fmt(o.n)}건에서 1 − 조정 β 충족 ${o.n_ok ? '예' : '아니오'} · ${fmt(o.n - 1)}건에서 미달 ${o.n_below ? '예' : '아니오'}` : ''],
      ['표본추출간격', o.interval != null ? fmt(o.interval, 2) : '', 'MUS!C16', 'PV ÷ 표본수'],
    ];
    // '어떻게'는 넓은 창에서는 넷째 열, 좁은 창(760px 이하)에서는 그 열을 숨기고 항목 아래 작은 글씨로. 건수 풀이 줄은 창 폭과 상관없이 바로 아래 줄에
    t.innerHTML = '<tr><th class="txt">항목</th><th>값</th><th class="txt">엑셀 칸</th><th class="txt mxn">어떻게</th></tr>'
      + rows.map(([a, b, c, d, sub]) => `<tr${sub ? ' class="mupair"' : ''}><td class="txt">${a}${d ? `<div class="muhow">${esc(d)}</div>` : ''}</td><td>${esc(b)}</td><td class="txt muted">${c}</td><td class="txt muted mxn">${esc(d)}</td></tr>`
        + (sub ? `<tr class="musub"><td class="txt" colspan="3">${esc(sub)}</td><td class="mxn"></td></tr>` : '')).join('');
  }

  function rowText(i) {
    const j = cur.col;
    const cells = cur.book ? cur.book.sample_rows[i] : cur.pop.rows[i];
    return (cells || []).filter((t, k) => k !== j && String(t ?? '').trim() !== '').slice(0, 4).join(' · ');
  }
  const bookNo = new WeakMap();                      // 조서의 표본 [행, 금액, 원본 행] → 행 번호로 찾는 표
  function rowNo(i) {
    if (!cur.book) return cur.pop.rowno[i];
    if (!bookNo.has(cur.book)) bookNo.set(cur.book, new Map(cur.book.rec.sel.map((s) => [s[0], s[2]])));
    return bookNo.get(cur.book).get(i) ?? '';
  }
  function renderSample(o) {
    $('#muSeedHow', box).textContent = `시드 ${fmt(o.seed)} · ${mu.seedHow || o.seed_how}`;
    $('#muStats', box).innerHTML = [
      ['표본수', fmt(o.n) + '건'], ['간격', fmt(o.interval, 2)], ['뽑힌 건수', fmt(o.sample_count) + '건'],
      ['표본 합계', won(o.sample_sum) + '원'], ['모집단 금액 대비', pc(o.cov_amt, 1)], ['간격 이상(반드시 뽑힘)', fmt(o.big) + '건'],
    ].map(([a, b]) => `<span>${a} <b>${b}</b></span>`).join('');
    const seed = $('#muSeed', box);
    if (document.activeElement !== seed) seed.value = o.seed;
    seed.disabled = !!live.book;
    $('#muSeedNote', box).textContent = live.book ? '조서의 시드 — 다시 뽑으려면 모집단을 넣어 주세요.' : `1 ~ ${fmt(o.seed_top)} (간격의 정수 부분)`;
    const sig = `${o.key}|${o.seed}|${o.sample_count}|${cur.book ? 'b' : 'p'}`;
    if (sig !== mu.sig) {                      // 표본이 바뀔 때만 표를 다시 그린다 (확인금액을 넣는 동안 칸이 사라지지 않게)
      mu.sig = sig;
      $('#muTable', box).innerHTML = `<colgroup><col class="c1"><col class="c2"><col class="txt"><col class="c4"><col class="c5"><col class="c6"></colgroup>
        <tr><th>#</th><th>원본 행</th><th class="txt">내용</th><th>장부금액</th><th>확인금액</th><th>차이</th></tr>`
        + o.sel.map((x, k) => `<tr data-i="${x.i}"><td>${k + 1}</td><td>${esc(rowNo(x.i))}</td><td class="txt" title="${esc(rowText(x.i))}">${esc(rowText(x.i))}</td>
          <td>${won(x.amount)}${x.amount >= o.interval ? ' <span class="mubig">간격 이상</span>' : ''}</td>
          <td><input class="muaud" data-i="${x.i}" inputmode="decimal" autocomplete="off" aria-label="원본 행 ${esc(rowNo(x.i))} 확인금액" value="${esc(mu.auditText[x.i] ?? '')}"></td>
          <td class="mudiff"></td></tr>`).join('');
    }
    const lock = !!mu.pending, books = new Map(o.sel.map((x) => [x.i, x.amount]));
    box.querySelectorAll('#muTable input.muaud').forEach((inp) => {
      const i = Number(inp.dataset.i), v = mu.audits[i];
      inp.disabled = lock;
      inp.classList.toggle('bad', mu.auditText[i] != null && mu.auditText[i] !== '' && v === undefined);
      const book = books.get(i);
      inp.closest('tr').querySelector('.mudiff').textContent = v === undefined ? '' : (book - v === 0 ? '0' : won(book - v));
    });
  }
  function setAudit(i, text) {
    mu.auditText[i] = text;
    const v = amt(text);
    if (typeof v === 'number' && isFinite(v)) mu.audits[i] = v; else delete mu.audits[i];
  }
  $('#muTable', box).addEventListener('input', (e) => {
    if (!e.target.classList.contains('muaud')) return;
    setAudit(Number(e.target.dataset.i), e.target.value);
    if (mu.out && mu.out.ok) renderSample(mu.out);
    later('', 300);
  });
  $('#muTable', box).addEventListener('change', (e) => {          // 칸을 떠나면 숫자를 쉼표 붙여 다시 쓴다 (읽은 값은 그대로)
    const t = e.target, i = Number(t.dataset.i);
    if (!t.classList.contains('muaud') || typeof mu.audits[i] !== 'number') return;
    t.value = mu.auditText[i] = fmt(mu.audits[i], Number.isInteger(mu.audits[i]) ? 0 : 2);
  });
  $('#muTable', box).addEventListener('paste', (e) => {
    const t = e.target;
    if (!t.classList.contains('muaud')) return;
    const text = (e.clipboardData && e.clipboardData.getData('text/plain')) || '';
    const lines = text.replace(/\r/g, '').split('\n').filter((l, k, a) => k < a.length - 1 || l !== '').map((l) => l.split('\t')[0]);
    if (lines.length < 2) return;
    e.preventDefault();
    const all = [...box.querySelectorAll('#muTable input.muaud')];
    const from = all.indexOf(t);
    lines.forEach((l, k) => { const inp = all[from + k]; if (inp) { inp.value = l.trim(); setAudit(Number(inp.dataset.i), inp.value); } });
    if (from + lines.length > all.length) toast(`표본 줄보다 많아 ${fmt(from + lines.length - all.length)}줄은 넣지 않았습니다.`, true, 5000);
    if (mu.out && mu.out.ok) renderSample(mu.out);
    calc('');
  });

  function renderEval(o) {
    const ev = o.eval, tm = o.tm;
    const tag = $('#muEvalTag', box);
    tag.className = 'tag ' + (o.accept ? 'good' : 'bad');
    tag.textContent = o.accept ? '수용' : '기각';
    const kind = (r) => (r.kind === '오류율' ? pc(r.key, 2) : r.kind === '간격초과' ? '간격 이상 — 오류 그대로' : r.kind);
    let h = `<div class="muline">${o.status === '잠정' ? '확인금액을 넣기 전이라 오류 0건으로 본 평가입니다 (UEL = 기본 정밀도).' : `확인금액 ${fmt(o.audits_used)} / ${fmt(o.sample_count)}건을 넣었습니다.`}
      ${o.audits_dropped ? ` <span class="warnc">표본에 없거나 숫자가 아닌 확인금액 ${fmt(o.audits_dropped)}건은 뺐습니다.</span>` : ''}</div>
      <div class="scroll"><table class="res mueval"><tr><th>순위</th><th>원본 행</th><th>장부금액</th><th class="mxn">확인금액</th><th>오류</th><th class="txt">오류율</th><th class="mxn">RF 증분</th><th>상한 기여</th></tr>
      <tr><td>0</td><td colspan="5" class="txt">기본 정밀도 = RF(0) ${ev.rf[0].toFixed(7)} × 간격 <em class="mucell">MUS!I25</em></td><td class="mxn"></td><td>${won(Math.round(ev.bp))}</td></tr>`;
    h += ev.rows.map((r) => `<tr><td>${r.rank}</td><td>${esc(rowNo(r.i))}</td><td>${won(r.book)}</td><td class="mxn">${won(r.audit)}</td><td>${won(r.err)}</td>
      <td class="txt">${esc(kind(r))}</td><td class="mxn">${r.inc.toFixed(7)}</td><td>${won(Math.round(r.contrib))}</td></tr>`).join('');
    h += `<tr class="total"><td colspan="2" class="txt">UEL <em class="mucell">MUS!I37</em></td><td></td><td class="mxn"></td><td></td><td></td><td class="mxn"></td><td>${won(Math.round(o.uel))}</td></tr></table></div>`;
    h += `<div class="mucon"><b>UEL ${won(Math.round(o.uel))}원 ${o.accept ? '<' : '≥'} TM ${won(tm)}원</b> → ${esc(o.conclusion_ko)}<br><span class="muted">${esc(o.conclusion_en)} <em class="mucell">MUS!C39·C40</em></span></div>`;
    const notes = [];
    if (ev.nodiff) notes.push(`차이 없는 건 ${fmt(ev.nodiff)}건은 순위에 넣지 않았습니다(UEL 영향 없음).`);
    if (ev.under.length) notes.push(`<b>과소계상 ${fmt(ev.under.length)}건</b>(확인금액 > 장부금액, 합계 ${won(ev.under_sum)}원)은 UEL에 넣지 않고 따로 둡니다: `
      + ev.under.map((r) => `원본 행 ${esc(rowNo(r.i))} ${won(r.err)}원`).join(', '));
    if (ev.over_limit) notes.push('<span class="warnc">오류가 10건을 넘어 엑셀 평가표(MUS!C26:D35, 10줄)에 다 들어가지 않습니다 — 조서는 평가표 줄을 늘려 만듭니다.</span>');
    notes.push('오류율 = (장부 − 확인) ÷ 장부, 큰 순서로 RF 증분을 붙입니다. 간격보다 큰 건은 오류 금액을 그대로 더합니다. RF = ROUND(GAMMA.INV(1 − 조정 β, 1 + k, 1), 7).');
    h += `<div class="note">${notes.join('<br>')}</div>`;
    $('#muEval', box).innerHTML = h;
  }

  function renderDone(o) {
    const st = $('#muStatus', box);
    st.className = 'tag ' + (o.status === '최종' ? 'good' : o.status === '입력 중' ? 'info' : 'warn');
    st.textContent = o.ok ? o.status : '멈춤';
    const used = o.ok ? o.audits_used : 0, miss = o.ok ? o.audits_missing : 0, n = used + miss;
    // 다음에 할 일 하나만 진하게: 입력 확인 → 조서 받기 → (확인금액 넣기) → 감사 완료 → 조서 받기
    const next = !o.ok || mu.pending ? '' : !mu.confirmed ? 'confirm' : mu.completed ? 'xlsx' : miss === 0 ? 'complete' : !mu.dl ? 'xlsx' : '';
    const conf = $('#muConfirm', box), tag = $('#muConfTag', box);
    conf.classList.toggle('hidden', mu.confirmed);  // 확인한 뒤에는 단추 대신 상태 표시 (다시 누를 일이 없어서)
    conf.disabled = !o.ok || !!mu.pending;
    tag.classList.toggle('hidden', !mu.confirmed);
    tag.textContent = mu.confirmedAt ? `입력 확인함 · ${mu.confirmedAt.slice(11, 16)}` : '입력 확인함 · 받은 조서';
    const comp = $('#muComplete', box);
    comp.disabled = !o.ok || !!mu.pending || (!mu.completed && miss > 0);   // 확인금액이 다 차야 누를 수 있다
    comp.textContent = mu.completed ? '감사 완료 취소' : '감사 완료';
    comp.classList.toggle('primary', next === 'complete');
    const x = $('#muXlsx', box);
    x.disabled = !o.ok || !mu.confirmed || !!mu.pending;
    x.classList.toggle('primary', next === 'xlsx');
    $('#muDoneMsg', box).textContent = !o.ok ? '계산이 멈춰 조서를 만들 수 없습니다.' : !mu.confirmed ? '입력 확인을 하면 조서를 받을 수 있습니다.'
      : mu.dl ? `조서 받음 ${mu.dl.slice(11, 16)} — 그 뒤 표본·결론을 바꾸는 변경은 먼저 보여 줍니다.` : '';
    const inSel = new Set((o.sel || []).map((s) => String(s.i)));
    const unread = Object.keys(mu.auditText).filter((i) => inSel.has(i) && String(mu.auditText[i] ?? '').trim() !== '' && mu.audits[i] === undefined).length;
    $('#muAudLine', box).innerHTML = !o.ok ? ''
      : mu.completed ? `<b>감사 완료</b> — 확인금액 ${fmt(n)}건을 모두 넣었고 상태는 최종입니다. 확인금액을 지우면 감사 완료가 풀립니다.`
      : miss === 0 ? `확인금액 <b>${fmt(n)} / ${fmt(n)}건</b> — 모두 넣었습니다. [감사 완료]를 누르면 상태가 최종이 됩니다.`
      : `확인금액 <b>${fmt(used)} / ${fmt(n)}건</b> — 모두 넣어야 [감사 완료]를 누를 수 있습니다. 4번 표본 표의 <b>확인금액</b> 칸에 넣거나,
        받은 조서의 '표본' 시트 확인금액 열에 적어 1번 모집단 칸에 다시 넣으세요.${unread ? ` <span class="warnc">숫자로 읽지 못한 칸 ${fmt(unread)}개(빨간 칸)는 빈칸으로 셉니다.</span>` : ''}`;
    $('#muConfLine', box).innerHTML = !mu.confirmed ? '아직 입력 확인 전입니다 — 확인하면 그 시각이 여기에 남습니다.'
      : (mu.confirmedAt ? `입력 확인 <b>${esc(mu.confirmedAt)}</b> · 기본값 그대로 확인한 칸 ${fmt(mu.confirmedDefs)}개`
        : `입력 확인 — 받은 조서를 만들 때 확인함${cur && cur.book ? ` (만든 시각 ${esc(cur.book.rec.made || '')})` : ''}`)
        + '. \'뽑은 때\'는 그 표본을 입력 확인 전에 뽑았는지 뒤에 뽑았는지입니다 — 확인 뒤에 다시 뽑으면 조서 파일 이름에 _추출N이 붙습니다.';
    $('#muLog', box).innerHTML = '<tr><th>순번</th><th class="txt">시각</th><th class="txt">사유</th><th class="txt">뽑은 때</th><th>시드</th><th>표본수</th><th class="mxn">간격</th><th class="txt">조서 받음</th></tr>'
      + mu.log.map((e) => `<tr><td>${e.no}</td><td class="txt">${esc(e.at)}</td><td class="txt">${esc(e.why)}</td><td class="txt">${esc(e.phase || '')}</td><td>${fmt(e.seed)}</td>
        <td>${fmt(e.n)}</td><td class="mxn">${fmt(e.interval, 2)}</td><td class="txt">${esc(e.downloaded || '')}</td></tr>`).join('');
    const fixes = live.rule === 'fixed' ? M.fixes : M.fixes.filter((f) => ['오류 건수', '정렬', '시드'].includes(f[0]));
    $('#muFix', box).innerHTML = '<tr><th class="txt">항목</th><th class="txt">엑셀 원본</th><th class="txt">이 도구</th></tr>'
      + fixes.map((f) => `<tr><td class="txt">${esc(f[0])}</td><td class="txt">${esc(f[1])}</td><td class="txt">${esc(f[2])}</td></tr>`).join('');
  }

  /* ------------------------------------------------------------ 입력 확인 · 감사 완료 · 조서 */
  $('#muConfirm', box).onclick = () => {
    const o = mu.out;
    if (!o || !o.ok) return;
    const ask = $('#muAsk', box);
    const defs = VARS.filter((k) => live.srcOf[k] === '기본값');
    const q = popParts(o);
    const colName = live.book ? live.book.rec.col.name : live.pop.header[live.col];
    const noId = (M.ident || []).filter(([k]) => !String(mu.ident[k] || '').trim());
    ask.innerHTML = `<div>이 값으로 표본을 정합니다. 맞는지 확인해 주세요.</div><ul>
      <li>금액 열: <b>${esc(colName)}</b> (${esc(colLetter(live.col))}열) — ${esc(live.colHow || '')}</li>
      <li>모집단: ${fmt(q.total)}건 · ${won(o.pop.pv)}원${q.ex ? ` — 그중 표본 대상 ${fmt(q.used)}건 (${esc(popSplit(q))}은 따로 둠)` : ''}</li>
      <li>PM: <b>${won(live.inp.pm)}원</b> → TM ${won(o.tm)}원 · 표본수 ${fmt(o.n)}건</li>
      ${defs.length ? `<li>기본값 그대로인 칸 ${defs.length}개: ${defs.map((k) => `${esc(M.label[k])} <b>${esc(shown(k, live.inp[k]))}</b>`).join(' · ')}</li>` : ''}
      ${mu.account ? '' : '<li class="warnc">계정과목이 비어 있습니다 (조서 MUS!B5) — 비워 두어도 됩니다.</li>'}
      ${noId.length ? `<li class="warnc">비어 있는 표지 칸: ${noId.map(([, n]) => esc(n)).join('·')} (조서 ${noId.map(([, , ref]) => esc(ref)).join('·')}) — 비워 두어도 됩니다.</li>` : ''}</ul>
      <div class="scbar"><button id="muYes" class="primary alt">이대로 확인</button><button id="muNo">고치기</button></div>`;
    ask.classList.remove('hidden');
    $('#muYes', box).onclick = () => {
      VARS.forEach((k) => { if (live.srcOf[k] === '기본값') live.srcOf[k] = '기본값 확인'; });
      if (cur) VARS.forEach((k) => { cur.srcOf[k] = live.srcOf[k]; });
      mu.confirmed = true; mu.confirmedAt = now(); mu.confirmedDefs = defs.length;
      ask.classList.add('hidden');
      show();
      toast('입력을 확인했습니다 — 이제 [조서 엑셀 받기]로 조서를 받을 수 있습니다.');
    };
    $('#muNo', box).onclick = () => ask.classList.add('hidden');
  };
  $('#muComplete', box).onclick = () => { mu.completed = !mu.completed; calc(''); };
  $('#muXlsx', box).onclick = async () => {
    const o = mu.out;
    if (!o || !o.ok || !mu.confirmed || mu.pending) return;
    const btn = $('#muXlsx', box);
    btn.disabled = true;
    try {
      const r = await api('/api/mus/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(bookBody(o)) });
      await saveFile(r, 'MUS조서.xlsx');
      const t = now(), last = mu.log[mu.log.length - 1];
      if (last) { last.downloaded = t; last.audits = Object.keys(mu.audits).length; }
      mu.dl = t; mu.dlSnap = snap(cur);
    } catch (e) { toast(e.message, true, 8000); }
    show();
  };
  function bookBody(o) {
    const inp = {};
    KEYS.forEach((k) => { inp[k] = cur.inp[k]; });
    const sources = {};
    KEYS.forEach((k) => { if (['직접 입력', '기본값 확인', '조서'].includes(cur.srcOf[k])) sources[k] = cur.srcOf[k]; });
    const common = { inp, audits: Object.entries(mu.audits).map(([i, a]) => ({ i: Number(i), audit: a })), completed: mu.completed,
      account: mu.account, ident: mu.ident, sources, log: mu.log, confirmed: true };
    if (cur.book) {
      const rec = cur.book.rec;
      return { ...common, resume: rec, src: { ...rec.src, ex: rec.ex }, header: rec.header, col: rec.col, seed_how: rec.seed_how,
        rows: cur.book.sample_rows, rowno: Object.fromEntries(rec.sel.map((s) => [s[0], s[2]])), excluded_raw: cur.book.excluded_raw };
    }
    const p = cur.pop, j = cur.col, info = p.cols.find((c) => c.j === j) || {};
    const ids = [...o.sel.map((x) => x.i), ...((o.pop || {}).excluded || []).map((x) => x.i)];
    return { ...common, amounts: p.amounts[String(j)], rule: cur.rule, seed: o.seed, seed_how: mu.seedHow,
      src: { name: cur.src.name, sheet: cur.src.sheet || '', header_row: p.header_row, totals: p.totals, blank: info.blank ? `${fmt(info.blank)}칸` : '없음' },
      header: p.header, col: { j, name: p.header[j], how: cur.colHow },
      rows: Object.fromEntries(ids.map((i) => [i, p.rows[i]])), rowno: Object.fromEntries(ids.map((i) => [i, p.rowno[i]])) };
  }

  /* ------------------------------------------------------------ 시작 */
  post('/api/mus/meta').then((m) => {
    M = m;
    Object.assign(live.inp, M.defaults);
    VARS.forEach((k) => { live.srcOf[k] = '기본값'; });
    buildVars();
    renderVars();
  }).catch((e) => toast('표본감사 설정을 받지 못했습니다 — ' + e.message, true, 8000));
}());
