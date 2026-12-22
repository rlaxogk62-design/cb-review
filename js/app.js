/* DART 복합금융상품 리뷰 대시보드 — 화면 로직
 * 흐름: 회사 검색 → 회차 선택 → 공시 자동 입력(+근거) → 주가·금리 → 평가 → 엑셀 내보내기
 * 근거 형광펜: 원문(iframe)의 글자를 공백을 뺀 색인으로 만들고, '항목명' 다음에 나오는 '값'을 찾아 <mark>로 감싼다.
 */
'use strict';

const $ = (s, el = document) => el.querySelector(s);
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = (v, d = 0) => (v == null || v === '' || isNaN(v) ? '' : Number(v).toLocaleString('ko-KR', { maximumFractionDigits: d, minimumFractionDigits: d }));
const fmtMil = (v) => (v == null || isNaN(v) ? '' : (v / 1e6).toLocaleString('ko-KR', { maximumFractionDigits: 1, minimumFractionDigits: 1 }));
const num = (s) => { if (s == null) return null; const t = String(s).replace(/[,\s%원]/g, ''); if (t === '' || t === '-') return null; const n = Number(t); return isNaN(n) ? null : n; };

const st = {
  corp: null, issue: null, fields: {}, alerts: [], summary: null, history: [], disc: {},
  market: { S: null, sigma: null, source: '' }, result: null, currentDoc: null, loading: false,
};

/* ------------------------------------------------------------ 입력 항목 정의
 * [키, 화면 이름, 형식, Temp 열]
 * 형식: text · date · money(콤마) · num · pct(%로 보여주고 소수로 저장) · ratio · sel:a|b · sched(일정표) */
const GROUPS = [
  { k: '2', title: '사채 조건', rows: [
    ['회차', '회차', 'text', 'F'], ['발행일', '발행일', 'date', 'AF'], ['만기일', '만기일', 'date', 'AG'],
    ['발행총액', '발행총액(원)', 'money', 'AE'], ['잔여총액', '잔여총액(원)', 'money', 'AB'],
    ['표면이자율', '표면이자율', 'pct', 'AH'], ['연간이자지급횟수', '연 이자지급 횟수', 'num', 'AK'],
    ['만기이자율', '만기보장수익률', 'pct', 'AJ'], ['상환활증방식', '상환할증 방식', 'sel:연복리|분복리|단리|고정율', 'AL'],
    ['RedemR', '만기상환율(고정율)', 'ratio', 'AM'], ['사모여부', '발행 방법', 'sel:사모|공모', '할인율'],
  ] },
  { k: '3', title: '전환 조건', rows: [
    ['최초전환가격', '최초 전환가격', 'money', 'AO'], ['현조정행사가격', '현 조정 전환가격', 'money', 'AN'],
    ['전환초일', '전환청구 시작일', 'date', 'AQ'], ['전환말일', '전환청구 종료일', 'date', 'AR'],
    ['상하향조정', '리픽싱(상하향)', 'sel:일반|하|상하|공모가조정|old하|old상하', 'AT'], ['Refix최소', '리픽싱 하한(원)', 'num', 'AU'],
    ['전환가격조정시작일', '첫 조정일', 'date', 'AP'], ['전환가조정연회수', '조정 연 횟수', 'num', 'AS'],
    ['주식총수대비', '희석(주식총수 대비)', 'pct', '참고'],
  ] },
  { k: '4', title: '조기상환(Put) · 매도청구(Call)', rows: [
    ['Put초일', 'Put 시작일', 'date', 'AX'], ['Put말일', 'Put 종료일', 'date', 'AY'], ['Put연회수', 'Put 연 횟수', 'num', 'BB'],
    ['YTP', '조기상환수익률', 'pct', 'AZ'], ['YTP복리', 'YTP 복리', 'sel:연복리|분복리|단리|고정율', 'BA'], ['Put일정', 'Put 일정표', 'sched', 'BK~CN'],
    ['Call초일', 'Call 시작일', 'date', 'BC'], ['Call말일', 'Call 종료일', 'date', 'BD'], ['Call연회수', 'Call 연 횟수', 'num', 'BG'],
    ['YTC', '매도청구 이율', 'pct', 'BE'], ['YTC복리', 'YTC 복리', 'sel:연복리|분복리|단리|고정율', 'BF'], ['Call한도', 'Call 한도', 'pct', 'BH'],
    ['Call순위', 'Call 순위', 'sel:선순위|후순위', 'BI'], ['Call3자배정', '제3자 지정', 'sel:Y|N', 'BJ'], ['Call일정', 'Call 일정표', 'sched', 'CO~DR'],
  ] },
];
// 종류주식(RCPS·CPS) — Temp RCPS 실무 입력례: 같은 DW 열, 만기 = 존속기간 만료일, 만기보장R = 상환 이율,
// Put초일(AV) = MAX(계약Put초일 AX, 배당가능초일 AW)
const RCPS_GROUPS = [
  { k: '2', title: '우선주 조건', rows: [
    ['회차', '회차', 'text', 'F'], ['발행일', '발행일', 'date', 'AF'], ['만기일', '존속기간 만료일', 'date', 'AG'],
    ['발행총액', '발행총액(원)', 'money', 'AE'], ['잔여총액', '잔여총액(원)', 'money', 'AB'],
    ['주당발행가', '주당 발행가(원)', 'money', 'AD'], ['발행주식수', '발행주식수', 'num', 'AC'], ['액면가', '액면가(원)', 'money', 'AI'],
    ['표면이자율', '표면R (우선배당)', 'pct', 'AH'], ['만기이자율', '상환 이율 (만기보장R)', 'pct', 'AJ'],
    ['상환활증방식', '상환 복리 방식', 'sel:연복리|분복리|단리|고정율', 'AL'], ['사모여부', '발행 방법', 'sel:사모|공모', '할인율'],
  ] },
  { k: '3', title: '전환 조건', rows: [
    ['최초전환가격', '최초 전환가격', 'money', 'AO'], ['현조정행사가격', '현 조정 전환가격', 'money', 'AN'],
    ['전환초일', '전환청구 시작일', 'date', 'AQ'], ['전환말일', '전환청구 종료일', 'date', 'AR'],
    ['상하향조정', '리픽싱(상하향)', 'sel:일반|하|상하|공모가조정|old하|old상하', 'AT'], ['공모가하한', 'IPO 공모가 기준', 'pct', 'AU'],
    ['Refix최소', '리픽싱 하한(원, 시가조정)', 'num', 'AU'],
  ] },
  { k: '4', title: '상환청구(Put) · 회사 상환(Call)', rows: [
    ['Put초일', '계약 상환청구 시작일', 'date', 'AX'], ['배당가능초일', '배당가능초일 (상환재원)', 'date', 'AW'],
    ['Put말일', '상환청구 종료일', 'date', 'AY'], ['Put연회수', '상환청구 연 횟수', 'num', 'BB'],
    ['YTP', '상환 이율 (YTP)', 'pct', 'AZ'], ['YTP복리', 'YTP 복리', 'sel:연복리|분복리|단리|고정율', 'BA'],
    ['Call초일', 'Call 시작일', 'date', 'BC'], ['Call말일', 'Call 종료일', 'date', 'BD'], ['Call연회수', 'Call 연 횟수', 'num', 'BG'],
    ['YTC', 'Call 이율', 'pct', 'BE'], ['YTC복리', 'YTC 복리', 'sel:연복리|분복리|단리|고정율', 'BF'], ['Call한도', 'Call 한도', 'pct', 'BH'],
    ['Call순위', 'Call 순위', 'sel:선순위|후순위', 'BI'], ['Call3자배정', '제3자 지정', 'sel:Y|N', 'BJ'],
    ['Call일정', 'Call 일정표', 'sched', 'CO~DR'],
  ] },
];
// 풋·콜옵션 (주식 대상) — Temp SO 시트 방식: 행사기간 안 조기행사, 할인 Rf 또는 Rd(SO후속), 행사가에 이율이 붙을 수 있음
const OPT_GROUPS = [
  { k: '2', title: '풋·콜옵션 조건 — 계약서(주주간 계약·투자계약)로 확인', rows: [
    ['회차', '옵션명', 'text', 'F'], ['옵션종류', '옵션 종류 (권리자 기준)', 'sel:Put|Call', 'E'],
    ['수량', '대상 주식수', 'num', 'AC'], ['행사가격', '행사가격 (주당, 원)', 'money', 'AN'],
    ['행사가증가율', '행사가 이율 (연)', 'pct', 'AJ'], ['행사가복리', '이율 방식', 'sel:연복리|분복리|단리', 'AL'],
    ['행사가기산일', '이율 기산일 (투자일)', 'date', 'AF'],
    ['행사시작일', '행사 시작일', 'date', 'AQ'], ['행사종료일', '행사 종료일 (만기)', 'date', 'AR'],
    ['할인', '할인 곡선', 'sel:Rf|Rd', '참고'], ['권리자', '권리자', 'text', '참고'], ['의무자', '의무자', 'text', '참고'],
  ] },
];
// 주식선택권 — Temp SO 시트: 행사기간(AQ~AR) 안에서만 조기행사하는 미국형 콜
const SO_GROUPS = [
  { k: '2', title: '주식선택권 조건', rows: [
    ['회차', '차수', 'text', 'F'], ['부여일', '부여일 (측정일)', 'date', 'AF'], ['행사가격', '행사가격(원)', 'money', 'AN'],
    ['행사시작일', '행사 시작일 (가득 후)', 'date', 'AQ'], ['행사종료일', '행사 종료일 (만기)', 'date', 'AR'],
    ['부여수량', '부여수량 (최초)', 'num', '참고'], ['잔여수량', '기말 미행사 수량', 'num', 'AC'],
    ['가득조건', '가득조건', 'text', '참고'], ['결제방식', '결제방식', 'sel:주식결제형|현금결제형', '참고'],
    ['기대배당', '기대배당수익률', 'pct', '참고'],
  ] },
  { k: '3', title: '회사 평가 가정 (주석) — 재계산 기본값', rows: [
    ['회사S', '기초자산 가격(원)', 'money', 'DS'], ['회사변동성', '기대주가변동성', 'pct', 'DT'], ['회사Rf', '무위험이자율', 'pct', 'DV'],
    ['회사만기', '옵션만기', 'date', '참고'], ['회사FV', '공정가치 (1개당, 원)', 'money', '대조'],
  ] },
];
const groupsFor = (kind) => (kind === 'SO' ? SO_GROUPS : kind === 'OPT' ? OPT_GROUPS : (kind === 'RCPS' || kind === 'CPS') ? RCPS_GROUPS : GROUPS);
const DATE_WORD = { SO: '부여', RCPS: '발행', CPS: '발행' };
const tmLabel = (it) => (it.kind === 'SO' || !/^\d+(-\d+)?$/.test(String(it.bd_tm || '')) ? String(it.bd_tm || '') : `제${it.bd_tm}회`);
const PRICE_WORD = { SO: '행사가', RCPS: '전환가', CPS: '전환가' };
const REPORT_KEYS = ['전체가치', '일반사채', 'Put', '전환권', 'Call'];
const REPORT_KEYS_SO = ['옵션1개당'];
// 곡선이 있는 등급 (2026-06-30 기준 확인: CCC0 이하·'B'처럼 0 없는 등급은 없음)
const GRADES = ['AAA', 'AA+', 'AA0', 'AA-', 'A+', 'A0', 'A-', 'BBB+', 'BBB0', 'BBB-', 'BB+', 'BB0', 'BB-', 'B+', 'B0', 'B-', 'CCC+'];

function fillGradeOptions(suggested) {
  const sel = $('#credit_grade');
  const cur = sel.value;
  const opt = (code) => `<option value="${code}">${code}${code === suggested ? '  ← 나이스 추천' : ''}</option>`;
  sel.innerHTML = '<option value="">(선택)</option>'
    + `<optgroup label="사모무보증 (등급 그대로)">${GRADES.map(opt).join('')}</optgroup>`
    + `<optgroup label="공모무보증 (공모부+등급)">${GRADES.map((g) => opt('공모부' + g)).join('')}</optgroup>`;
  if (cur) setGrade(cur);
}

function setGrade(code) {
  // 목록에 없는 등급(CCC0 이하 등)은 곡선이 있는 가장 낮은 등급(CCC+)으로 맞춘다
  if (!code) return;
  const pub = code.startsWith('공모부');
  const g = pub ? code.slice(3) : code;
  const use = GRADES.includes(g) ? code : (pub ? '공모부CCC+' : 'CCC+');
  $('#credit_grade').value = use;
  return use !== code;
}
const KIND_WORD = { CB: '전환', EB: '교환', BW: '행사', RCPS: '전환', CPS: '전환', SO: '행사', OPT: '행사' };

/* ------------------------------------------------------------ 공통 */
function toast(msg, err = false, ms = 3200) {
  const t = $('#toast');
  t.textContent = msg; t.className = 'toast' + (err ? ' err' : '');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.add('hidden'), ms);
}
async function api(path, opts) {
  const r = await fetch(path, opts);
  const ct = r.headers.get('content-type') || '';
  if (!r.ok) {
    let msg = r.statusText;
    try { msg = (await r.json()).error || msg; } catch (e) { /* 무시 */ }
    throw new Error(msg);
  }
  return ct.includes('application/json') ? r.json() : r;
}
function busy(on, btn) { st.loading = on; if (btn) btn.disabled = on; document.body.style.cursor = on ? 'progress' : ''; }

/* 등급·곡선 받는 길 — 사내 화면: 서버. 웹: 이 PC에서 켜 둔 사내 대시보드(등급·곡선만 허용). 없으면 한 번 실패한 뒤 1분 동안 다시 묻지 않는다 */
const PC_BOARD = 'http://127.0.0.1:8765';
let pcFailed = 0;
async function firmGet(path) {
  if (!window.CBR_WEB) return api(path);
  if (Date.now() - pcFailed < 60000) throw new Error('이 PC의 사내 대시보드에 연결되지 않았습니다.');
  let r;
  try { r = await fetch(PC_BOARD + path, { signal: AbortSignal.timeout(40000) }); } catch (e) {
    pcFailed = Date.now();
    throw new Error('이 PC의 사내 대시보드에 연결되지 않았습니다.');
  }
  const j = await r.json();
  if (!r.ok) throw new Error(j.error || r.statusText);
  return j;
}

/* ------------------------------------------------------------ 1. 검색 */
async function doSearch() {
  const q = $('#q').value.trim();
  if (!q) return;
  try {
    const list = await api('/api/search?q=' + encodeURIComponent(q));
    const box = $('#corpList');
    box.innerHTML = list.length ? '' : '<span class="muted">검색 결과가 없습니다.</span>';
    list.forEach((c) => {
      const b = document.createElement('button');
      b.className = 'chip'; b.innerHTML = `${esc(c.corp_name)}<small>${esc(c.stock_code || '비상장')}</small>`;
      b.onclick = () => { [...box.children].forEach((x) => x.classList.remove('on')); b.classList.add('on'); pickCorp(c); };
      box.appendChild(b);
    });
    if (list.length === 1) box.firstChild.click();
  } catch (e) { toast(e.message, true); }
}

async function pickCorp(c) {
  if (st.corp && st.corp.corp_code !== c.corp_code) {        // 다른 회사: 이전 회차 화면을 닫고 등급·할인율을 비운다
    st.issue = null;
    clearInterval(st.watch);
    $('#newBanner').classList.add('hidden');
    $('#work').classList.add('hidden'); $('#resultCard').classList.add('hidden');
  }
  st.corp = c;
  checkRates();
  const box = $('#issueList');
  box.innerHTML = '<span class="muted">발행결정 공시와 정기보고서 주석(RCPS·SO)을 불러오는 중…</span>';
  try {
    const list = await api(`/api/issues?corp_code=${c.corp_code}&val_date=${$('#val_date').value}`);
    st.issues = list;
    box.innerHTML = list.length ? '' : '<span class="muted">CB·BW·EB 발행결정 공시도, 정기보고서(사업·분기·감사보고서) 주석의 RCPS·SO도 찾지 못했습니다.</span>';
    list.forEach((it) => {
      const d = document.createElement('div');
      d.className = 'issue';
      const so = it.kind === 'SO', opt = it.kind === 'OPT';
      d.innerHTML = `<div class="k">${esc(opt ? '풋·콜' : it.kind)} · ${esc(tmLabel(it))}</div>
        <div class="t">${opt ? (it.key === 'MANUAL' ? '계약서 조건 입력' : '주석 약정 문장') : so ? esc(it.bd_fta) : esc(fmt(num(it.bd_fta))) + '원'}</div>
        ${opt ? '' : `<div class="d">${DATE_WORD[it.kind] || '결정'} ${esc(it.bddd || '')} · ${PRICE_WORD[it.kind] || KIND_WORD[it.kind] + '가'} ${esc(it.price || '-')} · 만기 ${esc(it.mtd || '-')}</div>`}
        ${it.src ? `<div class="d src">${esc(it.src)}</div>` : ''}`;
      d.onclick = () => { [...box.children].forEach((x) => x.classList.remove('on')); d.classList.add('on'); loadIssue(it); };
      box.appendChild(d);
    });
  } catch (e) { box.innerHTML = ''; toast(e.message, true); }
}

/* ------------------------------------------------------------ 2. 회차 불러오기 */
async function loadIssue(it, keepManual = false) {
  st.issue = it;
  checkRates();
  const vd = $('#val_date').value;
  toast('공시 원문·조정 이력·재무 정보를 읽는 중… (처음엔 20~40초)', false, 60000);
  busy(true);
  try {
    const extra = it.note ? `&kind=${it.kind}&key=${encodeURIComponent(it.key || '')}` : '';
    const r = await api(`/api/load?corp_code=${st.corp.corp_code}&rcept_no=${it.rcept_no}&val_date=${vd}${extra}`);
    if (st.issue !== it) { busy(false); return false; }       // 읽는 동안 다른 회차·회사를 고름
    const prev = st.fields;
    const prevKind = st.loadedKind;
    st.loadedKind = it.kind;
    st.report = r.report || null;
    st.fields = r.fields;
    if (keepManual && prevKind === it.kind) for (const [k, v] of Object.entries(prev)) if (v && v.manual) st.fields[k] = v;
    st.alerts = r.alerts.map((a) => ({ ...a, checked: a.level !== 'info' || a.cat === '회차' }));
    st.summary = r.summary; st.history = r.history;
    st.disc = {}; (r.disclosures || []).forEach((d) => { st.disc[d.rcept_no] = d; });
    st.disc[it.rcept_no] = st.disc[it.rcept_no]
      || { report_nm: it.note ? (it.src || '정기보고서') : `${it.kind} 발행결정 (제${it.bd_tm}회)`, date: it.bddd };
    st.result = null;
    $('#work').classList.remove('hidden');
    $('#resultCard').classList.add('hidden');
    if (!keepManual) st.assume = {};
    st.related = r.related || [];
    renderFields(); renderAlerts(); renderReport(); renderAssume(); renderRelated(); renderStop(it);
    if (!keepManual) $('#placement').value = (st.fields['사모여부'] || {}).value === '공모' ? '0' : '1';
    checkRates();
    applyKindLayout(it, prevKind);
    ctLayout(it);
    await showDoc(it.rcept_no);
    $('#docTitle').textContent = it.note
      ? `${st.corp.corp_name} ${it.kind} ${tmLabel(it)} — ${it.src || '정기보고서 주석'}`
      : `${st.corp.corp_name} ${it.kind} 제${it.bd_tm}회 발행결정 원문`;
    (r.warnings || []).forEach((w) => toast(w, true, 6000));
    if (!(r.warnings || []).length) toast('공시 자동 입력 완료. 주가·등급·할인율을 불러오는 중…', false, 5000);
    st.seen = new Set(Object.keys(st.disc));
    startWatch();
  } catch (e) { toast(e.message, true, 8000); busy(false); return false; }
  busy(false);
  await autoMarketData();
  return true;
}

/* 원문·조정 공시를 읽지 못했을 때: 빈 칸을 기본값으로 계산하지 않게 [평가 계산] 위에 멈춤 상자를 띄운다.
 * 서버(engine_params)도 같은 표시(fields._stop)를 보고 계산을 거절한다 — 사용자가 '직접 확인함'을 고른 때만 ok. */
function renderStop(it) {
  const box = $('#stopBox'), s = (st.fields || {})._stop;
  if (!s || !(s.value || []).length) { box.classList.add('hidden'); box.innerHTML = ''; return; }
  box.classList.remove('hidden');
  box.innerHTML = `<div class="h">원문을 읽지 못해 계산을 멈췄습니다</div>
    ${s.value.map((w) => `<div>${esc(w)}</div>`).join('')}
    <div class="row"><button class="primary alt" type="button">다시 불러오기</button>
      <label><input type="checkbox" ${s.ok ? 'checked' : ''}> 원문을 직접 확인함 — 빈 칸을 채웠으니 계산</label></div>`;
  box.querySelector('button').onclick = () => loadIssue(it, true);
  box.querySelector('input').onchange = (e) => { s.ok = e.target.checked; markStale(); };
}

/* ------------------------------------------------------------ 장부 대조 */
const eok = (x) => (x == null ? '-' : `${(x / 1e8).toLocaleString('ko-KR', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}억`);
async function doBook() {
  const box = $('#bookBox');
  box.innerHTML = '<span class="muted">정기보고서 주석을 읽고 보고기간 말 주가·변동성·곡선으로 다시 계산하는 중…</span>';
  try {
    const r = await api('/api/bookcheck', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload()) });
    $('#bookTag').textContent = r.report ? `${r.report.report_nm} · 기준일 ${r.period}` : '';
    if (!r.book) { box.innerHTML = `<div class="warnc">${esc(r.why || '장부 값을 찾지 못했습니다.')}</div>`; return; }
    const b = r.book, a = b.assume || {};
    let h = '';
    if (b.derivative == null) {
      h += `<div class="warnc">이 회차의 장부 금액을 주석에서 찾지 못했습니다.${b.total_derivative != null
        ? ` 파생상품부채는 회차 구분 없이 합계 ${eok(b.total_derivative)}만 공시됐습니다 (공시된 회차 ${(b.series_seen || []).join('·')}회).` : ''}</div>`;
    } else {
      const g = r.gap_pct;
      h += `<table class="res"><tr><th>구분</th><th>장부 (주석)</th><th>재계산</th><th>차이</th><th>차이율</th></tr>
        <tr class="total"><td>${esc(r.compare_label)}</td><td>${eok(b.derivative)}</td><td>${eok(r.calc_compare)}</td>
          <td>${eok(r.gap)}</td><td class="${g != null && Math.abs(g) > 0.1 ? 'big' : ''}">${g == null ? '' : (g * 100).toFixed(1) + '%'}</td></tr>
        ${b.bond_book != null ? `<tr><td>사채 장부금액 (상각후원가 · 참고)</td><td>${eok(b.bond_book)}</td><td>${eok(r.calc_bond)}</td><td colspan="2" class="muted">재계산은 일반사채 공정가치</td></tr>` : ''}
        </table><div class="muted">출처: ${esc(b.src || '')}${b.scope ? ' · ' + esc(b.scope) : ''}${b.model ? ' · 회사 모형 ' + esc(b.model) : ''}</div>`;
      if (r.book_spread != null) h += `<div>장부 파생상품부채를 맞추는 할인율 ≈ Rf + ${r.book_spread.toFixed(2)}%p (지금 곡선 ${esc($('#credit_grade').value || '입력값')})</div>`;
      else if (g != null && Math.abs(g) > 0.05) h += '<div class="warnc">할인율만으로는 장부 값을 맞출 수 없습니다 (Rf+0~60%p). 전환가·Put·Call·리픽싱 조건 차이부터 확인하세요.</div>';
    }
    const rows = [['주가', a['주가'], r.S != null ? `${fmt(r.S)}원` : ''], ['변동성', a['변동성'], r.sigma != null ? `${(r.sigma * 100).toFixed(1)}%` : ''],
      ['무위험이자율', a['무위험'], '국고채 곡선'], ['할인율(위험)', a['할인율'], esc($('#credit_grade').value || '입력 곡선')], ['전환가', a['전환가'], fmt((st.fields['현조정행사가격'] || {}).value)]]
      .filter(([, x]) => x);
    if (rows.length) h += `<table class="res"><tr><th>평가 가정</th><th>주석 (회사)</th><th>대시보드 (${esc(r.period)})</th></tr>${rows.map(([k, x, y]) => `<tr><td>${k}</td><td>${esc(x)}</td><td>${esc(y)}</td></tr>`).join('')}</table>`;
    h += `<div class="muted">${esc(r.market || '')} · ${esc(r.curves || '')}${(r.notes || []).map((n) => ' · ' + esc(n)).join('')}</div>`;
    box.innerHTML = h;
  } catch (e) { box.innerHTML = `<div class="warnc">${esc(e.message)}</div>`; }
}

/* ------------------------------------------------------------ 탭 */
function showTab(name) {
  document.querySelectorAll('#tabs .tab').forEach((b) => b.classList.toggle('on', b.dataset.tab === name));
  const bar = $('#tabs'), on = bar.querySelector('.tab.on');             // 창이 좁아 탭 줄이 넘치면 고른 탭이 보이게 줄 안에서만 옆으로 민다 (넘치지 않으면 그대로)
  if (on && bar.scrollWidth > bar.clientWidth) bar.scrollLeft += on.getBoundingClientRect().left - bar.getBoundingClientRect().left - (bar.clientWidth - on.offsetWidth) / 2;
  document.querySelector('main:not(#screenTab):not(#bookTab):not(#listTab):not(#fundTab):not(#repayTab):not(#onboardTab):not(#pasteTab):not(#subseqTab):not(#musTab):not(#focusTab):not(#deadlineTab):not(.tooltab)').classList.toggle('hidden', name !== 'review');
  document.querySelectorAll('main.tooltab').forEach((m) => m.classList.toggle('hidden', m.dataset.tab !== name));
  $('#screenTab').classList.toggle('hidden', name !== 'screen');
  $('#bookTab').classList.toggle('hidden', name !== 'book');
  $('#listTab').classList.toggle('hidden', name !== 'listing');
  $('#fundTab').classList.toggle('hidden', name !== 'funds');
  $('#repayTab').classList.toggle('hidden', name !== 'repay');
  $('#onboardTab').classList.toggle('hidden', name !== 'onboard');
  $('#pasteTab').classList.toggle('hidden', name !== 'paste');
  $('#subseqTab').classList.toggle('hidden', name !== 'subseq');
  $('#musTab').classList.toggle('hidden', name !== 'mus');
  $('#focusTab').classList.toggle('hidden', name !== 'focus');
  $('#deadlineTab').classList.toggle('hidden', name !== 'deadline');
  evClose();
  if (name !== 'review') {
    if (location.hash !== '#' + name) history.replaceState(null, '', '#' + name);
    if (document.querySelector(`main.tooltab[data-tab="${name}"]`)) toolInit(name);
    else ({ screen: scInit, book: bkInit, listing: lsInit, funds: fdInit, repay: rpInit, onboard: obInit, paste: ptInit, subseq: ssInit, mus: musInit, focus: fcInit, deadline: dlInit })[name]();
  } else if (location.hash) history.replaceState(null, '', location.pathname + location.search);
  window.scrollTo(0, 0);
}

/* ⑩ 표본감사(MUS) — 화면은 static/mus.js·mus.css. 탭을 처음 열 때 받는다 (웹은 build_web.py가 js/mus.js·css/mus.css로 복사) */
function musInit() {
  if (musInit.on) return;
  musInit.on = true;
  const s = document.createElement('script');
  s.src = window.CBR_WEB ? 'js/mus.js?v=' + ((window.CBR_CONFIG || {}).version || '') : '/static/mus.js';
  s.onerror = () => { musInit.on = false; s.remove(); toast('표본감사 화면 파일을 불러오지 못했습니다 — 새로 고쳐 주세요.', true); };
  document.head.appendChild(s);
}

/* ⑬~ 감사 도구 탭 — 화면은 static/<탭이름>.js, 공용 꾸밈은 static/tools.css. 탭을 처음 열 때 받는다 (웹은 build_web.py가 js/·css/로 복사).
   index.html에 <main class="hidden tooltab" data-tab="탭이름">만 두면 된다 */
function toolInit(name) {
  const on = toolInit.on || (toolInit.on = {});
  if (on[name]) return;
  on[name] = true;
  const v = window.CBR_WEB ? '?v=' + ((window.CBR_CONFIG || {}).version || '') : '';
  if (!toolInit.css) {
    toolInit.css = true;
    const l = document.createElement('link');
    l.rel = 'stylesheet'; l.href = (window.CBR_WEB ? 'css/tools.css' : '/static/tools.css') + v;
    document.head.appendChild(l);
  }
  const s = document.createElement('script');
  s.src = (window.CBR_WEB ? 'js/' : '/static/') + name + '.js' + v;
  s.onerror = () => { on[name] = false; s.remove(); toast('화면 파일을 불러오지 못했습니다 — 새로 고쳐 주세요.', true); };
  document.head.appendChild(s);
}

/* ------------------------------------------------------------ 근거 원문 창 (상장 유지 점검·자금 흐름 추적·12개월 상환 부담·처음 맡는 회사 요약·후속사건 점검 공용)
   근거 = { rc: 접수번호, t: 공시 제목, marks: [{ label, texts, sec }] } — 원문을 띄우고 marks 자리마다 형광펜을 칠한다.
   label = 항목 이름(여럿이면 어느 것이든), texts = 값 글자 후보(앞에서부터), sec = 이 제목 뒤에서만 찾는다 (배열이면 차례로 지나간 뒤). */
const evp = { rc: null, seq: 0, on: null };
const EV_GAP = 600;                    // 항목 이름과 값이 이보다 멀면(붙여 쓴 글자 수) 그 이름의 값으로 보지 않는다
const DART_VIEW = 'https://dart.fss.or.kr/dsaf001/main.do?rcpNo=';
const evKey = (ev, say) => `${ev.rc}|${say || ''}`;

function evLoad(rc, my) {
  const fr = $('#evDoc');
  if (evp.rc === rc && fr.contentDocument && fr.contentDocument.body) return Promise.resolve(true);
  evp.rc = null;
  return fetch('/api/doc?rcept_no=' + rc).then((r) => { if (!r.ok) throw new Error(r.statusText); return r.text(); })
    .then((h) => (my !== evp.seq ? false : new Promise((resolve) => { fr.onload = () => { evp.rc = rc; resolve(true); }; fr.srcdoc = h; })))
    .catch(() => false);
}

function evIndex(doc) {                // 원문 글자를 빈칸 없이 이어 붙인 글 + 글자가 든 노드들 (긴 정기보고서도 빨리 훑도록 노드 단위로만 적는다)
  const w = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT, null);
  const nodes = [], starts = [], parts = [];
  let n = 0;
  while (w.nextNode()) {
    const node = w.currentNode, tag = node.parentNode && node.parentNode.nodeName;
    if (tag === 'STYLE' || tag === 'SCRIPT') continue;
    const t = node.nodeValue.replace(/\s+/g, '');
    if (!t) continue;
    nodes.push(node); starts.push(n); parts.push(t); n += t.length;
  }
  return { nodes, starts, s: parts.join('') };
}
function evSpot(ix, p) {               // 이어 붙인 글의 p번째 글자 → [노드 번호, 그 노드 안의 자리]
  let lo = 0, hi = ix.nodes.length - 1;
  while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (ix.starts[mid] <= p) lo = mid; else hi = mid - 1; }
  const t = ix.nodes[lo].nodeValue;
  let k = p - ix.starts[lo];
  for (let i = 0; i < t.length; i++) { if (/\s/.test(t[i])) continue; if (k-- === 0) return [lo, i]; }
  return [lo, Math.max(0, t.length - 1)];
}
function evEdgeOk(ix, a, b) {          // 숫자가 더 긴 숫자의 한 토막이면 안 된다 — 같은 칸 안의 앞뒤 글자를 본다 (옆 칸 숫자와는 붙어 있어도 된다)
  if (/\d/.test(ix.s[a])) {
    const [id, o] = evSpot(ix, a), c = ix.nodes[id].nodeValue[o - 1];
    if (c && /[\d,.]/.test(c)) return false;
  }
  if (/\d/.test(ix.s[b - 1])) {
    const [id, o] = evSpot(ix, b - 1);
    if (/^\d|^[,.]\d/.test(ix.nodes[id].nodeValue.slice(o + 1, o + 3))) return false;
  }
  return true;
}
function evFind(ix, m) {               // 칠할 자리 하나 → { a, b(값), la, lb(항목 이름), text } 또는 null
  const s = ix.s;
  let from = 0;
  if (Array.isArray(m.sec)) {          // 길잡이 여러 개 = 차례로 좁혀 간다 (절 제목 → 표 제목 → 그 줄의 납입일 …). 못 찾은 길잡이는 건너뛴다
    m.sec.forEach((a) => { const k = squash(a), i = k ? s.indexOf(k, from) : -1; if (i >= 0) from = i + k.length; });
  } else if (m.sec) { const i = s.indexOf(squash(m.sec)); if (i >= 0) from = i; }
  const labels = [].concat(m.label || []).map(squash).filter(Boolean);
  for (const raw of m.texts || []) {
    const t = squash(raw);
    if (!t) continue;
    let bare = -1;
    for (let i = s.indexOf(t, from); i >= 0; i = s.indexOf(t, i + 1)) {
      if (!evEdgeOk(ix, i, i + t.length)) continue;
      if (!labels.length) return { a: i, b: i + t.length, text: raw };
      const lo = Math.max(from, i - EV_GAP), seg = s.slice(lo, i);
      let at = -1, len = 0;
      labels.forEach((L) => { const k = seg.lastIndexOf(L); if (k > at) { at = k; len = L.length; } });      // 값에 가장 가까운 이름
      if (at >= 0) return { a: i, b: i + t.length, la: lo + at, lb: lo + at + len, text: raw };
      if (bare < 0) bare = i;
    }
    if (bare >= 0 && t.length >= 9) return { a: bare, b: bare + t.length, text: raw };      // 이름 없이도 믿을 만큼 긴 값만
  }
  return null;
}
function evWrap(doc, ix, a, b, cls) {  // a~b를 <mark>로 감싼다 (여러 칸에 걸치면 칸마다). 뒤쪽 자리부터 감싸야 앞쪽 자리가 그대로 남는다
  const [n0, o0] = evSpot(ix, a), [n1, o1] = evSpot(ix, b - 1);
  let first = null;
  for (let id = n1; id >= n0; id--) {
    const node = ix.nodes[id], t = node.nodeValue;
    const s = id === n0 ? o0 : t.search(/\S/);
    const e = id === n1 ? o1 : t.length - 1 - t.match(/\s*$/)[0].length;
    if (!node.parentNode || s < 0 || e < s) continue;
    try {
      const r = doc.createRange(), mk = doc.createElement('mark');
      r.setStart(node, s); r.setEnd(node, e + 1); mk.className = cls; r.surroundContents(mk); first = mk;
    } catch (err) { /* 겹침 무시 */ }
  }
  return first;
}
async function evOpen(ev, say, key) {
  const pane = $('#evPane'), note = $('#evNote'), my = ++evp.seq;
  evp.on = key || null;
  const tb = $('#tabs').getBoundingClientRect();                       // 왼쪽 세로 메뉴일 때는 창 맨 위부터
  pane.style.top = (tb.height > tb.width ? 0 : Math.round(tb.bottom)) + 'px';
  pane.classList.remove('hidden'); document.body.classList.add('evopen');
  $('#evTitle').textContent = ev.t || ev.rc; $('#evTitle').title = ev.t || '';
  $('#evLink').href = DART_VIEW + ev.rc;
  const head = say ? `<b>${esc(say)}</b>` : '';
  note.innerHTML = `${head}<div class="muted">원문을 불러오는 중…</div>`;
  const ok = await evLoad(ev.rc, my);
  if (my !== evp.seq) return;
  const doc = $('#evDoc').contentDocument;
  if (!ok || !doc || !doc.body) { note.innerHTML = `${head}<div class="muted">원문을 불러오지 못했습니다. 위의 'DART에서 열기'로 확인하세요.</div>`; return; }
  clearMarks(doc);
  const marks = ev.marks || [], win = doc.defaultView;
  if (!marks.length) { note.innerHTML = `${head}<div class="muted">이 공시 전체가 근거입니다 (따로 칠할 숫자가 없음).</div>`; win.scrollTo(0, 0); return; }
  const ix = evIndex(doc), spots = marks.map((m) => evFind(ix, m)), ranges = [], els = {};
  spots.forEach((p, i) => { if (!p) return; ranges.push({ a: p.a, b: p.b, cls: 'ev', i }); if (p.la != null) ranges.push({ a: p.la, b: p.lb, cls: 'lab', i }); });
  ranges.sort((x, y) => y.a - x.a || (x.cls === 'ev' ? -1 : 1));
  let floor = Infinity;
  ranges.forEach((r) => {
    if (r.b > floor) return;                              // 이미 칠한 자리와 겹침
    const el = evWrap(doc, ix, r.a, r.b, r.cls);
    floor = r.a;
    if (el && r.cls === 'ev') els[r.i] = el;
  });
  const first = spots.findIndex((p, i) => p && els[i]);
  if (first >= 0) {                                       // 원문 창 안에서만 움직인다 — 세로는 위쪽 1/3 자리로, 가로는 표가 넓어 값이 가려질 때만
    const r = els[first].getBoundingClientRect();
    const left = r.left < 0 || r.right > win.innerWidth ? Math.max(0, r.left + win.scrollX - win.innerWidth / 2) : win.scrollX;
    win.scrollTo({ top: Math.max(0, r.top + win.scrollY - win.innerHeight / 3), left, behavior: 'auto' });
  }
  const name = (m) => [].concat(m.label || [])[0] || '';
  const hit = marks.map((m, i) => (spots[i] ? `<span class="q">${esc(`${name(m)} ${spots[i].text}`.trim())}</span>` : '')).join('');
  const miss = marks.filter((m, i) => !spots[i]).map((m) => esc(`${name(m)} ${(m.texts || [])[0] || ''}`.trim()));
  note.innerHTML = `${head}${hit ? `<div>형광펜 ${hit}</div>` : ''}`
    + (miss.length ? `<div class="muted">원문에서 같은 글자를 찾지 못함: ${miss.join(' · ')} — ${hit ? '칠한 곳 둘레를 보거나 ' : ''}DART에서 열어 확인하세요.</div>` : '');
}
function evClose() {
  evp.seq += 1; evp.on = null;
  $('#evPane').classList.add('hidden'); document.body.classList.remove('evopen');
  document.querySelectorAll('.evline.on, .evdoc.on').forEach((n) => n.classList.remove('on'));
}
/* 근거가 달린 줄·공시 이름을 그린다. store = 그 탭이 화면에 그려 둔 근거 목록 (data-ev 번호로 다시 찾는다) */
function evLi(store, text, ev) {
  if (!ev) return `<li>${esc(text)}</li>`;
  const id = store.push({ ev, say: text }) - 1;
  return `<li class="evline${evp.on === evKey(ev, text) ? ' on' : ''}" data-ev="${id}" title="누르면 원문 창에서 이 숫자를 찾아 형광펜으로 칠합니다">${esc(text)}<button class="evbtn">근거</button></li>`;
}
function evA(store, x, title) {        // x = { t, rc } 공시 (원문 창에서 연다) 또는 { t, url } 바깥 자료 (새 창)
  if (!x.rc) return `<a class="link" target="_blank" rel="noopener" href="${esc(x.url)}">${esc(x.t)} ↗</a>`;
  const ev = { rc: x.rc, t: title || x.t, marks: x.marks || [] };
  const id = store.push({ ev, say: x.say || '' }) - 1;
  return `<a class="link evdoc${evp.on === evKey(ev, x.say) ? ' on' : ''}" data-ev="${id}" href="${DART_VIEW}${esc(x.rc)}" target="_blank" rel="noopener" title="누르면 원문 창에서 엽니다">${esc(x.t)}</a>`;
}
function evClick(store, e) {           // 탭의 click 처리에서 먼저 부른다 → 근거를 열었으면 true
  const el = e.target.closest('[data-ev]');
  const x = el && store[+el.dataset.ev];
  if (!x || e.ctrlKey || e.metaKey || e.shiftKey) return false;
  e.preventDefault();
  document.querySelectorAll('.evline.on, .evdoc.on').forEach((n) => n.classList.remove('on'));
  el.classList.add('on');
  evOpen(x.ev, x.say, evKey(x.ev, x.say));
  if (window.innerWidth > 1000) el.scrollIntoView({ block: 'nearest' });       // 본문이 좁아지며 줄이 밀려도 누른 줄이 보이게
  else { const r = el.getBoundingClientRect(), room = window.innerHeight * 0.38; if (r.bottom > room - 8) window.scrollBy({ top: r.bottom - room + 24 }); }
  return true;
}

/* ------------------------------------------------------------ 상장 유지 점검: 코스닥 관리종목·퇴출 요건까지의 거리 */
const ls = { list: [], evs: [], running: false, stop: false, ready: false };
const LS_ST = { hit: ['bad', '해당'], risk: ['bad line', '이대로면 해당'], near: ['warn', '주의'], ok: ['good', '여유'], na: ['', '확인 불가'] };
const LS_HOT = ['hit', 'risk', 'near'];
const lsPill = (s) => `<span class="bkpill ${LS_ST[s][0]}">${LS_ST[s][1]}</span>`;
function lsInit() {
  if (ls.ready) return;
  ls.ready = true;
  $('#lsStart').onclick = lsRun;
  $('#lsStop').onclick = () => { ls.stop = true; $('#lsProg').textContent += ' — 중지하는 중…'; };
  $('#lsCsv').onclick = lsCsv;
  $('#lsNames').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); lsRun(); } });
  $('#lsTable').addEventListener('click', (e) => {
    if (evClick(ls.evs, e)) return;
    const tr = e.target.closest('tr[data-i]');
    if (tr && !e.target.closest('a')) { const z = ls.list[+tr.dataset.i]; z.open = !z.open; lsRender(); }
  });
  lsRulesInit();
}
/* 기준표: 점검하기 전에도 요건 9가지의 기준을 바로 보여 준다 (숫자는 listing.criteria — 점검 계산과 같은 상수).
   점검을 시작하면 결과가 바로 보이게 접고, 손으로 여닫은 뒤로는 그대로 둔다. 글자 속 [[ ]]는 굵게 */
const lsBold = (s) => esc(s).replace(/\[\[(.+?)\]\]/g, '<b>$1</b>');
function lsRulesDraw(o) {
  const sig = JSON.stringify(o);
  if (sig === ls.rulesSig) return;
  ls.rulesSig = sig;
  const cell = (xs, h, extra = '') => (xs.length
    ? `<td data-h="${esc(h)}">${xs.length > 1 ? `<ul>${xs.map((x) => `<li>${lsBold(x)}</li>`).join('')}</ul>` : lsBold(xs[0])}${extra}</td>`
    : `<td class="none" data-h="${esc(h)}">—</td>`);
  const rows = o.rows.map((r) => `<tr><td><b>${esc(r.name)}</b><small>${esc(r.basis)}</small></td>${cell(r.watch, o.cols[0], r.next ? `<span class="nx">${esc(r.next)}</span>` : '')}${cell(r.review, o.cols[1])}${cell(r.delist, o.cols[2])}</tr>`).join('');
  const noted = o.rows.filter((r) => r.notes.length);
  const notes = noted.map((r) => `<li><b>${esc(r.name)}</b><ul>${r.notes.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></li>`).join('');
  const others = o.others.map((x) => `<li><b>${esc(x.name)}</b> — ${esc([x.watch && `${x.watch} → 관리종목 지정`, x.end].filter(Boolean).join(' · '))}</li>`).join('');
  $('#lsRulesWhen').textContent = `${o.asof} 기준 · 한국거래소 표`;
  $('#lsRulesBody').innerHTML = `<div class="scroll"><table class="lsrule"><tr class="h"><th>요건</th>${o.cols.map((c) => `<th>${esc(c)}</th>`).join('')}</tr>${rows}</table></div>
    <p class="lsrules-say">관리종목으로 지정된 뒤에도 고쳐지지 않으면 <b>상장적격성 실질심사</b>(거래소가 회사를 심사해 폐지 여부를 정함)나 <b>형식적 상장폐지</b>(요건에 걸리면 실질심사 없이 폐지 절차로 감 · 사유에 따라 이의신청 가능)로 이어집니다.
      한국거래소 표를 줄여 적은 것이니 정확한 문구는 <a class="link" target="_blank" rel="noopener" href="${esc(o.url)}">거래소 요건 표 (${esc(o.checked)} 확인) ↗</a>에서,
      실제 지정 여부는 <a class="link" target="_blank" rel="noopener" href="${esc(o.status_url)}">거래소 관리종목 현황 ↗</a>에서 확인하세요.</p>
    ${notes ? `<details><summary>요건별 예외와 참고 (적용하지 않는 회사 · 기준이 오르는 날 · 계산 방법)</summary><ul>${notes}</ul></details>` : ''}
    <details><summary>이 화면이 계산하지 않는 요건 ${o.others.length}가지</summary><ul>${others}</ul></details>`;
}
function lsRulesInit() {
  $('#lsRules > summary').addEventListener('click', () => { ls.rulesTouched = true; });
  const pre = window.CBR_CONFIG && window.CBR_CONFIG.listingRules;       // 웹: 빌드 때 넣어 둔 표를 먼저 그린다 (파이썬 엔진을 기다리지 않게)
  if (pre) lsRulesDraw(pre);
  api('/api/listing/rules').then(lsRulesDraw).catch(() => {
    if (!pre) $('#lsRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });
}
async function lsRun() {
  if (ls.running) return;
  const names = [...new Set($('#lsNames').value.split(/[,\n]/).map((s) => s.trim()).filter(Boolean))];
  if (!names.length) { toast('회사 이름을 넣어 주세요.', true); return; }
  if (names.length > 20) { toast('DART 하루 조회 한도 때문에 한 번에 20곳까지만 됩니다.', true, 6000); return; }
  if (!ls.rulesTouched) $('#lsRules').open = false;
  ls.running = true; ls.stop = false;
  ls.list = names.map((name) => ({ name, open: names.length === 1 }));
  $('#lsStart').disabled = true; $('#lsStop').disabled = false; $('#lsResult').classList.remove('hidden');
  const t0 = Date.now();
  let done = 0;
  const prog = () => { $('#lsProg').textContent = `${done}/${names.length}곳 · ${Math.round((Date.now() - t0) / 1000)}초`; };
  lsRender(); prog();
  for (const z of ls.list) {
    if (ls.stop) break;
    z.state = '점검 중…'; lsRender();
    try {
      const c = await bkFind(z.name);
      if (!c) throw new Error('회사를 찾지 못했습니다.');
      z.o = await api('/api/listing?corp_code=' + c.corp_code);
      z.state = '';
    } catch (e) { z.state = '못함: ' + e.message; }
    done += 1; prog(); lsRender();
  }
  $('#lsProg').textContent += ls.stop ? ' — 중지됨' : ' — 완료';
  ls.running = false;
  $('#lsStart').disabled = false; $('#lsStop').disabled = true;
}
const lsWorst = (o) => LS_HOT.find((s) => o.count[s]) || 'ok';
const lsCount = (o) => LS_HOT.filter((s) => o.count[s]).map((s) => `${LS_ST[s][1]} ${o.count[s]}`).join(' · ');
function lsFy(o) {
  if (!o.fy) return '재무 자료 없음';
  const c = o.fy.cur;
  return `${o.fy.last.slice(0, 7)} 결산${c ? ` · ${c.label}보고서(${c.end.slice(0, 7)})까지 반영` : ''}`;
}
function lsDetail(o, E = ls.evs) {   // E: 근거 링크를 모으는 곳 — ⑦ 묶음 8 안에 펼칠 때는 ⑦의 것을 넘긴다
  const rows = o.rows.map((r) => `<tr class="lsrow"><td class="l"><b>${esc(r.name)}</b><small>${esc(r.basis)}</small></td><td class="l">${lsPill(r.status)}</td>
    <td>${esc(r.value)}</td><td>${esc(r.limit)}</td><td>${esc(r.room)}</td></tr>
    <tr class="lswhyrow"><td colspan="5" class="l lswhy"><ul>${r.lines.map((x, k) => evLi(E, x, (r.evs || [])[k])).join('')}</ul>${r.refs.map((x) => evA(E, x)).join(' ')}</td></tr>`).join('');
  const tone = { bad: 'bad', warn: 'warn', good: 'good', info: '' };
  const evs = o.events.map((e) => `<tr><td>${esc(e.date)}</td><td><span class="bkpill ${tone[e.tone] || ''}">${esc(e.group)}</span></td>
    <td>${evA(E, { t: e.title, rc: e.rc }, `${e.title} (${e.date})`)}${e.n > 1 ? ` <span class="muted">같은 제목 ${e.n}건</span>` : ''}</td></tr>`).join('');
  const n = o.count.hit + o.count.risk + o.count.near;
  const say = n ? `요건 ${o.rows.length}가지 가운데 <b>${lsCount(o)}</b>입니다.` : `요건 ${o.rows.length}가지 모두 기준과 거리가 있습니다.`;
  return `<p class="bksay">${say} <span class="muted">${esc(lsFy(o))}${o.fy && o.fy.auditor ? ` · 감사인 ${esc(o.fy.auditor)}` : ''} · 점검일 ${esc(o.asof)}</span></p>
    <div class="scroll"><table class="sctable bkser lsrows"><tr><th class="l">요건</th><th class="l">상태</th><th>지금 숫자</th><th>기준</th><th>여유</th></tr>${rows}</table></div>
    ${o.signals.length ? `<b>감사에서 살펴볼 점</b><ul>${o.signals.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>` : ''}
    ${o.events.length ? `<details${o.events.some((e) => e.tone === 'bad' || e.tone === 'warn') ? ' open' : ''}><summary>상장 유지와 관계있는 공시 ${o.events.length}건 (최근 3년)</summary><table class="res lsev">${evs}</table></details>`
    : '<p class="muted">최근 3년 동안 거래소 조치·사건 공시가 없습니다.</p>'}
    ${o.notes.length ? `<b>자료 메모</b><ul>${o.notes.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>` : ''}
    <details><summary>이 화면이 따지지 않는 요건</summary><ul>${o.skipped.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></details>
    <p class="lsrefs"><span class="muted">근거 자료</span> ${o.refs.map((x) => evA(E, x)).join(' ')}
      <a class="link" target="_blank" rel="noopener" href="${esc(o.rule.url)}">거래소 요건 표 (${esc(o.rule.checked)} 확인) ↗</a>
      <a class="link" target="_blank" rel="noopener" href="${esc(o.rule.status_url)}">거래소 관리종목 현황 (지정일·사유) ↗</a></p>
    <p class="muted">'근거'가 붙은 줄이나 공시 이름을 누르면 원문 창이 열리고 그 숫자에 형광펜이 칠해집니다. ↗ 표시는 바깥 사이트로 나갑니다.</p>`;
}
function lsRender() {
  ls.evs = [];
  $('#lsTable').innerHTML = '<tr><th class="l">회사</th><th class="l">결과</th><th class="l">눈여겨볼 요건</th></tr>'
    + ls.list.map((z, i) => {
      if (!z.o) return `<tr><td class="l">${esc(z.name)}</td><td colspan="2" class="l muted">${esc(z.state || '기다리는 중')}</td></tr>`;
      const o = z.o;
      if (!o.supported) return `<tr><td class="l"><b>${esc(o.corp.corp_name)}</b></td><td colspan="2" class="l muted">${esc(o.why)}</td></tr>`;
      const hot = o.rows.filter((r) => LS_HOT.includes(r.status));
      return `<tr data-i="${i}" class="bkrow"><td class="l">${z.open ? '▾' : '▸'} <b>${esc(o.corp.corp_name)}</b><small>${esc(o.corp.stock_code || '')} · ${esc(lsFy(o))}</small></td>
        <td class="l">${lsPill(lsWorst(o))}<small>${lsCount(o) || '모두 여유'}</small></td>
        <td class="l lshot">${hot.map((r) => `<span>${lsPill(r.status)} ${esc(r.name)} <b>${esc(r.value)}</b></span>`).join('') || '<span class="muted">없음</span>'}</td></tr>`
        + (z.open ? `<tr class="bkdetail"><td colspan="3"><div class="bkdin">${lsDetail(o)}</div></td></tr>` : '');
    }).join('');
}
function lsCsv() {
  const ok = ls.list.filter((z) => z.o && z.o.supported);
  if (!ok.length) { toast('저장할 결과가 없습니다.', true); return; }
  const q = (x) => `"${String(x == null ? '' : x).replace(/"/g, '""')}"`;
  const lines = [['회사', '종목코드', '점검일', '요건', '재무제표·자료 기준', '상태', '지금 숫자', '기준', '여유', '근거와 계산', '근거 공시 (DART 접수번호)'].map(q).join(',')];
  ok.forEach(({ o }) => {
    const head = [o.corp.corp_name, o.corp.stock_code, o.asof];
    const rcs = (r) => [...new Set([...(r.evs || []).filter(Boolean), ...r.refs].map((x) => x.rc).filter(Boolean))].join(' ');
    o.rows.forEach((r) => lines.push([...head, r.name, r.basis, LS_ST[r.status][1], r.value, r.limit, r.room, r.lines.join(' / '), rcs(r)].map(q).join(',')));
    if (o.signals.length) lines.push([...head, '감사에서 살펴볼 점', '', '', '', '', '', o.signals.join(' / '), ''].map(q).join(','));
    lines.push([...head, '근거 자료', '', '', '', '', '', `거래소 요건 표 ${o.rule.url} (${o.rule.checked} 확인) / 거래소 관리종목 현황 ${o.rule.status_url}`, o.refs.map((x) => x.rc).join(' ')].map(q).join(','));
  });
  ls.list.filter((z) => z.o && !z.o.supported).forEach(({ o }) => lines.push([o.corp.corp_name, o.corp.stock_code, o.asof, '점검 대상 아님', '', '', '', '', '', o.why, ''].map(q).join(',')));
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));
  a.download = `상장유지점검_${ok[0].o.asof}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

/* ------------------------------------------------------------ 자금 흐름 추적: 조달 → 회사가 밝힌 사용 → 그 뒤 지출 공시 */
const fd = { list: [], evs: [], running: false, stop: false, ready: false };
const FD_TONE = { bad: ['bad', '확인 필요'], warn: ['warn', '눈여겨볼 것'], info: ['', '진행 중'], good: ['good', '계획대로'], na: ['', '자료 없음'] };
const FD_HOT = ['bad', 'warn'];
const fdPill = (tone, text) => `<span class="bkpill ${FD_TONE[tone][0]}">${esc(text || FD_TONE[tone][1])}</span>`;
const fdEok = (v) => (v == null ? '-' : `${(v / 1e8).toLocaleString('ko-KR', { maximumFractionDigits: Math.abs(v) >= 1e10 ? 0 : 1 })}억`);
function fdInit() {
  if (fd.ready) return;
  fd.ready = true;
  $('#fdStart').onclick = fdRun;
  $('#fdStop').onclick = () => { fd.stop = true; $('#fdProg').textContent += ' — 중지하는 중…'; };
  $('#fdCsv').onclick = fdCsv;
  $('#fdNames').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); fdRun(); } });
  $('#fdTable').addEventListener('click', (e) => {
    if (evClick(fd.evs, e)) return;
    const tr = e.target.closest('tr[data-i]');
    if (tr && !e.target.closest('a')) { const z = fd.list[+tr.dataset.i]; z.open = !z.open; fdRender(); }
  });
}
async function fdRun() {
  if (fd.running) return;
  const names = [...new Set($('#fdNames').value.split(/[,\n]/).map((s) => s.trim()).filter(Boolean))];
  if (!names.length) { toast('회사 이름을 넣어 주세요.', true); return; }
  if (names.length > 10) { toast('공시 원문을 여러 건 읽기 때문에 한 번에 10곳까지만 됩니다 (DART 하루 조회 한도).', true, 6000); return; }
  fd.running = true; fd.stop = false;
  fd.list = names.map((name) => ({ name, open: names.length === 1 }));
  $('#fdStart').disabled = true; $('#fdStop').disabled = false; $('#fdResult').classList.remove('hidden');
  const t0 = Date.now();
  let done = 0;
  const prog = () => { $('#fdProg').textContent = `${done}/${names.length}곳 · ${Math.round((Date.now() - t0) / 1000)}초`; };
  fdRender(); prog();
  for (const z of fd.list) {
    if (fd.stop) break;
    z.state = '공시와 보고서를 읽는 중… (회사마다 10~40초)'; fdRender();
    try {
      const c = await bkFind(z.name);
      if (!c) throw new Error('회사를 찾지 못했습니다.');
      z.o = await api('/api/funds?corp_code=' + c.corp_code);
      z.state = '';
    } catch (e) { z.state = '못함: ' + e.message; }
    done += 1; prog(); fdRender();
  }
  $('#fdProg').textContent += fd.stop ? ' — 중지됨' : ' — 완료';
  fd.running = false;
  $('#fdStart').disabled = false; $('#fdStop').disabled = true;
}
const fdCount = (o) => FD_HOT.filter((t) => o.count[t]).map((t) => `${FD_TONE[t][1]} ${o.count[t]}건`).join(' · ');
const fdSpent = (o) => o.totals.spent.map((s) => `${s.name} ${s.n}건${s.amt ? ` ${fdEok(s.amt)}` : ''}`).join(' · ');
function fdDetail(o) {
  const E = fd.evs, t = o.totals;
  const rows = o.raises.map((r) => `<tr class="lsrow"><td class="l"><b>${esc(r.name)}</b><small>${r.decided ? `결정 ${esc(r.decided)}` : '보고서 표에서 찾음'}${r.fixes ? ` · 정정 ${r.fixes}회` : ''}</small></td>
    <td class="l">${fdPill(r.tone, r.status)}${r.flags.length ? `<small>알림 ${r.flags.length}건</small>` : ''}</td><td>${esc(r.pay || '-')}</td><td>${fdEok(r.amount)}</td>
    <td class="l fduse">${r.purpose.map((p) => `<span>${esc(p.name)} ${fdEok(p.amt)}</span>`).join('') || '<span class="muted">-</span>'}</td>
    <td>${r.left == null ? '-' : fdEok(r.left)}</td></tr>
    <tr class="lswhyrow"><td colspan="6" class="l lswhy"><ul>${r.lines.map((x, k) => evLi(E, x, r.evs[k])).join('')}</ul></td></tr>`).join('');
  const outs = o.outflows.map((x) => `<tr><td>${esc(x.date)}</td><td><span class="bkpill">${esc(x.cat)}</span></td>
    <td>${evA(E, { t: x.say, rc: x.rc, marks: x.ev.marks, say: x.say }, x.ev.t)}</td><td>${x.raise ? `${esc(x.raise)} <span class="muted">${esc(x.when)}</span>` : `<span class="muted">${x.roll ? '앞선 대여의 연장' : '이어지는 조달 없음'}</span>`}</td></tr>`).join('');
  const loose = o.outflows.some((x) => !x.raise && !x.roll);
  const say = t.n ? `최근 3년 조달 <b>${t.n}건 ${fdEok(t.amount)}</b>${t.left ? ` — 회사가 밝힌 남은 돈 <b>${fdEok(t.left)}</b>` : ''}.${t.spent.length ? ` 같은 기간 지출 공시: ${esc(fdSpent(o))}.` : ''}`
    : '최근 3년 동안 전환사채·신주인수권부사채·교환사채·유상증자로 조달한 것을 찾지 못했습니다.';
  const rep = o.report ? `${esc(o.report.t)} · 기준일 ${esc(o.report.base)}${o.report.table ? '' : ' (사용실적 표 없음)'}` : '정기보고서 없음';
  return `<p class="bksay">${say} <span class="muted">${rep} · 점검일 ${esc(o.asof)}</span></p>
    ${o.signals.length ? `<b>감사에서 살펴볼 점</b><ul class="fdsig">${o.signals.map((s) => `<li>${fdPill(s.tone, s.tone === 'info' ? '참고' : '')} ${esc(s.text)}</li>`).join('')}</ul>` : (t.n ? '<p class="muted">따로 짚을 점을 찾지 못했습니다.</p>' : '')}
    ${o.raises.length ? `<div class="scroll"><table class="sctable bkser lsrows"><tr><th class="l">조달</th><th class="l">상태</th><th>납입일</th><th>조달액</th><th class="l">공시한 목적</th><th>남은 돈</th></tr>${rows}</table></div>` : ''}
    ${o.outflows.length ? `<details${loose ? ' open' : ''}><summary>조달 뒤에 나온 지출 공시 ${o.outflows.length}건 (최근 3년, 결정일 순)</summary><table class="res lsev">${outs}</table></details>` : (t.n ? '<p class="muted">최근 3년 동안 출자·대여·자산 취득·사채 조기취득 공시가 없습니다.</p>' : '')}
    ${o.idle.lines.length ? `<details open><summary>남은 돈을 어디에 두었나 (회사가 밝힌 미사용자금 운용${o.idle.sum != null ? `, 합계 ${fdEok(o.idle.sum)}` : ''})</summary><ul class="lswhy">${o.idle.lines.map((x, k) => evLi(E, x, o.idle.evs[k])).join('')}</ul></details>` : ''}
    ${o.idle.foot.length ? `<b>보고서 표 아래 주석</b><ul>${o.idle.foot.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>` : ''}
    ${o.notes.length ? `<b>자료 메모</b><ul>${o.notes.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>` : ''}
    <details><summary>이 화면이 보지 못하는 것</summary><ul>${o.skipped.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></details>
    ${o.report ? `<p class="lsrefs"><span class="muted">근거 자료</span> ${evA(E, { t: o.report.t, rc: o.report.rc }, `${o.report.t} — 자금의 사용실적`)}</p>` : ''}
    <p class="muted">'근거'가 붙은 줄이나 공시 이름을 누르면 원문 창이 열리고 그 숫자에 형광펜이 칠해집니다. 조달과 지출을 날짜로 나란히 놓은 것이며, 그 돈이 그 지출에 쓰였다는 뜻은 아닙니다.</p>`;
}
function fdRender() {
  fd.evs = [];
  $('#fdTable').innerHTML = '<tr><th class="l">회사</th><th class="l">결과</th><th>최근 3년 조달</th><th class="l">살펴볼 점</th></tr>'
    + fd.list.map((z, i) => {
      if (!z.o) return `<tr><td class="l">${esc(z.name)}</td><td colspan="3" class="l muted">${esc(z.state || '기다리는 중')}</td></tr>`;
      const o = z.o, hot = o.signals.filter((s) => FD_HOT.includes(s.tone));
      return `<tr data-i="${i}" class="bkrow"><td class="l">${z.open ? '▾' : '▸'} <b>${esc(o.corp.corp_name)}</b><small>${esc(o.corp.stock_code || '')}${o.report ? ` · ${esc(o.report.t)}` : ''}</small></td>
        <td class="l">${o.totals.n ? fdPill(o.tone) : '<span class="bkpill">조달 없음</span>'}<small>${fdCount(o) || (o.totals.n ? '짚을 점 없음' : '')}</small></td>
        <td>${o.totals.n ? `${o.totals.n}건 ${fdEok(o.totals.amount)}` : '-'}<small>${o.totals.left ? `남은 돈 ${fdEok(o.totals.left)}` : ''}</small></td>
        <td class="l lshot fdhot">${hot.slice(0, 3).map((s) => `<span>${fdPill(s.tone)} ${esc(s.text.length > 74 ? `${s.text.slice(0, 73)}…` : s.text)}</span>`).join('')
          + (hot.length > 3 ? `<span class="muted">외 ${hot.length - 3}가지</span>` : '') || '<span class="muted">없음</span>'}</td></tr>`
        + (z.open ? `<tr class="bkdetail"><td colspan="4"><div class="bkdin">${fdDetail(o)}</div></td></tr>` : '');
    }).join('');
}
function fdCsv() {
  const ok = fd.list.filter((z) => z.o);
  if (!ok.length) { toast('저장할 결과가 없습니다.', true); return; }
  const q = (x) => `"${String(x == null ? '' : x).replace(/"/g, '""')}"`;
  const rcs = (evs) => [...new Set(evs.filter(Boolean).map((x) => x.rc))].join(' ');
  const lines = [['회사', '종목코드', '점검일', '구분', '이름', '날짜', '금액(원)', '상태', '공시한 목적', '남은 돈(원)', '내용', '알림', '근거 공시 (DART 접수번호)'].map(q).join(',')];
  ok.forEach(({ o }) => {
    const head = [o.corp.corp_name, o.corp.stock_code, o.asof];
    o.raises.forEach((r) => lines.push([...head, '조달', r.name, r.pay || r.decided, r.amount == null ? '' : Math.round(r.amount), r.status,
      r.purpose.map((p) => `${p.name} ${Math.round(p.amt)}`).join(' / '), r.left == null ? '' : Math.round(r.left), r.lines.join(' / '), r.flags.map((f) => f.text).join(' / '), rcs(r.evs)].map(q).join(',')));
    o.outflows.forEach((x) => lines.push([...head, '지출 공시', x.cat, x.date, x.amount == null ? '' : Math.round(x.amount), x.raise ? `${x.raise} ${x.when}` : x.roll ? '앞선 대여의 연장' : '이어지는 조달 없음', '', '', x.say, '', x.rc].map(q).join(',')));
    o.idle.lines.forEach((x, k) => lines.push([...head, '미사용자금 운용', '', o.report ? o.report.base : '', '', '', '', '', x, '', rcs([o.idle.evs[k]])].map(q).join(',')));
    o.signals.forEach((s) => lines.push([...head, '감사에서 살펴볼 점', '', '', '', FD_TONE[s.tone][1], '', '', s.text, '', ''].map(q).join(',')));
    o.idle.foot.forEach((s) => lines.push([...head, '보고서 표 아래 주석', '', o.report ? o.report.base : '', '', '', '', '', s, '', o.report ? o.report.rc : ''].map(q).join(',')));
    o.notes.forEach((s) => lines.push([...head, '자료 메모', '', '', '', '', '', '', s, '', ''].map(q).join(',')));
    lines.push([...head, '근거 자료', o.report ? o.report.t : '정기보고서 없음', o.report ? o.report.base : '', '', '', '', '',
      '조달과 지출을 날짜로 나란히 놓은 것이며, 그 돈이 그 지출에 쓰였다는 뜻은 아닙니다. 공시 기준에 못 미치는 지출은 보이지 않습니다.', '', o.report ? o.report.rc : ''].map(q).join(','));
  });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));
  a.download = `자금흐름추적_${ok[0].o.asof}.csv`;                // 위 Blob 맨 앞 글자는 엑셀이 한글을 알아보게 하는 표시(BOM)
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

/* ------------------------------------------------------------ 12개월 상환 부담: 조기상환·만기 ↔ 현금성 자산, 유동·비유동 분류 */
const rp = { list: [], evs: [], running: false, stop: false, ready: false };
const RP_TONE = { bad: ['bad', '확인 필요'], warn: ['warn', '눈여겨볼 것'], info: ['', '참고'], good: ['good', '여유'], na: ['', '자료 없음'] };
const RP_HOT = ['bad', 'warn'];
const RP_BASIS = "K-IFRS 제1001호 문단 69·76B, 금융감독원 2025.6.23 '2025년 재무제표 중점심사 회계이슈'. 현금성 자산의 100%·50%는 이 화면이 정한 어림 기준입니다.";
const rpPill = (tone, text) => `<span class="bkpill ${RP_TONE[tone][0]}">${esc(text || RP_TONE[tone][1])}</span>`;
const rpWon = (v) => (v == null ? '-' : `${Math.round(v).toLocaleString('ko-KR')}원`);
const rpCover = (c) => (c == null ? '' : c >= 10 ? `${Math.round(c).toLocaleString('ko-KR')}배` : `${Math.round(c * 100)}%`);     // 상환 가능액 ÷ 현금성 자산
const rpRate = (n) => (n.rate ? `${(n.rate * 100).toFixed(2)}%${n.est ? ' (추정)' : ''}` : '원금 기준');
function rpInit() {
  if (rp.ready) return;
  rp.ready = true;
  $('#rpStart').onclick = rpRun;
  $('#rpStop').onclick = () => { rp.stop = true; $('#rpProg').textContent += ' — 중지하는 중…'; };
  $('#rpCsv').onclick = rpCsv;
  $('#rpNames').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); rpRun(); } });
  $('#rpTable').addEventListener('click', (e) => {
    if (evClick(rp.evs, e)) return;
    const tr = e.target.closest('tr[data-i]');
    if (tr && !e.target.closest('a')) { const z = rp.list[+tr.dataset.i]; z.open = !z.open; rpRender(); }
  });
}
async function rpRun() {
  if (rp.running) return;
  const names = [...new Set($('#rpNames').value.split(/[,\n]/).map((s) => s.trim()).filter(Boolean))];
  if (!names.length) { toast('회사 이름을 넣어 주세요.', true); return; }
  if (names.length > 10) { toast('공시 원문을 여러 건 읽기 때문에 한 번에 10곳까지만 됩니다 (DART 하루 조회 한도).', true, 6000); return; }
  rp.running = true; rp.stop = false;
  rp.list = names.map((name) => ({ name, open: names.length === 1 }));
  $('#rpStart').disabled = true; $('#rpStop').disabled = false; $('#rpResult').classList.remove('hidden');
  const t0 = Date.now();
  let done = 0;
  const prog = () => { $('#rpProg').textContent = `${done}/${names.length}곳 · ${Math.round((Date.now() - t0) / 1000)}초`; };
  rpRender(); prog();
  for (const z of rp.list) {
    if (rp.stop) break;
    z.state = '공시와 보고서를 읽는 중… (회사마다 5~30초)'; rpRender();
    try {
      const c = await bkFind(z.name);
      if (!c) throw new Error('회사를 찾지 못했습니다.');
      z.o = await api('/api/repay?corp_code=' + c.corp_code);
      z.state = '';
    } catch (e) { z.state = '못함: ' + e.message; }
    done += 1; prog(); rpRender();
  }
  $('#rpProg').textContent += rp.stop ? ' — 중지됨' : ' — 완료';
  rp.running = false;
  $('#rpStart').disabled = false; $('#rpStop').disabled = true;
}
function rpBal(t) {                  // 남은 잔액 — 단위를 모르는 회차는 빼고, 모두 모르면 0억이 아니라 '잔액 모름'
  if (!t.noamt) return fdEok(t.balance);
  return t.noamt >= t.n ? '(잔액 단위 모름)' : `${fdEok(t.balance)} (잔액 단위를 모르는 ${t.noamt}건 빼고)`;
}
function rpSay(o) {                   // 회사 한 줄 요약
  const t = o.totals;
  if (!t.n) return '남아 있는 전환사채·신주인수권부사채·교환사채를 찾지 못했습니다.';
  const cash = t.cash ? ` — 현금성 자산 <b>${fdEok(t.cash)}</b>의 <b>${rpCover(t.cover)}</b>` : '';
  return `남은 사채 <b>${t.n}건 ${rpBal(t)}</b> 가운데 12개월 안(${esc(o.h12)}까지)에 상환을 요구받을 수 있는 금액은 `
    + (t.n12 ? `<b>${t.n12}건 ${fdEok(t.due12)}</b>${cash}. 가장 이른 날은 ${esc(t.first.date)} (${esc(t.first.name)} ${esc(t.first.what)}).`
      : (t.blind || t.noamt ? '공시로 확인된 것은 <b>없습니다</b>.' : '<b>없습니다</b>.'))
    + (t.blind ? ` 다만 상환일을 모르는 회차 <b>${t.blind}건 ${fdEok(t.blind_balance)}</b>은 이 금액에 넣지 못했습니다 — 확인하세요.` : '')
    + (t.noamt ? ` 잔액 단위를 모르는 회차 <b>${t.noamt}건</b>도 넣지 못했습니다 — 원문 표의 단위를 확인하세요.` : '');
}
function rpDetail(o) {
  const E = rp.evs, px = o.price;
  const rows = o.bonds.map((b) => {
    const n = b.next;
    return `<tr class="lsrow"><td class="l"><b>${esc(b.name)}</b><small>${b.issue ? `발행 ${esc(b.issue)}` : ''}${b.maturity ? ` · 만기 ${esc(b.maturity)}` : ''}</small></td>
      <td class="l">${rpPill(b.tone, b.status)}${b.flags.length ? `<small>${esc(b.flags.join(' · '))}</small>` : ''}</td>
      <td>${fdEok(b.balance)}${b.face && Math.abs(b.face - b.balance) > 1 ? `<small>발행 ${fdEok(b.face)}</small>` : ''}</td>
      <td>${n ? `${esc(n.date)}<small>${esc(n.what)} · ${n.days}일 뒤</small>` : '-'}</td>
      <td>${n ? `${fdEok(n.amount)}<small>${esc(rpRate(n))}</small>` : '-'}</td>
      <td>${b.price ? `${Math.round(b.price).toLocaleString('ko-KR')}원${b.ratio != null ? `<small>주가는 그 ${Math.round(b.ratio * 100)}%</small>` : ''}` : '-'}</td>
      <td class="l">${b.fy ? `${esc(b.fy.say)}<small>${esc(b.fy.date)} ${esc(b.fy.what)}</small>` : '-'}</td></tr>
      <tr class="lswhyrow"><td colspan="7" class="l lswhy"><ul>${b.lines.map((x, k) => evLi(E, x, b.evs[k])).join('')}</ul></td></tr>`;
  }).join('');
  const rep = o.report ? `${esc(o.report.t)} · 기준일 ${esc(o.report.base)}` : '정기보고서 없음';
  const head = `${rep}${px ? ` · 주가 ${Math.round(px.close).toLocaleString('ko-KR')}원(${esc(px.date)} 종가)` : ''} · 점검일 ${esc(o.asof)}`;
  return `<p class="bksay">${rpSay(o)} <span class="muted">${head}</span></p>
    ${o.signals.length ? `<b>감사에서 살펴볼 점</b><ul class="fdsig">${o.signals.map((s) => `<li>${rpPill(s.tone)} ${esc(s.text)}</li>`).join('')}</ul>` : (o.bonds.length ? '<p class="muted">따로 짚을 점을 찾지 못했습니다.</p>' : '')}
    ${o.bonds.length ? `<div class="scroll"><table class="sctable bkser lsrows rprows"><tr><th class="l">회차</th><th class="l">상태</th><th>지금 잔액</th><th>가장 이른 상환 요구일</th><th>그때 상환금액</th>
      <th>전환가</th><th class="l">사업연도 말(${esc(o.fy.end)}) 분류</th></tr>${rows}</table></div>` : ''}
    ${o.sheet.lines.length ? `<details open><summary>재무상태표에서 읽은 것${o.report ? ` (${esc(o.report.base)}${o.cash ? ` · ${esc(o.cash.scope)}` : ''})` : ''}</summary>
      <ul class="lswhy">${o.sheet.lines.map((x, k) => evLi(E, x, o.sheet.evs[k])).join('')}</ul></details>` : ''}
    ${o.notes.length ? `<b>자료 메모</b><ul>${o.notes.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>` : ''}
    <details><summary>이 화면이 보지 못하는 것</summary><ul>${o.skipped.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></details>
    <p class="lsrefs"><span class="muted">근거 자료</span> ${o.report ? evA(E, { t: o.report.t, rc: o.report.rc }, `${o.report.t} — 미상환 사채 발행현황 · 재무상태표`) : ''}
      ${px ? `<a class="link" target="_blank" rel="noopener" href="${esc(px.url)}">야후 파이낸스 종가 ↗</a>` : ''}</p>
    <p class="muted">'근거'가 붙은 줄을 누르면 원문 창이 열리고 그 숫자에 형광펜이 칠해집니다. 상환 요구일은 사채권자가 요구할 수 있는 가장 이른 날이며, 실제로 요구한다는 뜻은 아닙니다.</p>`;
}
function rpRender() {
  rp.evs = [];
  $('#rpTable').innerHTML = '<tr><th class="l">회사</th><th class="l">결과</th><th>12개월 안 상환 가능액</th><th class="l">살펴볼 점</th></tr>'
    + rp.list.map((z, i) => {
      if (!z.o) return `<tr><td class="l">${esc(z.name)}</td><td colspan="3" class="l muted">${esc(z.state || '기다리는 중')}</td></tr>`;
      const o = z.o, t = o.totals, hot = o.signals.filter((s) => RP_HOT.includes(s.tone));
      return `<tr data-i="${i}" class="bkrow"><td class="l">${z.open ? '▾' : '▸'} <b>${esc(o.corp.corp_name)}</b><small>${esc(o.corp.stock_code || '')}${o.report ? ` · ${esc(o.report.t)}` : ''}</small></td>
        <td class="l">${rpPill(o.tone, o.status)}<small>${t.n ? `남은 사채 ${t.n}건 ${rpBal(t)}` : ''}</small></td>
        <td>${t.n12 ? `${t.n12}건 ${fdEok(t.due12)}` : '-'}<small>${t.n12 ? (t.cash ? `현금성 자산 ${fdEok(t.cash)}의 ${rpCover(t.cover)}` : '현금 확인 불가') : (t.cash ? `현금성 자산 ${fdEok(t.cash)}` : '')}</small></td>
        <td class="l lshot fdhot">${hot.slice(0, 3).map((s) => `<span>${rpPill(s.tone)} ${esc(s.text.length > 74 ? `${s.text.slice(0, 73)}…` : s.text)}</span>`).join('')
          + (hot.length > 3 ? `<span class="muted">외 ${hot.length - 3}가지</span>` : '') || '<span class="muted">없음</span>'}</td></tr>`
        + (z.open ? `<tr class="bkdetail"><td colspan="4"><div class="bkdin">${rpDetail(o)}</div></td></tr>` : '');
    }).join('');
}
function rpCsv() {
  const ok = rp.list.filter((z) => z.o);
  if (!ok.length) { toast('저장할 결과가 없습니다.', true); return; }
  const q = (x) => `"${String(x == null ? '' : x).replace(/"/g, '""')}"`;
  const r0 = (v) => (v == null ? '' : Math.round(v));
  const rcs = (evs) => [...new Set(evs.filter(Boolean).map((x) => x.rc))].join(' ');
  const lines = [['회사', '종목코드', '점검일', '구분', '이름', '상태', '지금 잔액(원)', '가장 이른 상환 요구일', '조기상환·만기', '상환율(%)', '그때 상환금액(원)',
    '전환가(원)', '주가(원)', '사업연도 말 분류', '내용', '근거 공시 (DART 접수번호)'].map(q).join(',')];
  ok.forEach(({ o }) => {
    const head = [o.corp.corp_name, o.corp.stock_code, o.asof], t = o.totals, px = o.price ? o.price.close : '';
    const row = (...xs) => lines.push([...head, ...xs].map(q).join(','));
    row('회사 판정', `남은 사채 ${t.n}건${t.noamt ? ` (잔액 단위를 모르는 ${t.noamt}건은 잔액에서 뺌)` : ''}`, o.status, t.noamt && t.noamt >= t.n ? '' : r0(t.balance), t.first ? t.first.date : '', t.first ? t.first.what : '', '', r0(t.due12), '', px, o.fy.end,
      `12개월 안(${o.h12}까지) 상환 가능액 ${t.n12}건 ${rpWon(t.due12)}, 이 가운데 상환 쪽이 유리한 회차 ${rpWon(t.hot12)} / 현금성 자산 ${t.cash == null ? '확인 불가' : `${rpWon(t.cash)} (상환 가능액은 그 ${rpCover(t.cover)})`}`,
      o.report ? o.report.rc : '');
    o.bonds.forEach((b) => {
      const n = b.next || {};
      row('회차', b.name, b.status, r0(b.balance), n.date || '', n.what || '', n.rate ? `${(n.rate * 100).toFixed(4)}${n.est ? ' (추정)' : ''}` : '', r0(n.amount),
        b.price ? Math.round(b.price) : '', b.ratio != null ? px : '', b.fy ? `${b.fy.say} (${b.fy.date} ${b.fy.what})` : '', b.lines.join(' / '), rcs(b.evs));
    });
    o.sheet.lines.forEach((x, k) => row('재무상태표', o.report ? o.report.base : '', '', '', '', '', '', '', '', '', '', x, rcs([o.sheet.evs[k]])));
    o.signals.forEach((s) => row('감사에서 살펴볼 점', '', RP_TONE[s.tone][1], '', '', '', '', '', '', '', '', s.text, ''));
    o.notes.forEach((s) => row('자료 메모', '', '', '', '', '', '', '', '', '', '', s, ''));
    row('근거 자료', o.report ? o.report.t : '정기보고서 없음', '', '', '', '', '', '', '', '', '',
      `${RP_BASIS} 상환 요구일은 사채권자가 요구할 수 있는 가장 이른 날이며 실제로 요구한다는 뜻이 아닙니다.${o.price ? ` 주가: 야후 파이낸스 ${o.price.date} 종가 ${o.price.url}` : ''}`,
      o.report ? o.report.rc : '');
  });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));
  a.download = `12개월상환부담_${ok[0].o.asof}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

/* ------------------------------------------------------------ 처음 맡는 회사 요약: 계획 단계에서 먼저 알아야 할 것 열한 상자 */
const ob = { list: [], evs: [], running: false, stop: false, ready: false };
const OB_TONE = { bad: ['bad', '확인 필요'], warn: ['warn', '눈여겨볼 것'], info: ['', '참고'], good: ['good', '알림 없음'], na: ['', '자료 없음'] };
const OB_HOT = ['bad', 'warn'];
const OB_JUMP = {                     // 묶음 8의 버튼 — 누를 때만 그 탭의 점검을 돌린다 (요약할 때 같이 돌리지 않는다). ④는 전부, ⑤는 '확인 필요' 알림만, ⑥은 한 줄
  listing: { no: '④', name: '상장 유지 점검', path: '/api/listing', input: '#lsNames', run: () => lsRun(), busy: () => ls.running },
  funds: { no: '⑤', name: '자금 흐름 추적', path: '/api/funds', input: '#fdNames', run: () => fdRun(), busy: () => fd.running },
  repay: { no: '⑥', name: '12개월 상환 부담', path: '/api/repay', input: '#rpNames', run: () => rpRun(), busy: () => rp.running },
};
const obPill = (tone, text) => `<span class="bkpill ${OB_TONE[tone][0]}">${esc(text || OB_TONE[tone][1])}</span>`;
const obCount = (o) => ['bad', 'warn', 'info'].filter((t) => o.count[t]).map((t) => `${OB_TONE[t][1]} ${o.count[t]}`).join(' · ');
const obRep = (o) => (o.report ? `${o.report.t}${o.report.read ? '' : ' (원문을 받지 못함)'}` : '사업보고서 없음');
function obInit() {
  if (ob.ready) return;
  ob.ready = true;
  $('#obStart').onclick = obRun;
  $('#obStop').onclick = () => { ob.stop = true; $('#obProg').textContent += ' — 중지하는 중…'; };
  $('#obCsv').onclick = obCsv;
  $('#obNames').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); obRun(); } });
  $('#obTable').addEventListener('click', (e) => {
    if (evClick(ob.evs, e)) return;
    const jump = e.target.closest('[data-jump]'), go = e.target.closest('[data-go]'), where = e.target.closest('[data-card]');
    if (jump) { obJump(ob.list[+jump.dataset.i], jump.dataset.jump); return; }
    if (go) { e.preventDefault(); obGo(ob.list[+go.dataset.i], go.dataset.go); return; }
    if (where) { const el = document.getElementById(where.dataset.card); if (el) el.scrollIntoView({ block: 'start' }); return; }
    const tr = e.target.closest('tr[data-i]');
    if (tr && !e.target.closest('a')) { const z = ob.list[+tr.dataset.i]; z.open = !z.open; obRender(); }
  });
}
async function obRun() {
  if (ob.running) return;
  const names = [...new Set($('#obNames').value.split(/[,\n]/).map((s) => s.trim()).filter(Boolean))];
  if (!names.length) { toast('회사 이름을 넣어 주세요.', true); return; }
  if (names.length > 10) { toast('사업보고서 원문을 읽기 때문에 한 번에 10곳까지만 됩니다 (DART 하루 조회 한도).', true, 6000); return; }
  ob.running = true; ob.stop = false;
  ob.list = names.map((name) => ({ name, open: names.length === 1, jump: {} }));
  $('#obStart').disabled = true; $('#obStop').disabled = false; $('#obResult').classList.remove('hidden');
  const t0 = Date.now();
  let done = 0;
  const prog = () => { $('#obProg').textContent = `${done}/${names.length}곳 · ${Math.round((Date.now() - t0) / 1000)}초`; };
  obRender(); prog();
  for (const z of ob.list) {
    if (ob.stop) break;
    z.state = '공시 목록과 사업보고서를 읽는 중… (회사마다 5~40초)'; obRender();
    try {
      const c = await bkFind(z.name);
      if (!c) throw new Error('회사를 찾지 못했습니다.');
      z.o = await api('/api/onboard?corp_code=' + c.corp_code);
      z.state = '';
    } catch (e) { z.state = '못함: ' + e.message; }
    done += 1; prog(); obRender();
  }
  $('#obProg').textContent += ob.stop ? ' — 중지됨' : ' — 완료';
  ob.running = false;
  $('#obStart').disabled = false; $('#obStop').disabled = true;
}
function obJumpSay(key, o) {          // ④·⑤·⑥ 탭의 결과 → 결론 한 줄 (그 탭이 쓰는 말과 색 그대로)
  if (key === 'listing') {
    if (!o.supported) return `<span class="muted">${esc(o.why)}</span>`;
    const hot = o.rows.filter((r) => LS_HOT.includes(r.status)).slice(0, 3).map((r) => `${esc(r.name)} <b>${esc(r.value)}</b>`).join(' · ');
    return `${lsPill(lsWorst(o))} 요건 ${o.rows.length}가지 가운데 ${lsCount(o) || '모두 여유'}${hot ? ` — ${hot}` : ''}`;
  }
  if (key === 'funds') {
    const t = o.totals;
    if (!t.n) return '<span class="bkpill">조달 없음</span> 최근 3년 동안 전환사채·신주인수권부사채·교환사채·유상증자로 조달한 것을 찾지 못했습니다.';
    return `${fdPill(o.tone)} 최근 3년 조달 <b>${t.n}건 ${fdEok(t.amount)}</b>${t.left ? ` · 회사가 밝힌 남은 돈 <b>${fdEok(t.left)}</b>` : ''} — ${fdCount(o) || '짚을 점 없음'}`;
  }
  return `${rpPill(o.tone, o.status)} ${rpSay(o)}`;
}
function obJumpBody(key, o, E) {      // 묶음 8 안에 펼칠 내용 — ④ 전부 · ⑤ 결론 + '확인 필요' 알림만 · ⑥ 결론 한 줄
  if (key === 'listing') return o.supported ? `<div class="objumpin">${lsDetail(o, E)}</div>` : `<span class="muted">${esc(o.why)}</span>`;
  if (key !== 'funds') return obJumpSay(key, o);
  const t = o.totals, bad = o.signals.filter((s) => s.tone === 'bad'), warn = o.signals.filter((s) => s.tone === 'warn').length;
  if (!t.n) return obJumpSay(key, o);
  const n = [bad.length ? `확인 필요 알림 ${bad.length}개` : '', warn ? `눈여겨볼 것 알림 ${warn}개` : ''].filter(Boolean).join(' · ');   // 조달 건수가 아니라 알림 개수로 센다
  return `${fdPill(o.tone)} 최근 3년 조달 <b>${t.n}건 ${fdEok(t.amount)}</b>${t.left ? ` · 회사가 밝힌 남은 돈 <b>${fdEok(t.left)}</b>` : ''} — ${n || '짚을 점 없음'}`
    + (bad.length ? `<ul class="fdsig">${bad.map((s) => `<li>${fdPill('bad')} ${esc(s.text)}</li>`).join('')}</ul>` : ' <span class="muted">확인 필요 알림은 없습니다.</span>')
    + (warn ? `<span class="muted">'눈여겨볼 것' 알림과 조달별 표·지출 공시는 ⑤ 탭에서 봅니다.</span>` : '');
}
async function obJump(z, key) {       // 묶음 8의 버튼: 그 탭의 점검을 이 회사 하나에 돌려 결과를 그 자리에 둔다
  if (!z || !z.o || (z.jump[key] && z.jump[key].state === 'run')) return;
  z.jump[key] = { state: 'run' };
  obRender();
  try {
    z.jump[key] = { state: 'ok', o: await api(`${OB_JUMP[key].path}?corp_code=${z.o.corp.corp_code}`) };
  } catch (e) { z.jump[key] = { state: 'err', html: `<span class="warnc">가져오지 못했습니다: ${esc(e.message)}</span>` }; }
  obRender();
}
function obGo(z, key) {               // 그 탭으로 건너가 이 회사를 넣고 점검을 돌린다
  if (!z || !z.o) return;
  const j = OB_JUMP[key];
  if (j.busy()) { toast(`${j.no} ${j.name} 탭이 다른 점검을 하는 중입니다. 끝난 뒤에 다시 눌러 주세요.`, true, 5000); return; }
  showTab(key);
  $(j.input).value = z.name;                             // 넣었던 이름 그대로 — 그 탭도 같은 검색으로 같은 회사를 찾는다
  j.run();
}
function obLi(E, text, ev, tone) {    // evLi와 같은 줄 — 맨 앞 점에 알림 색을 입힌다 (빨강 = 확인 필요, 노랑 = 눈여겨볼 것)
  return evLi(E, text, ev).replace('>', `><span class="obdot${OB_HOT.includes(tone) ? ` ${tone}` : ''}"></span>`);
}
function obTable(E, c) {              // 묶음 안의 표 — 줄마다 맨 끝에 [근거]. 숫자만 든 칸은 오른쪽으로 붙이고, 글이 긴 칸은 넓게 잡는다
  const t = c.table;
  const col = (j) => t.rows.map((r) => String(r[j] == null ? '' : r[j]));
  const num = t.head.map((_, j) => j > 0 && col(j).some((v) => /\d/.test(v)) && col(j).every((v) => /^[-−–△▲()\d.,\s%억조만천백원시간]*$/.test(v)));
  const wide = t.head.map((_, j) => !num[j] && col(j).some((v) => v.length > 16));
  const cls = (j) => (num[j] ? 'n' : `l${wide[j] ? ' wide' : ''}`);
  const twin = (k) => t.rows.filter((r) => r[0] === t.rows[k][0]).length > 1;      // 첫 칸이 같은 줄이 또 있으면 둘째 칸까지 붙여 구분한다
  return `<div class="scroll"><table class="sctable bkser lsrows obrows"><tr>${t.head.map((h, j) => `<th class="${num[j] ? 'n' : 'l'}">${esc(h)}</th>`).join('')}<th></th></tr>`
    + t.rows.map((r, k) => {
      const ev = t.evs[k], say = `${c.name} · ${r[0]}${twin(k) && r[1] && r[1] !== '-' ? ` ${r[1]}` : ''}`;
      return `<tr>${r.map((v, j) => `<td class="${cls(j)}">${esc(v)}</td>`).join('')}<td class="ev">${ev ? evA(E, { t: '근거', rc: ev.rc, marks: ev.marks, say }, ev.t) : ''}</td></tr>`;
    }).join('') + '</table></div>';
}
function obJumpBox(c, z, i) {         // 묶음 8: ④·⑤·⑥ 탭의 결과 — 버튼을 누르기 전에는 그 탭의 점검을 돌리지 않는다
  const label = { listing: '보기', funds: '확인 필요 알림 보기', repay: '결론 보기' };
  const rows = Object.keys(OB_JUMP).filter((key) => document.querySelector(`#tabs .tab[data-tab="${key}"]`)).map((key) => {
    const j = OB_JUMP[key], r = z.jump[key], tab = `<a class="link" href="#${key}" data-go="${key}" data-i="${i}">${j.no} 탭에서 자세히 보기</a>`;
    if (!c.jump[key]) return `<div><b>${j.no} ${j.name}</b> <span class="muted">지금은 코스닥 회사만 점검합니다.</span></div>`;
    if (r && r.state === 'ok') return `<div><b>${j.no} ${j.name}</b> ${tab} ${obJumpBody(key, r.o, ob.evs)}</div>`;
    return `<div><button class="mini" data-jump="${key}" data-i="${i}"${r && r.state === 'run' ? ' disabled' : ''}>${j.no} ${j.name} ${label[key]}</button>`
      + `${!r ? '' : r.state === 'run' ? '<span class="muted">점검하는 중… (5~40초)</span>' : r.html} ${tab}</div>`;
  }).join('');
  return rows ? `<div class="objump"><span class="muted">버튼을 누를 때만 그 탭의 점검을 이 회사에 돌립니다 (공시 원문을 더 읽습니다). ④는 그 탭 내용 전부, ⑤는 '확인 필요' 알림만, ⑥은 결론 한 줄을 여기에 펼칩니다.</span>${rows}</div>` : '';
}
function obDetail(o, z, i) {
  const E = ob.evs, id = (no) => `obc-${i}-${no}`;
  const lines = (xs, evs, tones) => (xs.length ? `<ul class="lswhy oblines">${xs.map((x, k) => obLi(E, x, evs[k], (tones || [])[k])).join('')}</ul>` : '');
  const sig = o.signals.map((s) => `<li>${obPill(s.tone)}<span class="obwhere" data-card="${id(s.card)}" title="누르면 이 상자로 내려갑니다">${esc(s.name)}</span>${esc(s.text)}</li>`).join('');
  const cards = o.cards.map((c) => `<div class="obcard" id="${id(c.no)}">
    <div class="obhead"><b>${esc(c.name)}</b>${obPill(c.tone)}<span class="obsay">${esc(c.say)}</span></div>
    ${c.table ? obTable(E, c) : ''}${lines(c.lines, c.evs, c.tones)}${c.jump ? obJumpBox(c, z, i) : ''}
    ${(c.folds || []).map((f) => `<details class="obfold"><summary>${esc(f.t)}</summary>${obTable(E, { name: c.name, table: f.table })}</details>`).join('')}
    ${c.refs.length ? `<p class="lsrefs"><span class="muted">근거 자료</span> ${c.refs.map((x) => evA(E, { t: x.t, rc: x.rc, say: `${c.name} — ${x.t}` })).join(' ')}</p>` : ''}
    ${c.basis ? `<p class="muted obbasis">읽은 곳: ${esc(c.basis)}</p>` : ''}</div>`).join('');
  const say = o.signals.length ? `먼저 볼 것 <b>${obCount(o)}</b>` : (o.tone === 'na' ? '공시 자료를 받지 못해 요약하지 못했습니다.' : '어느 상자에서도 알림을 찾지 못했습니다.');
  return `<p class="bksay">${say} <span class="muted">${esc(o.corp.market || '')} · ${esc(obRep(o))} · 공시 제목은 최근 ${o.years}년 · 점검일 ${esc(o.asof)}</span></p>
    <div class="obcard" id="${id(0)}"><div class="obhead"><b>회사 기본</b></div>${lines(o.basics.lines, o.basics.evs)}</div>
    ${sig ? `<b>먼저 볼 것</b> <span class="muted">무거운 것부터 · 상자 이름을 누르면 그 상자로 내려갑니다 · '법' = 외부감사법 제11조 ① 6호·11호에 견준 알림, '어림' = 이 화면이 정한 기준</span><ul class="fdsig">${sig}</ul>` : ''}
    ${o.notes.length ? `<b>자료 메모</b><ul>${o.notes.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>` : ''}
    ${cards}
    <details><summary>이 화면이 보지 않는 것</summary><ul>${o.skipped.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></details>
    <details><summary>알림 기준 — '법'과 '어림'</summary><p class="lsrules-say">${esc(o.law.say)}</p></details>
    <p class="lsrefs"><span class="muted">기준이 된 법규 (${esc(o.law.checked)} 원문 확인)</span> ${o.law.refs.map((x) => evA(E, x)).join(' ')}</p>
    <p class="muted">'근거'가 붙은 줄, 표의 '근거', 공시 이름을 누르면 원문 창이 열리고 그 자리에 형광펜이 칠해집니다. ↗ 표시는 바깥 사이트로 나갑니다. 공시에 적힌 것을 모은 화면이며 감사절차를 대신하지 않습니다.</p>`;
}
function obRender() {
  ob.evs = [];
  $('#obTable').innerHTML = '<tr><th class="l">회사</th><th class="l">결과</th><th class="l">먼저 볼 것</th></tr>'
    + ob.list.map((z, i) => {
      if (!z.o) return `<tr><td class="l">${esc(z.name)}</td><td colspan="2" class="l muted">${esc(z.state || '기다리는 중')}</td></tr>`;
      const o = z.o, hot = o.signals.filter((s) => OB_HOT.includes(s.tone));
      return `<tr data-i="${i}" class="bkrow"><td class="l">${z.open ? '▾' : '▸'} <b>${esc(o.corp.corp_name)}</b><small>${esc([o.corp.stock_code, o.corp.market, obRep(o)].filter(Boolean).join(' · '))}</small></td>
        <td class="l">${obPill(o.tone, o.status)}<small>${obCount(o)}</small></td>
        <td class="l lshot fdhot">${hot.slice(0, 3).map((s) => `<span>${obPill(s.tone)} ${esc(s.text.length > 74 ? `${s.text.slice(0, 73)}…` : s.text)}</span>`).join('')
          + (hot.length > 3 ? `<span class="muted">외 ${hot.length - 3}가지</span>` : '') || '<span class="muted">없음</span>'}</td></tr>`
        + (z.open ? `<tr class="bkdetail"><td colspan="3"><div class="bkdin">${obDetail(o, z, i)}</div></td></tr>` : '');
    }).join('');
}
function obCsv() {
  const ok = ob.list.filter((z) => z.o);
  if (!ok.length) { toast('저장할 결과가 없습니다.', true); return; }
  const q = (x) => `"${String(x == null ? '' : x).replace(/"/g, '""')}"`;
  const rcs = (evs) => [...new Set(evs.filter(Boolean).map((x) => x.rc).filter(Boolean))].join(' ');
  const plain = (html) => { const d = document.createElement('div'); d.innerHTML = html; return d.textContent.replace(/\s+/g, ' ').trim(); };
  const tone = (t) => (OB_TONE[t] ? OB_TONE[t][1] : '');
  const lines = [['회사', '종목코드', '시장', '점검일', '상자', '구분', '알림', '내용', '근거 공시 (DART 접수번호)'].map(q).join(',')];
  ok.forEach(({ o, jump }) => {
    const row = (...xs) => lines.push([o.corp.corp_name, o.corp.stock_code, o.corp.market, o.asof, ...xs].map(q).join(','));
    row('전체', '회사 판정', o.status, `${obCount(o) || '알림 없음'} / ${obRep(o)} / 공시 제목은 최근 ${o.years}년`, o.report ? o.report.rc : '');
    o.basics.lines.forEach((x, k) => row('회사 기본', '내용', '', x, rcs([o.basics.evs[k]])));
    o.signals.forEach((s) => row(s.name, '먼저 볼 것', tone(s.tone), s.text, ''));
    o.cards.forEach((c) => {
      const name = c.name;
      row(name, '상자 결론', tone(c.tone), c.say, rcs(c.refs));
      if (c.table) c.table.rows.forEach((r, k) => row(name, '표', '', r.map((v, j) => (j ? `${c.table.head[j]}: ${v}` : v)).join(' / '), rcs([c.table.evs[k]])));
      c.lines.forEach((x, k) => row(name, '내용', tone((c.tones || [])[k]), x, rcs([c.evs[k]])));
      if (c.jump) Object.keys(OB_JUMP).forEach((key) => {
        const r = jump[key];
        if (!r || r.state !== 'ok') return;
        row(name, `${OB_JUMP[key].no} ${OB_JUMP[key].name} 결론`, '', plain(obJumpSay(key, r.o)), '');
        if (key === 'funds') r.o.signals.filter((s) => s.tone === 'bad').forEach((s) => row(name, `${OB_JUMP[key].no} ${OB_JUMP[key].name}`, tone('bad'), s.text, ''));
      });
      (c.folds || []).forEach((f) => f.table.rows.forEach((r, k) => row(name, f.t, '', r.map((v, j) => (j ? `${f.table.head[j]}: ${v}` : v)).join(' / '), rcs([f.table.evs[k]]))));
      if (c.basis) row(name, '읽은 곳', '', c.basis, '');
    });
    o.notes.forEach((s) => row('자료 메모', '', '', s, ''));
    o.skipped.forEach((s) => row('이 화면이 보지 않는 것', '', '', s, ''));
    row('알림 기준', `법규 ${o.law.checked} 원문 확인`, '', `${o.law.say} / ${o.law.refs.map((x) => `${x.t} ${x.url}`).join(' / ')} / 공시에 적힌 것을 모은 것이며 감사절차를 대신하지 않습니다.`, '');
  });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['\uFEFF' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));      // 맨 앞 글자는 엑셀이 한글을 알아보게 하는 표시(BOM)
  a.download = `처음맡는회사요약_${ok[0].o.asof}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

/* ------------------------------------------------------------ 장부 점검: 재무상태표 파생상품 ↔ 공시 자동계산 */
const bk = { list: [], running: false, stop: false, ready: false };
const bkE = (v) => (v == null ? '' : (v / 1e8).toLocaleString('ko-KR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }));
const bkTone = { same: 'good', range: 'warn', gap: 'bad', nobook: 'bad', nocalc: 'bad', part: 'warn' };
/* 보고서가 나왔을 분기말 (분기·반기 45일, 사업보고서 90일) 최근 8개 */
function bkDates() {
  const out = [];
  const now = new Date();
  for (let y = now.getFullYear(); y > now.getFullYear() - 4 && out.length < 8; y -= 1) {
    for (const md of ['12-31', '09-30', '06-30', '03-31']) {
      const d = new Date(`${y}-${md}T00:00:00`);
      if ((now - d) / 864e5 >= (md === '12-31' ? 90 : 46) && out.length < 8) out.push(`${y}-${md}`);
    }
  }
  return out;
}
function bkInit() {
  if (bk.ready) return;
  bk.ready = true;
  $('#bkDate').innerHTML = bkDates().map((d) => `<option>${d}</option>`).join('');
  $('#bkMode').onchange = () => $('#bkManual').classList.toggle('hidden', $('#bkMode').value !== 'manual');
  $('#bkStart').onclick = bkRun;
  $('#bkStop').onclick = () => { bk.stop = true; $('#bkProg').textContent += ' — 중지하는 중…'; };
  $('#bkCsv').onclick = bkCsv;
  $('#bkRecent').onclick = bkRecent;
  $('#bkNames').addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); bkRun(); } });
  $('#bkTable').addEventListener('click', (e) => {
    const open = e.target.closest('[data-open]');
    if (open) { const [i, j] = open.dataset.open.split(',').map(Number); bkOpen(bk.list[i].o, bk.list[i].o.rows[j]); return; }
    const tr = e.target.closest('tr[data-i]');
    if (tr && !e.target.closest('a')) { const z = bk.list[+tr.dataset.i]; z.open = !z.open; bkRender(); }
  });
}
async function bkRecent() {
  $('#bkProg').textContent = '최근 한 달 발행 공시를 찾는 중…';
  try {
    const until = new Date(Date.now() - new Date().getTimezoneOffset() * 6e4);
    const since = new Date(until); since.setMonth(since.getMonth() - 1);
    const iso = (d) => d.toISOString().slice(0, 10);
    const u = await api(`/api/screen/universe?since=${iso(since)}&until=${iso(until)}&kinds=CB,BW,EB`);
    $('#bkNames').value = u.corps.slice(0, 10).map((c) => c.corp_name).join(', ');
    $('#bkProg').textContent = `최근 한 달 발행사 ${u.corps.length}곳 중 최근 10곳을 넣었습니다.`;
  } catch (e) { $('#bkProg').textContent = ''; toast(e.message, true, 6000); }
}
async function bkFind(name) {
  const list = await api('/api/search?q=' + encodeURIComponent(name));
  if (!list.length) {        // 못 찾으면 비슷한 이름을 알리기만 한다 — 고르지 않는다 (넣은 이름 안에 다른 회사 이름이 들어 있을 수 있어서)
    const near = await api('/api/search/near?q=' + encodeURIComponent(name)).catch(() => []);
    throw new Error(near.length
      ? `회사를 찾지 못했습니다 — DART 공시 회사명이 다를 수 있습니다. 비슷한 이름: ${near.map((c) => `${c.corp_name}(${c.stock_code || '비상장'})`).join(', ')}`
      : '회사를 찾지 못했습니다 — DART 공시 회사명이나 종목코드 6자리로 넣어 보세요.');
  }
  return list.find((c) => c.corp_name === name && c.stock_code) || list.find((c) => c.corp_name === name) || list.find((c) => c.stock_code) || list[0];
}
/* 회사의 금리 (웹): 이 PC의 사내 대시보드 → 공개자료 → 기본값. 사내 화면은 서버가 회사별로 고른다 */
async function bkRates(corp, date) {
  if ($('#bkMode').value === 'manual') {
    const rf = num($('#bkRf').value), rd = num($('#bkRd').value);
    if (rf == null || rd == null) throw new Error('Rf·Rd를 숫자로 넣어 주세요.');
    return { rf: Array(16).fill(rf), rd: Array(14).fill(rd), credit: { mode: 'fixed', fallback: 'B+', src: `직접 입력 Rf ${rf}% · Rd ${rd}%` } };
  }
  if (!window.CBR_WEB) return { credit: { mode: 'nice', fallback: 'B+' } };
  const txt = (xs) => xs.map((x) => (x == null ? '' : x));
  try {
    const cr = await firmGet(`/api/credit?corp_code=${corp.corp_code}&company=${encodeURIComponent(corp.corp_name)}&val_date=${date}&private=1`);
    if (cr.asof && cr.code) {
      const code = GRADES.includes(cr.code) ? cr.code : 'CCC+';
      const c = await firmGet(`/api/curves?val_date=${date}&grade=${encodeURIComponent(code)}`);
      return { rf: txt(c.rf), rd: txt(c.rd), credit: { mode: 'fixed', fallback: code, src: `나이스 ${cr.asof['신용등급']} (${cr.asof['평가일자']})` } };
    }
  } catch (e) { /* 사내 대시보드가 없으면 공개자료 */ }
  const r = await api(`/api/public/rates?corp_code=${corp.corp_code}&val_date=${date}`);
  if (r.rf && r.rd) return { rf: r.rf, rd: r.rd, credit: { mode: 'fixed', fallback: r.grade, src: r.src } };
  return { rf: Array(16).fill(3.5), rd: Array(14).fill(12), credit: { mode: 'fixed', fallback: 'B+', note: true, src: '금리를 받지 못해 Rf 3.5% · Rd 12%로 가정' } };
}
async function bkRun() {
  if (bk.running) return;
  const names = [...new Set($('#bkNames').value.split(/[,\n]/).map((s) => s.trim()).filter(Boolean))];
  if (!names.length) { toast('회사 이름을 넣어 주세요.', true); return; }
  if (names.length > 30) { toast('DART 하루 조회 한도 때문에 한 번에 30곳까지만 됩니다.', true, 6000); return; }
  const date = $('#bkDate').value;
  bk.running = true; bk.stop = false;
  bk.list = names.map((name) => ({ name, open: names.length === 1 }));
  $('#bkStart').disabled = true; $('#bkStop').disabled = false; $('#bkResult').classList.remove('hidden');
  const t0 = Date.now();
  let done = 0;
  const prog = () => { $('#bkProg').textContent = `${done}/${names.length}곳 · ${Math.round((Date.now() - t0) / 1000)}초`; };
  bkRender(); prog();
  const queue = bk.list.slice();
  const worker = async () => {
    while (queue.length && !bk.stop) {
      const z = queue.shift();
      z.state = '계산 중…'; bkRender();
      try {
        const c = await bkFind(z.name);
        if (!c) throw new Error('회사를 찾지 못했습니다.');
        const corp = { corp_code: c.corp_code, corp_name: c.corp_name, stock_code: c.stock_code };
        z.o = await api('/api/book/corp', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ corp, upto: date, ...(await bkRates(corp, date)) }) });
        z.state = '';
      } catch (e) { z.state = '못함: ' + e.message; }
      done += 1; prog(); bkRender();
    }
  };
  await Promise.all(Array.from({ length: window.CBR_WEB ? 1 : 2 }, worker));
  $('#bkProg').textContent += bk.stop ? ' — 중지됨' : ' — 완료';
  bk.running = false;
  $('#bkStart').disabled = false; $('#bkStop').disabled = true;
}
const bkGap = (code, g) => (g != null ? `${g > 0 ? '+' : ''}${(g * 100).toFixed(0)}%` : { nobook: '장부 0', nocalc: '계산 0' }[code] || '');
function bkSide(o, k) {
  const c = o.calc, v = o.verdict, has = o.rows.some((r) => r.in_sum);
  const rng = has && c[k + '_hi'] > 0 ? `<small>${bkE(c[k + '_lo'])} ~ ${bkE(c[k + '_hi'])}</small>` : '';
  return `<td><b>${bkE(o[k].cmp)}</b></td><td>${has ? `<b>${bkE(c[k])}</b>${rng}` : '-'}</td><td class="${bkTone[v[k]] || ''}">${has && !o.foreign ? bkGap(v[k], v[k + '_gap']) : ''}</td>`;
}
/* 한 줄 결론 — 무엇이 얼마나 다르고, 무엇을 바꾸면 같아지는지 */
function bkSay(o) {
  const v = o.verdict, c = o.calc, b = o.liab.cmp, d = c.liab - b;
  const head = {
    foreign: '재무상태표가 외화라 비교하지 못했습니다.', nobond: '보고기간 말에 남은 CB·BW·EB가 없습니다.', perp: '남은 사채가 영구채뿐이라 파생상품을 계산하지 않았습니다.',
    fail: '남은 회차를 계산하지 못했습니다. 아래 이유를 보세요.', none: '장부와 계산 모두 파생상품 금액이 거의 없습니다.',
  }[v.code];
  if (head) return head;
  const n = o.whole ? '사채 전체 공정가치' : '파생상품부채';
  let s = `${n}: 재무상태표 <b>${bkE(b)}억</b>, 자동계산 <b>${bkE(c.liab)}억</b>`;
  if (v.liab === 'same') s += ' — 거의 같습니다.';
  else if (v.liab === 'none') s = `매도청구권 자산: 재무상태표 <b>${bkE(o.asset.cmp)}억</b>, 자동계산 <b>${bkE(c.asset)}억</b>.`;
  else if (v.liab === 'nobook') s += ' — 장부에 없는 금액이 계산됩니다. 다른 과목에 들어 있거나 파생을 떼지 않았을 수 있습니다.';
  else if (v.liab === 'nocalc') s += ' — 계산값이 거의 없습니다. 장부에 다른 파생상품이 섞였는지 보세요.';
  else {
    s += ` — 계산이 <b>${bkE(Math.abs(d))}억 ${d > 0 ? '큽니다' : '작습니다'}</b>. `;
    const im = o.implied || {};
    const fits = [];
    if (im.rd != null) fits.push(`할인율을 <b>${im.rd.toFixed(1)}%</b>로 (계산은 ${im.rd0.toFixed(1)}%)`);
    if (im.vol != null) fits.push(`변동성을 <b>${im.vol.toFixed(0)}%</b>로 (계산은 ${im.vol0.toFixed(0)}%)`);
    s += v.liab === 'range' ? '할인율·변동성 가정을 바꾸면 나올 수 있는 차이입니다.' : '할인율 ±5%p와 변동성 범위 안에서는 나오지 않는 차이입니다.';
    if (fits.length) s += ` ${fits.join(' 또는 ')} 두면 장부와 같아집니다.`;
    else if (v.liab === 'gap') s += ' 할인율이나 변동성 하나만 바꿔서는 장부와 같아지지 않으니 잔액·전환가·분류를 확인하세요.';
  }
  return s;
}
function bkDetail(o, i) {
  const pct = (v) => (v == null ? '' : `${(+v).toFixed(2)}%`);
  const rows = o.rows.map((r, j) => `<tr${r.in_sum ? '' : ' class="off"'}>
    <td class="l"><b>${esc(r.name)}</b>${r.rcept_no ? ` <button class="mini" data-open="${i},${j}">회차 리뷰</button>` : ''}</td>
    <td>${bkE(r.balance)}</td><td>${fmt(r.price)}</td><td>${esc(r.maturity || '')}</td><td>${r.in_sum ? pct(r.rd) : ''}</td>
    <td>${r.in_sum ? bkE(r.put) : ''}</td><td>${r.in_sum ? bkE(r.conv) : ''}</td><td>${r.in_sum ? bkE(r.call) : ''}</td>
    <td class="l">${r.in_sum ? `<b>${esc(r.class)}</b> <small>${esc(r.class_why || '')}</small>` : `<span class="muted">${esc(r.status)}</span>`}</td>
    <td>${r.in_sum ? `<b>${bkE(r.liab)}</b>` : ''}</td><td>${bkE(r.book_liab)}</td></tr>`).join('');
  const a = o.assume || {}, m = o.market || {};
  const rg = (x) => (x ? (x[0] === x[1] ? `${x[0]}%` : `${x[0]}~${x[1]}%`) : '-');
  const src = [...new Set(o.rows.filter((r) => r.in_sum).map((r) => r.grade_src))].join(' / ');
  const tbl = `<table class="res"><tr><th></th><th>회사 주석</th><th>이 계산</th></tr>
    <tr><td>변동성</td><td>${rg(a['변동성'])}</td><td>${m.vol ? `${(m.vol * 100).toFixed(1)}% <small>(${esc(m.price_date)} 주가 ${fmt(m.S)}원, 최근 1년)</small>` : esc(m.error || '-')}</td></tr>
    <tr><td>할인율</td><td>${rg(a['할인율'])}</td><td>${esc(src) || '-'}</td></tr></table>`;
  const brk = (o.liab.rows || []).length ? `<details><summary>장부 파생상품부채 내역 (주석)</summary><table class="res">${o.liab.rows.map((r) => `<tr><td>${esc(r.label)}</td><td>${bkE(r.amount)}억</td></tr>`).join('')}</table></details>` : '';
  const alt = o.rows.some((r) => r.in_sum) ? `<p class="muted">분류를 바꿔 보면 — 조기상환권(풋)만: <b>${bkE(o.calc.put_only)}억</b> · 전환권까지 모두 부채: <b>${bkE(o.calc.with_conv)}억</b>${o.calc.liab_note != null ? ` · 회사 주석 변동성을 쓰면: <b>${bkE(o.calc.liab_note)}억</b>` : ''}</p>` : '';
  return `<p class="bksay">${bkSay(o)}</p>
    ${o.rows.length ? `<div class="scroll"><table class="sctable bkser"><tr><th class="l">회차</th><th>잔액(억)</th><th>전환가</th><th>만기</th><th>할인율</th><th>풋</th><th>전환권</th><th>콜</th><th class="l">전환권 분류와 근거</th><th>부채 계산(억)</th><th>주석 장부(억)</th></tr>${rows}</table></div>` : ''}
    ${o.why.length ? `<b>확인할 점</b><ul>${o.why.map((w) => `<li>${esc(w)}</li>`).join('')}</ul>` : ''}${alt}${tbl}${brk}
    <p><a class="link" target="_blank" rel="noopener" href="https://dart.fss.or.kr/dsaf001/main.do?rcpNo=${o.report.rcept_no}">${esc(o.report.report_nm)} 원문 (DART) ↗</a></p>`;
}
function bkRender() {
  $('#bkTable').innerHTML = `<tr><th class="l" rowspan="2">회사 · 보고서</th><th colspan="3">파생상품부채 (억원)</th><th colspan="3">매도청구권 자산 (억원)</th><th class="l" rowspan="2">결과</th></tr>
    <tr><th>재무상태표</th><th>자동계산</th><th>차이</th><th>재무상태표</th><th>자동계산</th><th>차이</th></tr>`
    + bk.list.map((z, i) => {
      if (!z.o) return `<tr><td class="l">${esc(z.name)}</td><td colspan="7" class="l muted">${esc(z.state || '기다리는 중')}</td></tr>`;
      const o = z.o, v = o.verdict;
      return `<tr data-i="${i}" class="bkrow"><td class="l">${z.open ? '▾' : '▸'} <b>${esc(o.corp.corp_name)}</b><small>${esc(o.period)} · ${esc(o.scope)}</small></td>
        ${bkSide(o, 'liab')}${bkSide(o, 'asset')}<td class="l"><span class="bkpill ${bkTone[v.code] || ''}">${esc(v.text)}</span></td></tr>`
        + (z.open ? `<tr class="bkdetail"><td colspan="8"><div class="bkdin">${bkDetail(o, i)}</div></td></tr>` : '');
    }).join('');
}
function bkCsv() {
  const ok = bk.list.filter((z) => z.o);
  if (!ok.length) { toast('저장할 결과가 없습니다.', true); return; }
  const q = (x) => `"${String(x == null ? '' : x).replace(/<[^>]+>/g, '').replace(/"/g, '""')}"`;
  const n = (x) => (x == null ? '' : Math.round(x));
  const lines = [['회사', '기준일', '장부 파생상품부채(원)', '계산 파생상품부채(원)', '계산 하한', '계산 상한', '장부 파생상품자산(원)', '계산 매도청구권(원)', '결과', '설명', '확인할 점'].map(q).join(',')]
    .concat(ok.map(({ o }) => [o.corp.corp_name, o.period, n(o.liab.cmp), n(o.calc.liab), n(o.calc.liab_lo), n(o.calc.liab_hi), n(o.asset.cmp), n(o.calc.asset), o.verdict.text, bkSay(o), o.why.join(' / ')].map(q).join(',')));
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));
  a.download = `장부점검_${$('#bkDate').value}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
async function bkOpen(o, r) {
  showTab('review');
  $('#val_date').value = o.period;
  await pickCorp(o.corp);
  const it = (st.issues || []).find((x) => x.rcept_no === r.rcept_no) || (st.issues || []).find((x) => x.kind === r.kind && String(x.bd_tm).replace(/\D/g, '') === r.seq);
  if (!it) { toast('회차 목록에서 이 회차를 찾지 못했습니다. 목록에서 직접 고르세요.', true); return; }
  const card = [...document.querySelectorAll('#issueList .issue')][st.issues.indexOf(it)];
  if (card) card.classList.add('on');
  loadIssue(it);
}

/* ------------------------------------------------------------ 딜 스크리닝 */
const sc = { rows: [], sort: { key: 'issue_value_pct', dir: -1 }, running: false, stop: false, ready: false, ras: null };
const SC_COLS = [
  ['corp_name', '회사', 'l'], ['tm', '상품·회차', 'l'], ['status', '상태', 'st'],
  ['issue_date', '발행일', 'd'], ['maturity', '만기', 'd'], ['face', '잔액(억)', 'eok'], ['private', '사모', 'l'],
  ['conv_price', '전환가', 'n0'], ['S', '주가', 'n0'], ['par', '패리티', 'p1'], ['sigma', '변동성', 'v'],
  ['ytm', 'YTM', 'r'], ['ytp', 'YTP', 'r'], ['refix', '리픽싱', 'l'], ['call_ratio', 'Call', 'r0'], ['grade', '신용 가정', 'l'], ['grade_src', '할인율 근거', 'nt'],
  ['value_pct', '이론가치', 'p1'], ['bond_pct', '일반사채', 'p1'], ['opt_pct', '옵션', 'p1'],
  ['issue_value_pct', '발행시점 이론가치', 'up'], ['implied_spread', '내재 스프레드', 'sp'], ['grade_spread', '등급 스프레드', 'sp'],
  ['spread_gap', '차이', 'gap'], ['book_deriv', '장부 파생', 'eok1'], ['calc_deriv', '재계산 파생', 'eok1'], ['book_gap', '장부 차이', 'bg'],
  ['note', '비고', 'nt'],
];
function scDerive(r) {
  r.tm = `${r.kind || ''} ${r.kind === 'RCPS' || r.kind === 'CPS' ? (r.bd_tm || '') : (r.bd_tm ? r.bd_tm + '회' : '')}`;
  r.par = r.parity != null ? r.parity : r.issue_parity;
  r.opt_pct = [r.conv_pct, r.put_pct, r.call_pct].some((x) => x != null) ? (r.conv_pct || 0) + (r.put_pct || 0) + (r.call_pct || 0) : null;
  r.spread_gap = r.implied_spread != null && r.grade_spread != null ? r.implied_spread - r.grade_spread : null;
  // 이상치: 주가 시계열 단절(병합·감자·거래정지)이나 조건 파싱 오류가 의심되는 값 — 순위를 왜곡하므로 기본으로 뺀다
  const why = [];
  if (r.sigma != null && r.sigma > 1.5) why.push(`변동성 ${(r.sigma * 100).toFixed(0)}%`);
  if (r.par != null && (r.par > 300 || r.par < 10)) why.push(`패리티 ${r.par.toFixed(0)}`);
  if (r.issue_value_pct != null && r.issue_value_pct > 300) why.push(`발행시점 이론가치 ${r.issue_value_pct.toFixed(0)}`);
  r.outlier = why.length ? why.join('·') : '';
  if (r.outlier) r.notes = [`⚠ 이상치 확인 (${r.outlier}) — 주가 시계열 병합·감자·거래정지 또는 전환가 파싱 확인`, ...(r.notes || [])];
  r.note = (r.notes || []).join(' / ');
  if (r.status === 'ok') r.status = '';
  if (r.outlier && !r.status) r.status = '이상치 확인';
  return r;
}
function scCell(r, [k, , t]) {
  const v = r[k];
  const n = (x, d) => (x == null || x === '' ? '' : (+x).toLocaleString('ko-KR', { minimumFractionDigits: d, maximumFractionDigits: d }));
  switch (t) {
    case 'l': return `<td class="l">${esc(v == null ? '' : String(v))}</td>`;
    case 'st': return `<td class="st">${esc(v || '')}</td>`;
    case 'nt': return `<td class="nt">${esc(v || '')}</td>`;
    case 'd': return `<td>${esc(v || '')}</td>`;
    case 'eok': return `<td>${v == null ? '' : n(v / 1e8, 0)}</td>`;
    case 'eok1': return `<td>${v == null ? '' : n(v / 1e8, 1)}</td>`;
    case 'bg': return `<td class="${v == null ? '' : Math.abs(v) > 20 ? 'dn' : 'up'}">${v == null ? '' : (v > 0 ? '+' : '') + n(v, 1) + '%'}</td>`;
    case 'n0': return `<td>${n(v, 0)}</td>`;
    case 'p1': return `<td>${n(v, 1)}</td>`;
    case 'v': return `<td>${v == null ? '' : n(v * 100, 1) + '%'}</td>`;
    case 'r': return `<td>${v == null ? '' : n(v * 100, 2) + '%'}</td>`;
    case 'r0': return `<td>${v == null ? '' : n(v * 100, 0) + '%'}</td>`;
    case 'up': return `<td class="${v == null ? '' : v >= 100 ? 'up' : 'dn'}">${n(v, 1)}</td>`;
    case 'sp': return `<td>${v == null ? '' : n(v, 2) + '%p'}</td>`;
    case 'gap': return `<td class="${v == null ? '' : v > 0 ? 'up' : 'dn'}">${v == null ? '' : (v > 0 ? '+' : '') + n(v, 2) + '%p'}</td>`;
    default: return `<td>${esc(v == null ? '' : String(v))}</td>`;
  }
}
function scRender() {
  const flt = $('#scFilter').value.trim();
  const only = $('#scOnlyOk').checked;
  const noOut = $('#scNoOutlier').checked;
  let rows = sc.rows.filter((r) => (!only || !r.status || r.status === '발행 예정' || r.status === '이상치 확인')
    && (!noOut || !r.outlier) && (!flt || (r.corp_name || '').includes(flt)));
  const { key, dir } = sc.sort;
  rows = rows.slice().sort((a, b) => {
    const x = a[key], y = b[key];
    if (x == null && y == null) return 0;
    if (x == null) return 1;
    if (y == null) return -1;
    return (typeof x === 'number' ? x - y : String(x).localeCompare(String(y), 'ko')) * dir;
  });
  sc.view = rows;
  $('#scTable').innerHTML = `<tr>${SC_COLS.map(([k, lab, t]) => `<th data-k="${k}" class="${['l', 'st', 'nt'].includes(t) ? 'l' : ''}${k === key ? ' sorted' : ''}">${lab}${k === key ? (dir > 0 ? ' ▲' : ' ▼') : ''}</th>`).join('')}</tr>`
    + rows.map((r, i) => `<tr data-i="${i}">${SC_COLS.map((c) => scCell(r, c)).join('')}</tr>`).join('');
  $('#scCount').textContent = `${rows.length}건 표시 · 전체 ${sc.rows.length}건`;
}
function scInit() {
  if (sc.ready) return;
  sc.ready = true;
  $('#scVd').value = new Date(Date.now() - new Date().getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
  $('#scGrade').innerHTML = GRADES.map((g) => `<option ${g === 'B+' ? 'selected' : ''}>${g}</option>`).join('');
  if (window.CBR_WEB) {
    $('#scNiceWrap').classList.add('hidden');
    $('#scCurves').classList.remove('hidden');
    try { const c = JSON.parse(localStorage.getItem('curves') || '{}'); $('#scRf').value = c.rf || ''; $('#scRd').value = c.rd || ''; } catch (e) { /* 무시 */ }
  }
  $('#scStart').onclick = scRun;
  $('#scStop').onclick = () => { sc.stop = true; $('#scProg').textContent += ' — 중지하는 중…'; };
  $('#scCsv').onclick = scCsv;
  $('#scFilter').addEventListener('input', scRender);
  $('#scOnlyOk').addEventListener('change', scRender);
  $('#scNoOutlier').addEventListener('change', scRender);
  $('#scTable').addEventListener('click', (e) => {
    const th = e.target.closest('th');
    if (th) { const k = th.dataset.k; sc.sort = { key: k, dir: sc.sort.key === k ? -sc.sort.dir : (['corp_name', 'tm', 'status', 'grade', 'note', 'private', 'refix'].includes(k) ? 1 : -1) }; scRender(); return; }
    const tr = e.target.closest('tr[data-i]');
    if (tr) scOpen(sc.view[+tr.dataset.i]);
  });
  scRender();
}
const scSplit = (id) => $(id).value.trim().split(/[\s,]+/).filter(Boolean).map(Number);
async function scRun() {
  if (sc.running) return;
  const vd = $('#scVd').value;
  const kinds = [...document.querySelectorAll('.scKind:checked')].map((x) => x.value);
  if (!vd || !kinds.length) { toast('평가기준일과 상품을 고르세요.', true); return; }
  const since = new Date(vd); since.setMonth(since.getMonth() - Number($('#scMonths').value));
  const sinceS = since.toISOString().slice(0, 10);
  const base = { val_date: vd, since: sinceS, kinds, at_issue: $('#scIssue').checked, book: $('#scBook').checked,
    credit: { mode: !window.CBR_WEB && $('#scNice').checked ? 'nice' : 'fixed', fallback: $('#scGrade').value, company: $('#scCompany').checked } };
  if (window.CBR_WEB) {
    base.rf = scSplit('#scRf'); base.rd = scSplit('#scRd');
    if (base.rf.length < 2 || base.rd.length < 2) {       // 비어 있으면 공개자료로 채운다
      try {
        const r = await api(`/api/public/rates?val_date=${vd}&grade=${encodeURIComponent($('#scGrade').value)}`);
        if (r.rf) { base.rf = r.rf; base.rd = r.rd; $('#scRf').value = r.rf.join('\t'); $('#scRd').value = r.rd.join('\t'); }
      } catch (e) { /* 아래에서 안내 */ }
    }
    if (base.rf.length < 2 || base.rd.length < 2) { toast('외부 웹은 Rf·Rd 곡선을 붙여넣어야 합니다 (신용 가정 등급의 곡선).', true, 6000); return; }
  }
  sc.running = true; sc.stop = false; sc.rows = [];
  $('#scStart').disabled = true; $('#scStop').disabled = false;
  $('#scProg').textContent = `${sinceS} ~ ${vd} 발행결정 공시 목록을 받는 중…`;
  scRender();
  const t0 = Date.now();
  try {
    const u = await api(`/api/screen/universe?since=${sinceS}&until=${vd}&kinds=${kinds.join(',')}`);
    const queue = u.corps.slice();
    let done = 0;
    const total = queue.length;
    const prog = () => { $('#scProg').textContent = `${done}/${total}개 회사 (공시 ${u.n_filings}건) · ${Math.round((Date.now() - t0) / 1000)}초`; };
    prog();
    const worker = async () => {
      while (queue.length && !sc.stop) {
        const corp = queue.shift();
        try {
          const rows = await api('/api/screen/corp', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ ...base, corp }) });
          rows.forEach((r) => sc.rows.push(scDerive(r)));
        } catch (e) {
          sc.rows.push(scDerive({ corp_name: corp.corp_name, corp_code: corp.corp_code, status: '평가 불가: ' + e.message, notes: [] }));
        }
        done += 1; prog(); scRender();
      }
    };
    await Promise.all(Array.from({ length: window.CBR_WEB ? 1 : 3 }, worker));
    $('#scProg').textContent += sc.stop ? ' — 중지됨' : ' — 완료';
    const coll = new Set(sc.rows.filter((r) => (r.grade_src || '').includes('수집 중')).map((r) => r.corp_code)).size;
    if (coll) $('#scProg').textContent += ` · 나이스 수집 중 ${coll}곳 — 3분쯤 뒤 다시 [스크리닝 시작]을 누르면 그 회사만 다시 평가합니다`;
  } catch (e) { toast(e.message, true, 8000); $('#scProg').textContent = ''; }
  sc.running = false;
  $('#scStart').disabled = false; $('#scStop').disabled = true;
}
function scCsv() {
  if (!sc.view || !sc.view.length) { toast('저장할 결과가 없습니다.', true); return; }
  const raw = (r, k) => (r[k] == null ? '' : String(r[k]).replace(/"/g, '""'));
  const lines = [SC_COLS.map(([, lab]) => lab).join(',')].concat(sc.view.map((r) => SC_COLS.map(([k]) => `"${raw(r, k)}"`).join(',')));
  const blob = new Blob(['\ufeff' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `딜스크리닝_${$('#scVd').value}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}
async function scOpen(r) {
  if (!r || !r.corp_code) return;
  showTab('review');
  $('#val_date').value = $('#scVd').value || $('#val_date').value;
  await pickCorp({ corp_code: r.corp_code, corp_name: r.corp_name, stock_code: r.stock_code });
  const it = (st.issues || []).find((x) => x.rcept_no === r.rcept_no && (r.key ? x.key === r.key : true))
    || (st.issues || []).find((x) => x.kind === r.kind && String(x.bd_tm) === String(r.bd_tm));
  if (!it) { toast('회차 목록에서 이 회차를 찾지 못했습니다. 목록에서 직접 고르세요.', true); return; }
  const card = [...document.querySelectorAll('#issueList .issue')][st.issues.indexOf(it)];
  if (card) card.classList.add('on');
  loadIssue(it);
}

/* ------------------------------------------------------------ 상품별 화면 (CB·RCPS·SO) */
const isSO = () => st.issue && st.issue.kind === 'SO';
const isOpt = () => st.issue && st.issue.kind === 'OPT';
const optLike = () => isSO() || isOpt();
const unlisted = () => !st.corp || !st.corp.stock_code;
function measureDate() {
  // 주식결제형 SO는 부여일에 측정 (재측정 없음), 그 밖에는 평가기준일
  if (isSO() && (st.fields['결제방식'] || {}).value !== '현금결제형') return (st.fields['부여일'] || {}).value || $('#val_date').value;
  return $('#val_date').value;
}
function applyKindLayout(it, prevKind) {
  const so = it.kind === 'SO';
  $('#peerBox').classList.toggle('hidden', !unlisted());
  $('#bookCard').classList.toggle('hidden', so || it.kind === 'OPT');
  $('#bookBox').innerHTML = ''; $('#bookTag').textContent = '';
  $('#soNote').classList.toggle('hidden', !(so || it.kind === 'OPT'));
  if (it.kind === 'OPT') {
    $('#soNote').textContent = '풋·콜옵션: 행사가·이율·기산일·행사기간·수량을 계약서로 넣으세요. Temp SO 시트처럼 Put은 Rd, Call은 Rf로 할인합니다 (SO후속 — 할인 칸에서 바꿀 수 있음). '
      + '비상장이면 평가기준일 주가·변동성을 직접 넣거나 유사기업으로 계산하세요.';
  }
  if (so) {
    $('#soNote').textContent = `측정일 ${measureDate()} — ${((st.fields['결제방식'] || {}).value || '주식결제형')}. `
      + '주가·변동성·Rf 칸에는 주석의 회사 가정이 들어가 있습니다 (회사 공정가치 재현용). 고쳐서 민감도를 볼 수 있습니다.';
    // 곡선은 CB용으로 기억해 둔 값을 보관해 두고 SO 가정을 넣는다
    if (prevKind !== 'SO' && !st.savedCurves) st.savedCurves = { rf: $('#rf').value, rd: $('#rd').value };
    const f = (k) => (st.fields[k] || {}).value;
    if (f('회사S') != null) $('#S').value = f('회사S');
    if (f('회사변동성') != null) $('#sigma').value = (+f('회사변동성')).toFixed(4);
    $('#rf').value = ''; $('#rd').value = '';
    if (f('회사Rf') != null) { $('#rf').value = String(+(f('회사Rf') * 100).toFixed(4)); $('#rd').value = ''; }
    st.market = { S: num($('#S').value), sigma: num($('#sigma').value), source: '주석(회사 평가 가정)' };
    $('#mktSrc').textContent = '주석(회사 평가 가정)';
    $('#marketNote').textContent = '주식선택권: 주석의 기초자산 가격·변동성을 넣었습니다. 상장사는 [주가·변동성 다시 불러오기]로 부여일 주가를 받을 수 있습니다.';
    curveCount(false);
  } else if (prevKind === 'SO' && st.savedCurves) {
    $('#rf').value = st.savedCurves.rf; $('#rd').value = st.savedCurves.rd; curveCount(false);
    st.savedCurves = null;
  }
}

/* ------------------------------------------------------------ 평가기준일 기준 시장자료 자동 수집 */
async function autoMarketData() {
  if (isSO()) {                                   // SO: 회사 가정을 이미 넣었다. 상장사이고 주가가 비었으면 부여일 주가를 받는다
    if (!unlisted() && !num($('#S').value)) await loadMarket();
    toast('주식선택권 조건과 회사 평가 가정을 채웠습니다. [평가 계산]으로 회사 공정가치와 대조하세요.');
    return;
  }
  const me = st.rateFor;
  await Promise.allSettled([loadMarket(), loadCredit()]);
  if (me !== st.rateFor) return;                  // 그사이 다른 회사로 바꿈
  await loadCurves();
  toast('자동 입력 완료. 입력칸을 누르면 원문 근거가 형광펜으로 표시됩니다.');
}

/* 신용등급·할인율은 ‘회사 · 평가기준일 · 사모/공모’ 하나에만 쓴다.
 * 하나라도 바뀌면 칸을 비우고 새로 받은 값만 채운다 — 이전 회사 값으로 평가되는 일이 없게. */
function clearCurves() {
  if (!$('#rf').value && !$('#rd').value) return;
  $('#rf').value = ''; $('#rd').value = '';
  curveCount(false);
  markStale();
}
function checkRates() {
  const o = st.rateFor, k = { corp: st.corp.corp_code, vd: $('#val_date').value, pl: $('#placement').value };
  if (o && o.corp === k.corp && o.vd === k.vd && o.pl === k.pl) return;
  if (!o || o.corp !== k.corp || o.pl !== k.pl) {
    st.gradeManual = false;
    $('#credit_grade').value = '';
    $('#niceBox').innerHTML = '';
    st.credit = null; st.city = null; st.pub = null;
  }
  st.rateFor = k; st.curveManual = false; st.savedCurves = null;
  clearCurves();
  $('#curveNote').textContent = '';
  let c = {};
  try { c = JSON.parse(localStorage.getItem('curves') || '{}'); } catch (e) { /* 무시 */ }
  if (!o && c.manual && c.corp === k.corp && c.vd === k.vd && c.pl === k.pl) {     // 새로고침 전에 이 회사에 직접 넣은 값
    $('#rf').value = c.rf || ''; $('#rd').value = c.rd || '';
    st.curveManual = true;
    if (c.gradeManual && c.grade) { setGrade(c.grade); st.gradeManual = true; }
    curveCount(false);
  }
}
const KEEP_NOTE = ' 직접 넣은 Rf·Rd는 그대로 두었습니다.';

async function loadCredit() {
  const box = $('#niceBox');
  const me = st.rateFor, seq = st.creditSeq = (st.creditSeq || 0) + 1;
  const late = () => me !== st.rateFor || seq !== st.creditSeq;
  st.pub = null;
  if (!st.gradeManual) $('#credit_grade').value = '';
  box.innerHTML = '<span class="muted">나이스 신용등급 조회 중…' + (window.CBR_WEB ? ' (브라우저가 이 기기·로컬 네트워크 연결을 물으면 [허용]을 눌러 주세요)' : '') + '</span>';
  try {
    const priv = $('#placement').value;
    const r = await firmGet(`/api/credit?corp_code=${st.corp.corp_code}&company=${encodeURIComponent(st.corp.corp_name)}&val_date=${$('#val_date').value}&private=${priv}`);
    if (late()) return;
    if (window.CBR_WEB && !r.asof) throw new Error(r.collecting ? r.message : '나이스에 평가기준일 이전 등급이 없습니다.');
    st.credit = r; st.city = r.city;
    if (r.collecting) {
      box.innerHTML = `<span class="warnc">${esc(r.message)} 그동안 등급과 Rd는 비워 둡니다 — 3분 뒤 [등급·곡선 다시 불러오기]를 누르세요.</span>`;
      return;
    }
    const asof = r.asof || {};
    box.innerHTML = `<div class="muted">나이스 기업신용등급 (법인 RAS 서버 · 소재 ${esc(r.city || '-')}) — 평가기준일 이전 최신 등급을 곡선에 씁니다</div>
      <div class="scroll"><table><tr><th>평가일자</th><th>등급</th><th>기업명</th></tr>
      ${r.rows.map((x) => `<tr class="${x === r.rows.find((y) => y['평가일자'] === asof['평가일자'] && y['신용등급'] === asof['신용등급']) ? 'asof' : ''}">
        <td>${esc(x['평가일자'])}</td><td>${esc(x['신용등급'])}</td><td>${esc(x['기업명실제'] || x['기업명'])}</td></tr>`).join('')}</table></div>`;
    fillGradeOptions(r.code);
    if (!st.gradeManual && r.code && setGrade(r.code)) {
      box.insertAdjacentHTML('beforeend', `<div class="warnc">${esc(r.code)} 곡선이 없어 곡선이 있는 가장 낮은 등급(CCC+)으로 맞췄습니다.</div>`);
    }
    if (!r.asof) box.insertAdjacentHTML('beforeend', '<div class="warnc">평가기준일 이전 등급이 없습니다. 곡선 등급코드를 직접 넣어 주세요.</div>');
    else {
      const age = (new Date($('#val_date').value) - new Date(r.asof['평가일자'])) / (365.25 * 864e5);
      if (age > 1.5) box.insertAdjacentHTML('beforeend', `<div class="warnc">평가기준일 기준 최신 등급이 ${age.toFixed(1)}년 전(${esc(r.asof['평가일자'])}) 것입니다. 재무 상태·다른 평가로 등급을 판단해 곡선 등급코드를 직접 정하세요 (KICPA 3.7).</div>`);
    }
  } catch (e) {
    if (late()) return;
    if (window.CBR_WEB) { await publicCredit(box, e.message, late); return; }
    box.innerHTML = `<span class="warnc">나이스 등급을 불러오지 못했습니다: ${esc(e.message)} — 법인 서버(사내망) 연결을 확인하거나 등급코드를 직접 넣으세요.</span>`;
  }
}

/* 웹에서 사내 대시보드가 없을 때: 정기보고서에 적힌 신용등급 */
async function publicCredit(box, why, late) {
  box.innerHTML = '<span class="muted">공개자료(정기보고서 신용등급)에서 찾는 중…</span>';
  try {
    const r = await api(`/api/public/rates?corp_code=${st.corp.corp_code}&val_date=${$('#val_date').value}`);
    if (late()) return;
    st.pub = r;
    fillGradeOptions();
    if (!st.gradeManual) setGrade(r.grade);
    const n = r.note_rd;
    box.innerHTML = `<div class="warnc">${esc(why)} 그래서 공개자료로 근사합니다 — Temp 곡선(나이스)과 값이 다릅니다.</div>
      <div>${r.rating ? `신용등급 <b>${esc(r.rating.grade)}</b> <span class="muted">(${esc(r.rating.date)} ${esc(r.rating.agency)}, ${esc(r.report.report_nm)})</span>` : `<b>${esc(r.why)}</b>`}
      ${n ? ` · 회사 주석 할인율 <b>${n[0] === n[1] ? n[0] : n[0] + '~' + n[1]}%</b>` : ''}</div>`;
  } catch (e) {
    if (late()) return;
    box.innerHTML = `<span class="warnc">${esc(why)} 공개자료에서도 찾지 못했습니다: ${esc(e.message)} — 등급을 고르거나 Rf·Rd를 붙여넣으세요.</span>`;
  }
}
async function publicCurves(grade, note, late) {
  try {
    if (!grade) throw new Error('신용등급을 정하지 못했습니다.');
    const r = st.pub && st.pub.rf && st.pub.grade === grade ? st.pub
      : await api(`/api/public/rates?val_date=${$('#val_date').value}&grade=${encodeURIComponent(grade)}`);
    if (late()) return;
    if (!r.rf) throw new Error(r.error || '금리를 받지 못했습니다.');
    $('#rf').value = r.rf.join('\t'); $('#rd').value = r.rd.join('\t');
    curveCount();
    note.innerHTML = `${esc(r.src)}. <span class="warnc">근사값입니다</span> — BBB- 아래 등급은 한 단계마다 1.5%p를 더한 가정이고 3년물 스프레드를 모든 만기에 씁니다. Temp와 똑같이 맞추려면 DW의 DV~EK·EM~EZ를 붙여넣으세요.`;
    markStale();
  } catch (e) {
    if (late()) return;
    note.innerHTML = `<span class="warnc">할인율을 자동으로 받지 못했습니다.</span> ${esc(e.message)} 내 PC 대시보드를 켜고 다시 불러오거나, Temp DW의 DV~EK·EM~EZ를 붙여넣으세요.`
      + (st.curveManual ? KEEP_NOTE : ' 이전 값으로 평가되지 않게 칸을 비웠습니다.');
  }
}

async function loadCurves() {
  const grade = $('#credit_grade').value.trim();
  const note = $('#curveNote');
  const me = st.rateFor, seq = st.curveSeq = (st.curveSeq || 0) + 1;
  const late = () => me !== st.rateFor || seq !== st.curveSeq;
  if (window.CBR_WEB && st.curveManual) {
    note.innerHTML = '직접 넣은 Rf·Rd를 쓰는 중입니다. 자동 값으로 바꾸려면 [등급·곡선 다시 불러오기]를 누르세요.';
    return;
  }
  if (!st.curveManual) clearCurves();              // 새 값을 받았을 때만 채운다
  note.textContent = '할인율 곡선 조회 중…';
  if (window.CBR_WEB && st.pub) { await publicCurves(grade, note, late); return; }
  try {
    const r = await firmGet(`/api/curves?val_date=${$('#val_date').value}&grade=${encodeURIComponent(grade)}`);
    if (late()) return;
    $('#rf').value = r.rf.map((x) => (x == null ? '' : x)).join('\t');
    $('#rd').value = r.rd ? r.rd.map((x) => (x == null ? '' : x)).join('\t') : '';
    st.curveManual = false;
    curveCount();
    note.textContent = `${window.CBR_WEB ? '이 PC의 사내 대시보드 — ' : ''}법인 RAS 서버 (엑셀 매크로와 같은 곡선) · 국고채 ${r.rf_date}` + (r.rd ? ` · ${grade} ${r.rd_date} (${(r.rd_query || {})['구분'] || ''})` : ' · 등급코드가 없어 Rd는 비워 두었습니다')
      + '. 3개월 이표 YTM으로 보고 zero 금리로 부트스트랩합니다.';
    markStale();
  } catch (e) {
    if (late()) return;
    if (window.CBR_WEB) { await publicCurves(grade, note, late); return; }
    note.innerHTML = `<span class="warnc">곡선을 불러오지 못했습니다: ${esc(e.message)}</span> — 사외라면 Temp DW의 DV~EK·EM~EZ를 붙여넣으세요.`
      + (st.curveManual ? KEEP_NOTE : ' 이전 값으로 평가되지 않게 칸을 비웠습니다.');
  }
}

/* ------------------------------------------------------------ 새 공시 감시 (DART는 접수 즉시 목록에 올라온다) */
function startWatch() {
  clearInterval(st.watch);
  $('#newBanner').classList.add('hidden');
  st.watch = setInterval(checkNew, 5 * 60 * 1000);
}
async function checkNew() {
  if (!st.corp || !st.seen) return;
  try {
    const list = await api(`/api/latest?corp_code=${st.corp.corp_code}`);
    const fresh = list.filter((d) => !st.seen.has(d.rcept_no));
    if (!fresh.length) return;
    fresh.forEach((d) => { st.disc[d.rcept_no] = d; });
    const b = $('#newBanner');
    b.innerHTML = `<b>새 공시 ${fresh.length}건</b><ul>${fresh.slice(0, 5).map((d) => `<li>${esc(d.date)} ${esc(d.report_nm)}</li>`).join('')}</ul>
      <button class="primary" id="btnReload">반영해서 다시 불러오기</button> <button id="btnDismiss">닫기</button>`;
    b.classList.remove('hidden');
    $('#btnReload').onclick = async () => { b.classList.add('hidden'); await loadIssue(st.issue, true); };
    $('#btnDismiss').onclick = () => { fresh.forEach((d) => st.seen.add(d.rcept_no)); b.classList.add('hidden'); };
    toast(`${st.corp.corp_name} 새 공시 ${fresh.length}건이 올라왔습니다.`, false, 8000);
  } catch (e) { /* 다음 주기에 다시 */ }
}

/* ------------------------------------------------------------ 3. 입력칸 */
function shown(type, v) {
  if (v == null) return '';
  if (type === 'pct') return +(Number(v) * 100).toFixed(4);
  if (type === 'money') return fmt(v, Number.isInteger(Number(v)) ? 0 : 2);
  if (type === 'num' && v !== '' && isFinite(v) && !Number.isInteger(Number(v))) return +Number(v).toFixed(6);   // 12/7 등: 값은 그대로, 표시만 6자리
  return v;
}
function parsed(type, s) {
  if (type === 'pct') { const n = num(s); return n == null ? null : n / 100; }
  if (type === 'money' || type === 'num' || type === 'ratio') return num(s);
  return s === '' ? null : s;
}

function renderFields() {
  const host = $('#fieldCards');
  host.innerHTML = '';
  const word = KIND_WORD[st.issue.kind] || '전환';
  groupsFor(st.issue.kind).forEach((g) => {
    const card = document.createElement('div');
    card.className = 'card';
    card.innerHTML = `<div class="cardhead"><span class="kicker">${g.k}</span>${esc(g.title.replace('전환', word))}</div>`;
    g.rows.forEach(([key, label, type, col]) => {
      const f = st.fields[key] || { value: null, evidence: [], conf: 'none' };
      st.fields[key] = f;
      const row = document.createElement('div');
      row.className = 'frow'; row.dataset.key = key;
      const hasEv = (f.evidence || []).some((e) => e && e.rcept_no);
      let input;
      if (type === 'sched') {
        const list = f.value || [];
        input = `<div class="sched">${list.length ? list.map(([d, r]) => `<span>${esc(d)} <b>${(r * 100).toFixed(4)}%</b></span>`).join('') : '<span class="muted">공시 일정표 없음 (시작일·연 횟수로 계산)</span>'}</div>`;
      } else if (type.startsWith('sel:')) {
        const opts = type.slice(4).split('|');
        const v = f.value ?? '';
        input = `<select>${['', ...opts].map((o) => `<option ${o === v ? 'selected' : ''}>${esc(o)}</option>`).join('')}${opts.includes(v) || !v ? '' : `<option selected>${esc(v)}</option>`}</select>`;
      } else {
        const t = type === 'date' ? 'date' : 'text';
        input = `<input type="${t}" value="${esc(shown(type, f.value))}" ${type === 'pct' ? 'placeholder="%"' : ''}>`;
      }
      row.innerHTML = `<div class="fl">${esc(label.replace('전환', word))}<small>${esc(col)}</small></div>${input}
        <span class="dot ${f.manual ? 'manual' : (f.conf || 'none')}" title="${f.manual ? '직접 수정' : ({ high: '공시에서 확인', mid: '공시 + 계산·추정', low: '기본값 — 확인 필요', none: '값 없음' }[f.conf || 'none'])}"></span>
        <button class="evbtn" ${hasEv ? '' : 'disabled'}>근거</button>
        ${f.note ? `<div class="fn">${esc(f.note)}</div>` : ''}`;
      const ctl = row.querySelector('input,select');
      if (ctl) {
        if (f.manual) ctl.classList.add('manual');
        ctl.addEventListener('focus', () => showEvidence(key));
        ctl.addEventListener('change', () => {
          f.value = parsed(type, ctl.value); f.manual = true;
          ctl.classList.add('manual'); row.querySelector('.dot').className = 'dot manual';
          if (type === 'money' && f.value != null) ctl.value = shown(type, f.value);
          // 풋·콜: Temp SO 시트처럼 Put이면 Rd, Call이면 Rf로 할인 — 할인을 직접 고르지 않았으면 따라 바꾼다
          const d = st.fields['할인'];
          if (key === '옵션종류' && d && !d.manual) {
            d.value = f.value === 'Call' ? 'Rf' : 'Rd';
            const sel = document.querySelector('.frow[data-key="할인"] select');
            if (sel) sel.value = d.value;
          }
          markStale();
        });
      }
      row.querySelector('.evbtn').onclick = () => showEvidence(key);
      row.addEventListener('click', (e) => { if (e.target === row || e.target.closest('.fl,.sched')) showEvidence(key); });
      card.appendChild(row);
    });
    host.appendChild(card);
  });
}

function markStale() {
  if (st.result) { $('#resTable').classList.add('stale'); $('#resInfo').textContent = '입력이 바뀌었습니다. [평가 계산]을 다시 누르세요.'; }
  renderAssume();
  ctRender();
}

/* ------------------------------------------------------------ 4. 원문과 형광펜 */
function showDoc(rcept_no) {
  return new Promise((resolve) => {
    const fr = $('#doc');
    const link = $('#docLink');
    link.href = `https://dart.fss.or.kr/dsaf001/main.do?rcpNo=${rcept_no}`;
    link.classList.remove('hidden');
    const d = st.disc[rcept_no];
    $('#docTitle').textContent = d ? `${d.report_nm} (${(d.date || '').replace(/^(\d{4})(\d{2})(\d{2})$/, '$1-$2-$3')})` : rcept_no;
    if (st.currentDoc === rcept_no && fr.contentDocument && fr.contentDocument.body) return resolve();
    fr.onload = () => { st.currentDoc = rcept_no; resolve(); };
    if (window.CBR_WEB) {          // 외부 사이트: 원문을 받아 srcdoc으로 넣는다 (iframe 주소로는 브라우저 안 파이썬에 닿지 않음)
      fetch('/api/doc?rcept_no=' + rcept_no).then((r) => r.text()).then((h) => { fr.srcdoc = h; })
        .catch((e) => { toast('원문을 불러오지 못했습니다: ' + e.message, true); resolve(); });
    } else fr.src = '/api/doc?rcept_no=' + rcept_no;
  });
}

function textIndex(doc) {
  const w = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT, null);
  const nodes = [], ni = [], off = [];
  let s = '';
  while (w.nextNode()) {
    const n = w.currentNode, t = n.nodeValue, id = nodes.length;
    nodes.push(n);
    for (let k = 0; k < t.length; k++) {
      if (/\s/.test(t[k])) continue;
      s += t[k]; ni.push(id); off.push(k);
    }
  }
  return { nodes, ni, off, s };
}
const squash = (s) => String(s ?? '').replace(/\s+/g, '');

function wrap(doc, ix, a, b, cls) {
  const spans = new Map();
  for (let i = a; i < b; i++) {
    const id = ix.ni[i];
    const cur = spans.get(id);
    if (!cur) spans.set(id, [ix.off[i], ix.off[i]]); else cur[1] = ix.off[i];
  }
  let first = null;
  [...spans.entries()].sort((x, y) => y[0] - x[0]).forEach(([id, [s, e]]) => {
    const node = ix.nodes[id];
    if (!node.parentNode) return;
    const r = doc.createRange();
    r.setStart(node, s); r.setEnd(node, e + 1);
    const m = doc.createElement('mark'); m.className = cls;
    try { r.surroundContents(m); first = m; } catch (err) { /* 겹침 무시 */ }
  });
  return first;
}

function clearMarks(doc) {
  doc.querySelectorAll('mark.ev, mark.lab').forEach((m) => {
    const p = m.parentNode;
    while (m.firstChild) p.insertBefore(m.firstChild, m);
    p.removeChild(m); p.normalize();
  });
}

function highlight(label, text) {
  const doc = $('#doc').contentDocument;
  if (!doc || !doc.body) return false;
  clearMarks(doc);
  const T = squash(text), L = squash(label);
  if (!T) return false;
  let ix = textIndex(doc);
  let hit = -1, labAt = -1;
  if (L) {
    for (let p = ix.s.indexOf(L); p >= 0; p = ix.s.indexOf(L, p + 1)) {
      const q = ix.s.indexOf(T, p + L.length);
      if (q >= 0 && q - p < 6000) { hit = q; labAt = p; break; }
    }
  }
  if (hit < 0) hit = ix.s.indexOf(T);
  let len = T.length;
  if (hit < 0 && T.length > 18) { hit = ix.s.indexOf(T.slice(0, 18)); len = 18; }
  if (hit < 0) return false;
  wrap(doc, ix, hit, hit + len, 'ev');
  if (labAt >= 0 && labAt + L.length <= hit) {
    // <mark>로 감싸도 글자 순서는 그대로라 같은 위치를 다시 쓸 수 있다 (노드만 새로 색인)
    ix = textIndex(doc);
    wrap(doc, ix, labAt, labAt + L.length, 'lab');
  }
  const target = doc.querySelector('mark.ev');
  if (target) {
    // scrollIntoView는 바깥 화면까지 움직이므로, 원문 창 안에서만 스크롤한다
    // 원문 창이 화면 밖으로 일부 나가 있을 수 있으니, '지금 보이는 부분'의 위쪽 1/3에 형광펜이 오게 한다
    const win = doc.defaultView;
    const fr = $('#doc').getBoundingClientRect();
    const visTop = Math.max(0, -fr.top), visBot = Math.min(fr.height, window.innerHeight - fr.top);
    const anchor = visBot > visTop + 80 ? visTop + (visBot - visTop) / 3 : win.innerHeight / 3;
    const y = target.getBoundingClientRect().top + win.scrollY - anchor;
    win.scrollTo({ top: Math.max(0, y), behavior: 'auto' });   // 스크립트를 막은 원문 창에서는 smooth가 동작하지 않는다
  }
  return !!target;
}

async function showEvidence(key) {
  document.querySelectorAll('.frow.active').forEach((r) => r.classList.remove('active'));
  if (ct.on) { ct.on = null; document.querySelectorAll('#ctTable tr.on').forEach((r) => r.classList.remove('on')); }   // 계약서 표에서 고른 줄 표시는 푼다
  const row = document.querySelector(`.frow[data-key="${CSS.escape(key)}"]`);
  if (row) row.classList.add('active');
  const f = st.fields[key] || {};
  const evs = (f.evidence || []).filter((e) => e && e.rcept_no);
  const box = $('#evBox');
  box.classList.remove('hidden');
  if (!evs.length) {
    box.innerHTML = `<b>${esc(key)}</b> · 공시 근거 없음 — ${esc(f.manual ? '직접 수정한 값' : '기본값·계산값')}${f.note ? `<div class="muted">${esc(f.note)}</div>` : ''}`;
    return;
  }
  const e = evs[0];
  await showDoc(e.rcept_no);
  const ok = highlight(e.label, e.text);
  const d = st.disc[e.rcept_no] || {};
  box.innerHTML = `<b>${esc(key)}</b> = ${esc(Array.isArray(f.value) ? f.value.length + '회 일정' : f.value)} ·
    ${esc(d.report_nm || '공시')} · 항목 <b>${esc(e.label)}</b> · 문구 <span class="q">${esc(e.text)}</span>
    ${ok ? '' : '<div class="muted">원문에서 같은 문구를 찾지 못했습니다. DART에서 열어 확인하세요.</div>'}
    ${f.note ? `<div class="muted">${esc(f.note)}</div>` : ''}
    ${evs.length > 1 ? `<div class="muted">추가 근거 ${evs.length - 1}건: ${evs.slice(1).map((x) => esc(x.text)).join(' / ')}</div>` : ''}`;
}

/* ------------------------------------------------------------ 5. 유의 포인트 */
const ROLE_ORDER = ['발행조건', '가액조정', '잔액변동', 'Call', '약정', '지분', '조정사유', '신용', '시장', '주석', '참고'];
const ROLE_DESC = {
  발행조건: '발행 시점 조건 (전환가·Put·Call·리픽싱·상환)', 가액조정: '전환·행사가 조정 이력', 잔액변동: '전환·행사·취득으로 잔여 수량 변동',
  Call: 'Call(매수선택권) 지정·행사', 약정: '풋·콜·주주간 약정', 지분: '5% 보고·임원 소유 — CB 보유자, 콜·풋·담보 계약',
  조정사유: '병합·분할·무상증자·합병 → 전환가·주식수 조정', 신용: '부도·회생·자본잠식·손익 → 신용등급·Rd, 상환 가능 여부',
  시장: '거래정지·관리종목·상장폐지 → 주가·변동성 신뢰성, Put 사유', 주석: '정기보고서·감사보고서 주석', 참고: '그 밖에 확인할 공시',
};
function renderRelated() {
  const box = $('#related');
  const rel = st.related || [];
  $('#relCount').textContent = rel.length ? `${rel.length}건` : '';
  if (!rel.length) { box.innerHTML = '<span class="muted">관련 공시가 없습니다.</span>'; return; }
  const by = {};
  rel.forEach((d) => { (by[d.role] = by[d.role] || []).push(d); });
  box.innerHTML = ROLE_ORDER.filter((r) => by[r]).map((role) => `<div class="relgrp"><div class="relrole">${esc(role)} <small>${by[role].length}</small>
      <span class="muted">${esc(ROLE_DESC[role] || by[role][0].desc)}</span></div>
      ${by[role].slice(0, 12).map((d) => `<a class="relitem" data-rc="${esc(d.rcept_no)}" title="${esc(d.desc)}">${esc(d.date)} ${esc(d.report_nm)}</a>`).join('')}
      ${by[role].length > 12 ? `<div class="muted">외 ${by[role].length - 12}건</div>` : ''}</div>`).join('');
  box.querySelectorAll('.relitem').forEach((a) => a.addEventListener('click', async () => {
    const d = rel.find((x) => x.rcept_no === a.dataset.rc);
    st.disc[d.rcept_no] = st.disc[d.rcept_no] || { report_nm: d.report_nm, date: d.date };
    await showDoc(d.rcept_no);
    $('#evBox').classList.remove('hidden');
    $('#evBox').innerHTML = `<b>${esc(d.role)}</b> · ${esc(d.report_nm)} — ${esc(d.desc)}`;
  }));
}

function renderAlerts() {
  const box = $('#alerts');
  box.innerHTML = '';
  if (st.summary) {
    const s = st.summary;
    const eok = (v) => (v == null ? '-' : (v / 1e8).toLocaleString('ko-KR', { maximumFractionDigits: 0 }) + '억');
    const div = document.createElement('div');
    div.className = 'fin';
    div.innerHTML = `<div class="h">재무·감사 요약 <span class="muted">${esc(s.lab)}</span></div>
      <div class="fgrid">
        <span>자산 <b>${eok(s['자산총계'])}</b></span><span>부채 <b>${eok(s['부채총계'])}</b></span><span>자본 <b>${eok(s['자본총계'])}</b></span>
        <span>매출 <b>${eok(s['매출액'])}</b></span><span>영업이익 <b class="${(s['영업이익'] || 0) < 0 ? 'neg' : ''}">${eok(s['영업이익'])}</b></span>
        <span>순이익 <b class="${(s['당기순이익'] || 0) < 0 ? 'neg' : ''}">${eok(s['당기순이익'])}</b></span>
      </div>
      <div class="muted">감사인 ${esc(s['감사인'] || '-')} · ${esc(s['감사의견'] || '-')} · 강조사항 ${esc(s['강조사항'] || '-')}${s['핵심감사사항'] ? ' · KAM ' + esc(s['핵심감사사항']) : ''}</div>`;
    box.appendChild(div);
  }
  st.alerts.forEach((a, i) => {
    const d = document.createElement('div');
    d.className = 'alert ' + a.level;
    d.innerHTML = `<div class="h"><span class="cat">${esc(a.cat)}</span>${esc(a.title)}
        <label class="inc" title="리뷰 엑셀 '질의 및 추가확인 사항'에 넣기"><input type="checkbox" ${a.checked ? 'checked' : ''}> 리뷰</label></div>
      <div>${esc(a.why)}</div>
      ${a.items.length ? `<ul>${a.items.map((it) => `<li><a data-rc="${esc(it.rcept_no)}">${esc(it.date)} ${esc(it.report_nm)}</a></li>`).join('')}</ul>` : ''}`;
    d.querySelector('input').onchange = (e) => { st.alerts[i].checked = e.target.checked; };
    d.querySelectorAll('a[data-rc]').forEach((el) => {
      el.onclick = async () => {
        const rc = el.dataset.rc;
        if (!st.disc[rc]) st.disc[rc] = { report_nm: el.textContent };
        await showDoc(rc);
        $('#evBox').classList.remove('hidden');
        $('#evBox').innerHTML = `<b>공시 원문</b> · ${esc(el.textContent)}`;
      };
    });
    box.appendChild(d);
  });
  const bad = st.alerts.filter((a) => a.level === 'bad').length, warn = st.alerts.filter((a) => a.level === 'warn').length;
  $('#alertCount').textContent = `위험 ${bad} · 주의 ${warn} · 참고 ${st.alerts.length - bad - warn}`;
}

/* ------------------------------------------------------------ 6. 기초자산·금리·평가사 값 */
function renderReport() {
  const g = $('#reportGrid');
  const keys = optLike() ? REPORT_KEYS_SO : REPORT_KEYS;
  if (g.dataset.kind === keys.join()) return;
  g.dataset.kind = keys.join();
  g.innerHTML = '';
  keys.forEach((k) => {
    const l = document.createElement('label');
    const lab = k === '옵션1개당' ? (isOpt() ? '공정가치 주당 (원, 평가사)' : '공정가치 1개당 (원, 회사·평가사)') : k;
    l.innerHTML = `${lab}<input data-rep="${k}" placeholder="${k === 'Call' ? '음수로 입력' : '원'}">`;
    l.querySelector('input').addEventListener('change', (e) => { const v = num(e.target.value); e.target.value = v == null ? '' : fmt(v, 2).replace(/\.00$/, ''); markStale(); });
    g.appendChild(l);
  });
  if (isSO()) {                                   // 회사가 주석에 쓴 1개당 공정가치를 대조값으로 넣어 둔다
    const fvc = (st.fields['회사FV'] || {}).value;
    if (fvc != null) g.querySelector('[data-rep="옵션1개당"]').value = fmt(fvc, 2).replace(/\.00$/, '');
  }
}
/* ------------------------------------------------------------ 평가보고서 가정 ↔ 공시 대조
 * [키, 화면 이름, 형식, 대시보드 값 가져오기]  형식: money(원, 0.5% 이내 일치) · pct(%p, 0.01%p 이내) · date · sel:… · text */
const fv = (k) => (st.fields[k] || {}).value;
const ASSUME = [
  ['잔여총액', '잔여총액(원)', 'money', () => fv('잔여총액')],
  ['현조정행사가격', '현 전환가(원)', 'money', () => fv('현조정행사가격')],
  ['최초전환가격', '최초 전환가(원)', 'money', () => fv('최초전환가격')],
  ['만기일', '만기일', 'date', () => fv('만기일')],
  ['표면이자율', '표면이자율(%)', 'pct', () => fv('표면이자율')],
  ['만기이자율', '만기보장수익률(%)', 'pct', () => fv('만기이자율')],
  ['Put반영', 'Put 반영', 'sel:Y|N', () => (fv('Put초일') ? 'Y' : 'N')],
  ['YTP', '조기상환수익률(%)', 'pct', () => fv('YTP')],
  ['Call반영', 'Call 반영', 'sel:Y|N', () => (fv('Call초일') ? 'Y' : 'N')],
  ['Call한도', 'Call 한도(%)', 'pct', () => fv('Call한도')],
  ['상하향조정', '리픽싱', 'sel:일반|하|상하', () => fv('상하향조정')],
  ['Refix최소', '리픽싱 하한(원)', 'money', () => fv('Refix최소')],
  ['주가', '평가기준일 주가(원)', 'money', () => num($('#S').value)],
  ['변동성', '변동성(%)', 'pct', () => num($('#sigma').value)],
  ['등급', '할인율 곡선 등급', 'text', () => $('#credit_grade').value || null],
];
const ASSUME_RCPS = [
  ...ASSUME.slice(0, 5),
  ['배당가능초일', '배당가능초일 (상환재원)', 'date', () => fv('배당가능초일')],
  ['Put초일', '상환청구 시작일', 'date', () => fv('Put초일')],
  ...ASSUME.slice(5),
];
const ASSUME_SO = [
  ['부여일', '부여일 (측정일)', 'date', () => fv('부여일')],
  ['행사가격', '행사가격(원)', 'money', () => fv('행사가격')],
  ['행사시작일', '행사 시작일', 'date', () => fv('행사시작일')],
  ['행사종료일', '행사 종료일 (만기)', 'date', () => fv('행사종료일')],
  ['잔여수량', '수량', 'money', () => fv('잔여수량')],
  ['주가', '기초자산 가격(원)', 'money', () => num($('#S').value)],
  ['변동성', '변동성(%)', 'pct', () => num($('#sigma').value)],
  ['Rf', '무위험이자율(%)', 'pct', () => { const c = curve('#rf'); return c.length === 1 ? c[0] / 100 : null; }],
  ['기대배당', '기대배당수익률(%)', 'pct', () => fv('기대배당')],
];
const ASSUME_OPT = [
  ['옵션종류', '옵션 종류', 'sel:Put|Call', () => fv('옵션종류')],
  ['행사가격', '행사가격(원)', 'money', () => fv('행사가격')],
  ['행사가증가율', '행사가 이율(%)', 'pct', () => fv('행사가증가율')],
  ['행사시작일', '행사 시작일', 'date', () => fv('행사시작일')],
  ['행사종료일', '행사 종료일', 'date', () => fv('행사종료일')],
  ['수량', '대상 주식수', 'money', () => fv('수량')],
  ['주가', '주가(원)', 'money', () => num($('#S').value)],
  ['변동성', '변동성(%)', 'pct', () => num($('#sigma').value)],
  ['할인', '할인 곡선', 'sel:Rf|Rd', () => fv('할인')],
];
const assumeList = () => (isSO() ? ASSUME_SO : isOpt() ? ASSUME_OPT : (st.issue && ['RCPS', 'CPS'].includes(st.issue.kind)) ? ASSUME_RCPS : ASSUME);
st.assume = st.assume || {};
function assumeShow(type, v) {
  if (v == null || v === '') return '';
  if (type === 'pct') return (Number(v) * 100).toFixed(4).replace(/\.?0+$/, '') + '%';
  if (type === 'money') return fmt(v, Number.isInteger(Number(v)) ? 0 : 2);
  return String(v);
}
function assumeJudge(type, ours, theirs) {
  if (theirs == null || theirs === '') return { mark: '', diff: '' };
  if (ours == null || ours === '') return { mark: '?', diff: '대시보드 값 없음' };
  if (type === 'money') {
    const d = theirs - ours, r = ours ? Math.abs(d / ours) : Math.abs(d);
    return r <= 0.005 ? { mark: '✓', diff: '' } : { mark: '✗', diff: `${d > 0 ? '+' : ''}${fmt(d)} (${(d / (ours || 1) * 100).toFixed(1)}%)` };
  }
  if (type === 'pct') {
    const d = theirs - ours;
    return Math.abs(d) <= 0.0001 ? { mark: '✓', diff: '' } : { mark: '✗', diff: `${d > 0 ? '+' : ''}${(d * 100).toFixed(2)}%p` };
  }
  return String(ours).trim() === String(theirs).trim() ? { mark: '✓', diff: '' } : { mark: '✗', diff: '다름' };
}
function assumeRows() {
  return assumeList().map(([k, label, type, get]) => {
    const ours = get(), theirs = st.assume[k];
    return { k, label, type, ours, theirs, ...assumeJudge(type, ours, theirs) };
  });
}
function renderAssume() {
  const t = $('#assumeTable');
  if (!t || !st.issue) return;
  const rows = assumeRows();
  t.innerHTML = '<tr><th>항목</th><th>공시·대시보드</th><th>평가보고서</th><th>판정</th></tr>' + rows.map((r) => {
    let input;
    const cur = r.theirs == null ? '' : (r.type === 'pct' ? +(r.theirs * 100).toFixed(6) : r.type === 'money' ? fmt(r.theirs, 2).replace(/\.00$/, '') : r.theirs);
    if (r.type.startsWith('sel:')) input = `<select data-as="${r.k}">${['', ...r.type.slice(4).split('|')].map((o) => `<option ${o === (r.theirs || '') ? 'selected' : ''}>${o}</option>`).join('')}</select>`;
    else input = `<input data-as="${r.k}" type="${r.type === 'date' ? 'date' : 'text'}" value="${esc(cur)}" placeholder="${r.type === 'pct' ? '%' : ''}">`;
    const cls = r.mark === '✗' ? 'big' : '';
    return `<tr><td>${esc(r.label)}</td><td>${esc(assumeShow(r.type, r.ours))}</td><td>${input}</td><td class="${cls}">${r.mark} ${esc(r.diff)}</td></tr>`;
  }).join('');
  t.querySelectorAll('[data-as]').forEach((el) => el.addEventListener('change', () => {
    const k = el.dataset.as, type = assumeList().find((a) => a[0] === k)[2];
    const v = el.value.trim();
    st.assume[k] = v === '' ? null : type === 'pct' ? num(v) / 100 : type === 'money' ? num(v) : v;
    renderAssume();
  }));
  const bad = rows.filter((r) => r.mark === '✗').length, done = rows.filter((r) => r.mark).length;
  $('#assumeCount').textContent = done ? `${done}개 비교 · 불일치 ${bad}개` : '';
  $('#assumeCount').className = 'muted' + (bad ? ' warnc' : '');
}
function assumePayload() {
  return assumeRows().filter((r) => r.theirs != null && r.theirs !== '')
    .map((r) => ({ 항목: r.label, 공시: assumeShow(r.type, r.ours), 평가보고서: assumeShow(r.type, r.theirs), 판정: r.mark, 차이: r.diff }));
}

function report() {
  const o = {};
  document.querySelectorAll('[data-rep]').forEach((i) => { const v = num(i.value); if (v != null) o[i.dataset.rep] = v; });
  return o;
}
const curve = (id) => $(id).value.split(/[\s,;]+/).map((x) => x.trim()).filter((x) => x !== '').map(Number).filter((x) => !isNaN(x));

/* 엑셀에서 복사한 칸 붙여 넣기 — 엑셀은 글자(text/plain)로 '화면에 보이는 값'(열 너비·표시 형식대로 반올림, 예: 11.965 → 11.97)을 넘기고,
   HTML에는 셀의 실제 값을 x:num 속성으로 함께 넘긴다. HTML 표가 있으면 그 실제 값을 쓴다 (% 표시 칸은 x:num이 0.11965 같은 소수라 ×100). */
function excelPasteNumbers(e) {
  const html = e.clipboardData && e.clipboardData.getData('text/html');
  if (!html || !/<td[\s>]/i.test(html)) return null;
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const out = [];
  doc.querySelectorAll('td').forEach((td) => {
    const txt = (td.textContent || '').replace(/ /g, ' ').trim();
    const raw = td.getAttribute('x:num');
    let v = null;
    if (raw != null && raw.trim() !== '' && !isNaN(Number(raw))) v = Number(raw) * (txt.includes('%') ? 100 : 1);
    else v = num(txt);
    if (v != null) out.push(+v.toPrecision(12));
  });
  return out.length ? out : null;
}
function curveCount(save = true) {
  const rf = curve('#rf').length, rd = curve('#rd').length;
  $('#curveCount').textContent = `Rf ${rf}/16 · Rd ${rd}/14`;
  $('#curveCount').className = 'muted' + (rf === 16 && rd === 14 ? '' : ' warnc');
  if (save && !isSO()) localStorage.setItem('curves', JSON.stringify({ rf: $('#rf').value, rd: $('#rd').value, grade: $('#credit_grade').value, ...(st.rateFor || {}), manual: !!st.curveManual, gradeManual: !!st.gradeManual }));
}

async function loadMarket() {
  if (unlisted()) {
    const hint = latestFinancingPrice();
    $('#marketNote').innerHTML = '비상장: 주가(1주 가치)는 평가사 가정·최근 투자 단가 등으로 직접 넣고, 변동성은 아래 유사기업 코드로 계산하세요 (Temp proxy1~5).'
      + (hint ? `<div class="muted">참고 — 최근 종류주식 발행가: ${esc(hint)}</div>` : '');
    $('#mktSrc').textContent = '비상장 — 직접 입력';
    st.market.source = '수동 입력';
    return;
  }
  const vd = measureDate();
  if (!vd) return toast('평가기준일을 먼저 넣어 주세요.', true);
  const btn = $('#btnMarket');
  btn.disabled = true;
  $('#marketNote').textContent = '주가·변동성 조회 중…';
  try {
    const mat = (st.fields['만기일'] || {}).value || '';
    const r = await api(`/api/market?stock_code=${st.corp.stock_code}&val_date=${vd}&market=${(st.issue && st.issue.corp_cls) || ''}`
      + `&maturity=${mat}&period=${encodeURIComponent($('#period').value)}&window=${$('#window').value || 180}&corp_code=${st.corp.corp_code}`);
    $('#S').value = r.price;
    st.mkt = r;
    st.market.source = r.source + (r.price_note ? ' · 병합·분할 역조정' : '');
    $('#mktSrc').textContent = r.source;
    applyVolMethod();
    markStale();
  } catch (e) { $('#marketNote').innerHTML = `<span class="warnc">주가를 불러오지 못했습니다: ${esc(e.message)}</span> — 직접 입력하세요.`; }
  btn.disabled = false;
}

function applyVolMethod() {
  const r = st.mkt;
  if (!r) return;
  const iqr = r.vol_iqr, mad = r.vol_mad, q4 = r.vol_q180;
  const m = volMethodOf({ iqr, mad, q180: q4 });
  $('#sigma').value = (m === 'iqr' ? iqr.vol : m === 'mad' ? mad.vol : m === 'q180' ? q4.vol : r.vol).toFixed(4);
  const line = (on, txt) => `<div${on ? ' class="volon"' : ''}>${on ? '▶ ' : ''}${esc(txt)}</div>`;
  $('#marketNote').innerHTML = esc(`${r.price_date} 종가 ${fmt(r.price)}원`)
    + line(m === 'temp', `Temp S_vol: ${(r.vol * 100).toFixed(2)}% = 일 ${(r.daily_vol * 100).toFixed(2)}% × √${r.n_year} (최근 ${r.n_returns}개 일간 로그수익률)`)
    + (iqr ? line(m === 'iqr', `1년·이상치 조정: ${(iqr.vol * 100).toFixed(2)}% = 일 ${(iqr.daily * 100).toFixed(2)}% × √${iqr.annual} (1년 ${iqr.n}개 중 ${iqr.clipped}개를 ${(iqr.lo * 100).toFixed(2)}% ~ ${(iqr.hi * 100).toFixed(2)}%로 조정)`) : '')
    + (q4 ? line(m === 'q180', `180개·4분위법: ${(q4.vol * 100).toFixed(2)}% = 일 ${(q4.daily * 100).toFixed(2)}% × √${q4.annual} (최근 ${q4.n}개 중 사분위 ${(q4.lo * 100).toFixed(2)}% ~ ${(q4.hi * 100).toFixed(2)}% 밖 ${q4.excluded}개 제외 · ${q4.source})`)
      + (q4.note ? `<div class="warnc">${esc(q4.note)}</div>` : '') : '')
    + (mad ? line(m === 'mad', `1년 MAD: ${(mad.vol * 100).toFixed(2)}% = MAD ${(mad.mad * 100).toFixed(3)}% × ${mad.k} × √${mad.annual} (1년 ${mad.n}개 일간 로그수익률, 중앙값 ${(mad.median * 100).toFixed(3)}%)`) : '')
    + (r.price_note ? `<div class="warnc">${esc(r.price_note)}</div>` : '')
    + (r.errors.length ? `<div class="muted">참고: ${esc(r.errors.join(' / '))}</div>` : '');
  st.market.volMethod = VOL_LABEL[m];
}

const VOL_LABEL = { temp: 'Temp S_vol', iqr: '1년·이상치 조정(IQR)', mad: '1년 MAD×1.4826', q180: '180개·4분위법' };
/** 고른 변동성 방식 — 그 방식 값이 없으면(1년 수익률 부족 등) Temp S_vol */
function volMethodOf(has) {
  const m = $('#volMethod').value;
  return (m === 'iqr' || m === 'mad' || m === 'q180') && has[m] ? m : 'temp';
}
const pctOr = (v) => (v ? (v * 100).toFixed(2) + '%' : '-');


/* ------------------------------------------------------------ 비상장: 최근 투자 단가 · 유사기업 변동성 */
function latestFinancingPrice() {
  const pref = (st.issues || []).filter((x) => ['RCPS', 'CPS'].includes(x.kind) && x.bddd && x.bddd <= $('#val_date').value);
  if (!pref.length) return null;
  const it = pref.reduce((a, b) => (a.bddd >= b.bddd ? a : b));
  return `${it.price}원 (제${it.bd_tm}회, ${it.bddd} 발행 — 주당 발행가)`;
}

async function loadPeers() {
  const codes = $('#peers').value.trim();
  if (!codes) return toast('유사기업 종목코드를 넣어 주세요 (예: 048910, 020120).', true);
  const btn = $('#btnPeers');
  btn.disabled = true;
  $('#peerNote').textContent = '유사기업 주가·변동성 조회 중…';
  try {
    const mat = (st.fields['만기일'] || st.fields['행사종료일'] || {}).value || '';
    const r = await api(`/api/peers?codes=${encodeURIComponent(codes)}&val_date=${measureDate()}&period=${encodeURIComponent($('#period').value)}`
      + `&window=${$('#window').value || 180}&maturity=${mat}`);
    st.peers = r.rows.filter((x) => x.vol).map((x) => ({ code: x.code, name: x.name }));
    const m = volMethodOf({ iqr: r.avg_iqr, mad: r.avg_mad, q180: r.avg_q180 });
    const avg = { temp: r.avg, iqr: r.avg_iqr, mad: r.avg_mad, q180: r.avg_q180 }[m];
    if (avg) {
      $('#sigma').value = avg.toFixed(4);
      st.market.source = `유사기업 ${r.n}개 평균`;
      st.market.volMethod = VOL_LABEL[m];
      $('#mktSrc').textContent = `유사기업 ${r.n}개 평균`;
    }
    $('#peerNote').innerHTML = `<table class="res"><tr><th>유사기업</th><th>코드</th><th>Temp S_vol</th><th>1년·IQR</th><th>1년 MAD</th><th>180개·4분위</th></tr>${r.rows.map((x) => (x.vol
      ? `<tr><td>${esc(x.name)}</td><td>${esc(x.code)}</td><td>${(x.vol * 100).toFixed(2)}%</td><td>${pctOr(x.vol_iqr)}</td><td>${pctOr(x.vol_mad)}</td><td${x.q180_note ? ` title="${esc(x.q180_note)}"` : ''}>${pctOr(x.vol_q180)}${x.q180_note ? ' *' : ''}</td></tr>`
      : `<tr><td>${esc(x.name)}</td><td>${esc(x.code)}</td><td colspan="4" class="warnc">${esc(x.error || '실패')}</td></tr>`)).join('')}
      <tr class="total"><td>평균 (${r.n}개)</td><td></td><td>${pctOr(r.avg)}</td><td>${pctOr(r.avg_iqr)}</td><td>${pctOr(r.avg_mad)}</td><td>${pctOr(r.avg_q180)}</td></tr></table>`
      + (r.rows.some((x) => x.q180_note) ? '<div class="warnc">* 네이버 종가를 받지 못해 기본 주가 자료로 계산한 4분위 값 — 평가사 값과 소수점이 조금 다를 수 있음</div>' : '')
      + `<div class="muted">변동성 칸에는 ${VOL_LABEL[m]} 평균을 넣었습니다 (위 '변동성 방식' 선택을 따릅니다). Temp DW proxy1~5(FA~FE)·pcode1~5(FM~FQ)로 내보냅니다.</div>`
      + `<div class="muted">주가 자료: ${esc([...new Set(r.rows.filter((x) => x.source).map((x) => x.source.replace(/\s*\(.*\)$/, '')))].join(' · ') || '-')}`
      + (r.rows.some((x) => x.vol_q180 && !x.q180_note) ? ' (180개·4분위는 평가사와 같은 네이버 종가)' : '')
      + ' — 줄마다의 계산은 [변동성 계산 엑셀 받기]로 볼 수 있습니다.</div>';
    markStale();
  } catch (e) { $('#peerNote').innerHTML = `<span class="warnc">유사기업 변동성을 계산하지 못했습니다: ${esc(e.message)}</span>`; }
  btn.disabled = false;
}

/* ------------------------------------------------------------ 7. 평가·내보내기 */
function payload() {
  const f = st.fields;
  const refix = ['하', '상향', '공모가조정'].includes((f['상하향조정'] || {}).value);
  return {
    meta: {
      company: st.corp.corp_name, corp_code: st.corp.corp_code, stock_code: st.corp.stock_code,
      kind: st.issue.kind, bd_tm: (f['회차'] || {}).value || st.issue.bd_tm, rcept_no: st.issue.rcept_no,
      appraiser: $('#appraiser').value.trim(), val_date: $('#val_date').value, credit_grade: $('#credit_grade').value.trim(),
      steps_per_year: Number($('#steps_per_year').value) || 52, par_value: num($('#par_value').value),
      issue_basis: $('#issue_basis').checked, refix_effect: refix ? 'Y' : 'N', use_tables: $('#use_tables').checked,
      city: st.city || null, key: st.issue.key || null, src: st.issue.src || null,
      measure_date: measureDate(), peers: st.peers || [],
    },
    fields: f,
    market: { S: num($('#S').value), sigma: num($('#sigma').value),
      source: (st.market.source || '수동 입력') + (st.market.volMethod && st.market.source !== '수동 입력' ? ` · 변동성 ${st.market.volMethod}` : '') },
    curves: { rf: curve('#rf'), rd: curve('#rd') },
    report: report(),
    assume: assumePayload(),
    result: st.result ? st.result.result : null,
    alerts: st.alerts,
    conclusion: $('#conclusion').value,
  };
}

async function doValue() {
  if (!st.issue) return;
  const btn = $('#btnValue');
  busy(true, btn);
  try {
    const r = await api('/api/value', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload()) });
    st.result = r;
    renderResult();
    $('#resultCard').classList.remove('hidden');
    $('#resultCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (e) { toast(e.message, true, 8000); }
  busy(false, btn);
}

function renderResultSO() {
  const r = st.result.result, i = st.result.info, rep = report();
  const fvc = rep['옵션1개당'] != null ? rep['옵션1개당'] : num((st.fields['회사FV'] || {}).value);
  const qL = r['잔여수량'], qG = r['부여수량'];
  const line = (k, a, b, unit) => {
    const d = (a != null && b != null) ? a - b : null, pct = (d != null && b) ? d / Math.abs(b) : null;
    const f = unit === 'mil' ? fmtMil : (v) => fmt(v, 1);
    return `<tr class="${k.startsWith('옵션') ? 'total' : ''}"><td>${k}</td><td>${a == null ? '' : f(a)}</td><td>${b == null ? '' : f(b)}</td>
      <td class="${pct != null && Math.abs(pct) > 0.01 ? 'big' : ''}">${d == null ? '' : f(d)}</td><td>${pct == null ? '' : (pct * 100).toFixed(2) + '%'}</td></tr>`;
  };
  let h = '<tr><th>구분</th><th>대시보드</th><th>회사·평가사</th><th>차이</th><th>차이율</th></tr>';
  const typ = isOpt() ? ((st.fields['옵션종류'] || {}).value || 'Put') : 'Call';
  h += line(isOpt() ? `${typ} 주당 (이항 · Temp SO 시트, 원)` : '옵션 1개당 (이항 · Temp SO, 원)', r['옵션1개당'], fvc);
  h += line(`블랙숄즈 유럽형 ${typ} (참고, 원)`, r['BS유럽형'], null);
  if (qL != null) h += line(isOpt() ? `${fmt(qL)}주 총액 (백만)` : `잔여 ${fmt(qL)}개 총액 (백만)`, r['전체가치'], fvc != null ? fvc * qL : null, 'mil');
  if (qG != null && qG !== qL) h += line(`부여 ${fmt(qG)}개 총액 (백만)`, r['부여분 총액'], fvc != null ? fvc * qG : null, 'mil');
  $('#resTable').innerHTML = h;
  $('#resTable').classList.remove('stale');
  $('#resInfo').textContent = `측정일 ${i.measure_date} · 격자 ${i.N}단계 · 만기까지 ${i.T.toFixed(3)}년 · Rf(만기) ${(i.rf_T * 100).toFixed(3)}%`
    + ` · 행사 가능 단계 ${i.ex_from}~${i.ex_to} (행사기간 안에서만 조기행사) · u ${i.u}`
    + (isOpt() ? ` · 할인 ${i.discount} · 만기 행사가 ${fmt(i.strike_T)}원` : '');
}

function renderResult() {
  if (optLike()) return renderResultSO();
  const res = st.result.result, rep = report(), face = num((st.fields['잔여총액'] || {}).value) || 0;
  if ($('#issue_basis').checked && face && rep['일반사채'] != null && rep.Put != null) {
    // 발행일 기준(리뷰 양식 1.2): 평가사 값도 전체 = 발행금액, 전환권 = 끼워맞춤
    rep['전체가치'] = face;
    rep['전환권'] = face - rep['일반사채'] - rep.Put - (rep.Call || 0);
  }
  if (rep.Call != null && rep.Put != null && rep['전환권'] != null) rep['파생상품 합계'] = rep.Call + rep.Put + rep['전환권'];
  const rows = ['전체가치', '일반사채', '파생상품 합계', 'Put', '전환권', 'Call'];
  let h = '<tr><th>구분</th><th>대시보드(백만)</th><th>평가사(백만)</th><th>차이(백만)</th><th>차이율</th><th>권면 1만원당</th></tr>';
  rows.forEach((k) => {
    const a = res[k], b = rep[k];
    const d = b == null ? null : a - b;
    const pct = b ? d / Math.abs(b) : null;
    h += `<tr class="${k === '전체가치' ? 'total' : ''}"><td>${k}</td><td class="${a < 0 ? 'neg' : ''}">${fmtMil(a)}</td>
      <td>${b == null ? '' : fmtMil(b)}</td><td class="${pct != null && Math.abs(pct) > 0.05 ? 'big' : ''}">${d == null ? '' : fmtMil(d)}</td>
      <td>${pct == null ? '' : (pct * 100).toFixed(2) + '%'}</td><td>${face ? fmt((a / face) * 10000, 1) : ''}</td></tr>`;
  });
  $('#resTable').innerHTML = h;
  $('#resTable').classList.remove('stale');
  const i = st.result.info;
  $('#resInfo').textContent = `격자 ${i.N}단계 · 잔존 ${i.T.toFixed(3)}년 · Rf(만기) ${(i.rf_T * 100).toFixed(3)}% · Rd(만기) ${(i.rd_T * 100).toFixed(3)}% · Put 행사일 ${i.put_dates}회 · Call 행사일 ${i.call_dates}회 · 만기상환율 ${(i.redem_ratio * 100).toFixed(4)}%`
    + (i.refix ? ` · 리픽싱 반영(첫 조정일 ${i.refix_first}, ${i.refix_s0}단계부터 조정일 ${i.refix_nodes}개)` : ' · 리픽싱 없음')
    + ($('#issue_basis').checked ? ' · 발행일 기준: 전환권 = 발행금액 − 일반사채 − Put − Call' : '');
}

async function doExport(kind) {
  if (!st.issue) return toast('먼저 회사와 회차를 골라 주세요.', true);
  if (kind === 'review' && (!st.result || $('#resTable').classList.contains('stale'))) {
    toast('평가 결과가 없거나 입력이 바뀌어서, 먼저 계산한 뒤 리뷰 엑셀을 만듭니다…', false, 6000);
    await doValue();
    if (!st.result) return;                     // 계산 실패 시 doValue가 오류를 보여 준다
  }
  if (kind === 'calc') toast('계산 과정 엑셀을 만드는 중입니다 (격자가 크면 1분까지 걸립니다)…', false, 8000);
  try {
    const r = await api('/api/export/' + kind, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload()) });
    await saveFile(r, kind + '.xlsx');
  } catch (e) { toast(e.message, true, 8000); }
}

/** 서버가 만든 파일(엑셀)을 내려받는다 */
function fileNameOf(r, fallback) {
  const m = (r.headers.get('content-disposition') || '').match(/filename\*=UTF-8''([^;]+)/);
  return m ? decodeURIComponent(m[1]) : fallback;
}
function saveBlob(blob, name, keep = 1000) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, keep);
  toast(`${name} 저장`);
}
async function saveFile(r, fallback) { saveBlob(await r.blob(), fileNameOf(r, fallback)); }

/** 변동성 계산 과정 엑셀 — 상장사는 자기 종목, 비상장은 유사기업 코드로 (화면과 같은 측정기간·측정일수) */
async function exportVol() {
  if (!st.issue) return toast('먼저 회사와 회차를 골라 주세요.', true);
  const vd = measureDate();
  if (!vd) return toast('평가기준일을 먼저 넣어 주세요.', true);
  const own = !unlisted();
  const codes = own ? st.corp.stock_code : $('#peers').value.trim();
  if (!codes) return toast('유사기업 종목코드를 먼저 넣어 주세요 (예: 048910, 020120).', true);
  const btn = $('#btnVolXlsx');
  btn.disabled = true;
  toast('변동성 계산 엑셀을 만드는 중입니다…', false, 6000);
  try {
    const mat = (st.fields['만기일'] || st.fields['행사종료일'] || {}).value || '';
    const r = await api(`/api/export/vol?codes=${encodeURIComponent(codes)}&val_date=${vd}&period=${encodeURIComponent($('#period').value)}`
      + `&window=${$('#window').value || 180}&maturity=${mat}&market=${own ? (st.issue.corp_cls || '') : ''}&title=${encodeURIComponent(st.corp.corp_name || '')}`);
    await saveFile(r, '변동성계산.xlsx');
  } catch (e) { toast(e.message, true, 8000); }
  btn.disabled = false;
}

/* ------------------------------------------------------------ ⑧ Temp 행 붙여넣기 → 리뷰 표
   붙여 넣은 행과 결과는 아래 pt 변수에만 둔다 — localStorage에 쓰지 않고, 등급·곡선·시세·DART 조회를 부르지 않는다 (POST /api/paste 한 곳만 부른다). */
const pt = { grid: null, rows: null, out: null, fmt: 'split', ready: false, seq: 0, took: 0, exact: false, solved: null, sseq: 0 };
const PT_NUM = { mil: 1, milw: 1, n: 1, p1: 1, p2: 1 };
const PT_SPAN = { t2: 2 };                                                  // 칸 종류 → 차지하는 칸 수
const ptMil = (v) => Math.sign(v) * Math.round(Math.abs(v) / 1e6);          // 백만 단위 반올림 (엑셀 ROUND)
const ptSigned = (x, d) => { if (Math.abs(x) < 0.5 / 10 ** d) x = 0; return (x > 0 ? '+' : '') + x.toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d }); };

/** 엑셀이 클립보드에 같이 싣는 표(text/html) → 칸 격자. 칸 = 보이는 글자, 칸의 실제 값이 따로 있으면 [글자, 실제 값] */
function ptHtmlGrid(html) {
  if (!html || !/<t[dh][\s>]/i.test(html)) return null;
  const tbl = new DOMParser().parseFromString(html, 'text/html').querySelector('table');
  if (!tbl) return null;
  const grid = [...tbl.rows].map((tr) => {
    const row = [];
    [...tr.cells].forEach((td) => {
      const t = (td.textContent || '').replace(/ /g, ' ').replace(/\s+/g, ' ').trim();
      const raw = td.getAttribute('x:num');
      const n = raw != null && raw.trim() !== '' && !isNaN(Number(raw)) ? Number(raw) : null;
      row.push(n == null ? t : [t, n]);
      for (let k = 1; k < Math.min(td.colSpan || 1, 400); k++) row.push('');
    });
    return row.slice(0, 400);
  });
  return grid.length ? grid : null;
}
function ptTextGrid(text) {
  const lines = (text || '').replace(/\r/g, '').split('\n');
  while (lines.length && lines[lines.length - 1].trim() === '') lines.pop();     // 사이의 빈 줄은 남긴다 — RAS 추정치 엑셀이 붙여 넣은 자리를 지키게
  return lines.map((l) => l.split('\t').slice(0, 400));
}

function ptInit() {
  if (pt.ready) return;
  pt.ready = true;
  const box = $('#ptBox');
  box.addEventListener('paste', (e) => {
    const cd = e.clipboardData;
    if (!cd) return;
    e.preventDefault();
    box.value = (cd.getData('text/plain') || '').replace(/\r/g, '');
    pt.grid = ptHtmlGrid(cd.getData('text/html'));       // 엑셀 칸의 실제 값은 이 변수에만 둔다
    ptRun();
  });
  box.addEventListener('input', () => { pt.grid = null; });   // 손으로 고치면 상자에 보이는 글자로 계산한다
  $('#ptRun').onclick = ptRun;
  $('#ptSolve').onclick = ptSolve;
  $('#ptSolveCopy').onclick = ptSolveCopy;
  $('#ptClear').onclick = ptClear;
  document.querySelectorAll('#ptFmt button').forEach((b) => { b.onclick = () => { pt.fmt = b.dataset.fmt; ptRender(); }; });
  $('#ptCopyAll').onclick = () => ptCopy(null);
  $('#ptXlsx').onclick = ptXlsx;
  $('#ptBdAll').onclick = ptBdAll;
  $('#ptRas').onclick = ptRas;
  $('#ptSay').addEventListener('input', (e) => {
    const k = e.target.dataset.say, g = e.target.dataset.group;
    if (g) pt.say.price[g] = e.target.value; else if (k) pt.say.text[k] = e.target.value;
  });
  $('#ptDeals').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-copy]'), c = e.target.closest('button[data-calc]'), k = e.target.closest('button[data-bd]');
    if (b) ptCopy(Number(b.dataset.copy));
    if (c) ptCalc(Number(c.dataset.calc), c);
    if (k) ptBackdata(Number(k.dataset.bd), k);
  });
}

function ptClear() {
  pt.seq++;
  pt.grid = pt.rows = pt.out = null;
  $('#ptBox').value = ''; $('#ptDeals').innerHTML = ''; $('#ptProg').textContent = '';
  $('#ptResult').classList.add('hidden');
  $('#ptRun').disabled = false;
  pt.sseq++; pt.solved = null; $('#ptSolve').disabled = false;
  pt.say = null; ptBulkStop(); ptGetNotes([]); $('#ptGetProg').textContent = '';
  ptSolveRender();
  $('#ptBox').focus();
}

async function ptRun() {
  const rows = pt.grid || ptTextGrid($('#ptBox').value);
  if (!rows.length) return toast('먼저 Temp DW 행을 붙여 넣어 주세요.', true);
  const my = ++pt.seq, t0 = performance.now(), exact = !!pt.grid;
  $('#ptProg').textContent = '계산 중…';
  $('#ptRun').disabled = true;
  ptBulkStop(); ptGetNotes([]); $('#ptGetProg').textContent = '';
  try {
    const out = await api('/api/paste', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ rows }) });
    if (my !== pt.seq) return;
    Object.assign(pt, { out, rows, exact, took: performance.now() - t0 });
    ptRender();
  } catch (e) {
    if (my === pt.seq) { $('#ptProg').textContent = ''; toast(e.message, true, 8000); }
  } finally { if (my === pt.seq) $('#ptRun').disabled = false; }
}

/* ---- ⑧ 주가 역산 (Backsolve): 붙여 넣은 행에서 주가(DS열)만 바꿔 가며 전체가치 = 발행총액이 되는 주가를 찾는다.
   한 건씩 불러(POST /api/paste/solve) 진행을 보여 준다. 결과는 pt.solved에만 둔다 */
const PT_SOLVE_HEAD = ['건', '평가기준일', '신용등급', '변동성', '현조정행사가격', '발행총액(원)', '넣은 주가', '넣은 주가의 전체가치(원)',
  '역산 주가', '원 단위 주가', '원 단위 주가의 전체가치(원)', '발행총액과 차이(원)', '비고'];
const PT_SOLVE_KEY = 8;                                                     // 굵게 보일 칸 (역산 주가)
const ptPx = (v) => (v == null ? '' : v.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
const ptWon = (v) => {
  if (v == null) return '';
  const m = Math.sign(v) * Math.round(Math.abs(v));
  return m === 0 ? '-' : m < 0 ? `(${Math.abs(m).toLocaleString('en-US')})` : m.toLocaleString('en-US');
};

/** 역산 결과 한 건 → 표 한 줄의 글자들 (화면과 표 복사가 같은 글자를 쓴다) */
function ptSolveRow(d) {
  const c = d.cond || {}, p = d.pasted, s = d.solved, w = d.won;
  return [d.name, c.val_date || '', c.grade || '', c.sigma == null ? '' : (c.sigma * 100).toFixed(2) + '%', ptWon(c.conv_price), ptWon(d.total),
    p ? ptPx(p.S) : '', p ? ptWon(p.fv) : '', ptPx(s.S), w ? ptWon(w.S) : '', w ? ptWon(w.fv) : '', w ? ptWon(w.diff) : '',
    (d.flags || []).map((f) => (f === '정확히 같아지는 주가 없음' ? `${f} (역산 주가에서 차이 ${ptWon(s.diff)}원)` : f)).join(' · ')];
}

async function ptSolve() {
  let rows = pt.grid || ptTextGrid($('#ptBox').value);
  if (!rows.length && pt.fromDocs && pt.rows) rows = pt.rows;              // 위 카드(계약서·평가보고서)의 칸으로 계산한 건
  if (!rows.length) return toast('먼저 Temp DW 행을 붙여 넣어 주세요.', true);
  const my = ++pt.sseq, btn = $('#ptSolve'), t0 = performance.now();
  btn.disabled = true;
  pt.solved = { deals: [], n: 0, skipped: 0, error: null, busy: true, took: 0 };
  ptSolveRender();
  try {
    for (let i = 0; ; i++) {
      const out = await api('/api/paste/solve', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ rows, index: i }) });
      if (my !== pt.sseq) return;
      Object.assign(pt.solved, { n: out.n || 0, skipped: out.skipped || 0 });
      if (out.error || !out.deal) { pt.solved.error = out.error || '역산할 건이 없습니다.'; break; }
      pt.solved.deals.push(out.deal);
      ptSolveRender();
      if (i + 1 >= out.n) break;
    }
  } catch (e) {
    if (my === pt.sseq) toast(e.message, true, 8000);
  } finally {
    if (my === pt.sseq) {
      Object.assign(pt.solved, { busy: false, took: performance.now() - t0 });
      btn.disabled = false;
      ptSolveRender();
    }
  }
}

function ptSolveRender() {
  const s = pt.solved;
  $('#ptSolveCard').classList.toggle('hidden', !s);
  if (!s) return;
  const names = s.deals.map((d, i) => d.name || `${i + 1}번째 줄`);
  const body = s.deals.map((d, i) => {
    if (!d.ok) return `<tr><td>${esc(names[i])}</td><td class="fail" colspan="${PT_SOLVE_HEAD.length - 1}">역산하지 못했습니다 — 표 아래 알림에 적힌 칸을 확인해 주세요</td></tr>`;
    return '<tr>' + ptSolveRow(d).map((v, k) => `<td class="${k === PT_SOLVE_KEY ? 'key' : ''}${String(v).startsWith('(') ? ' neg' : ''}">${esc(v)}</td>`).join('') + '</tr>';
  }).join('');
  $('#ptSolveTable').innerHTML = s.deals.length ? '<tr>' + PT_SOLVE_HEAD.map((h) => `<th>${h}</th>`).join('') + '</tr>' + body : '';
  // 알림 — 같은 글은 한 줄로 묶고 어느 건인지 붙인다 (오류 → 경고 → 안내 순)
  const seen = new Map();
  s.deals.forEach((d, i) => {
    (d.errors || []).map((e) => ['err', e.text]).concat((d.notices || []).map((n) => [n.level === 'warn' ? 'warn' : '', n.text])).forEach(([cls, text]) => {
      const key = cls + '|' + text;
      if (!seen.has(key)) seen.set(key, { cls, text, who: [] });
      seen.get(key).who.push(names[i]);
    });
  });
  const order = { err: 0, warn: 1, '': 2 };
  const lines = [...seen.values()].sort((a, b) => order[a.cls] - order[b.cls]).map((x) =>
    `<li class="${x.cls}">${esc(x.text)}<span class="muted">${x.who.length === s.deals.length && s.deals.length > 1 ? '모든 건' : esc(x.who.join(', '))}</span></li>`);
  if (s.error) lines.unshift(`<li class="err">${esc(s.error)}</li>`);
  $('#ptSolveNotes').innerHTML = lines.join('');
  const okN = s.deals.filter((d) => d.ok).length;
  $('#ptSolveCopy').classList.toggle('hidden', !okN);
  $('#ptSolveProg').textContent = s.busy
    ? `${s.n ? s.n + '건 가운데 ' : ''}${s.deals.length + 1}번째 건 역산 중…`
    : `${s.deals.length}건 가운데 ${okN}건 역산 · ${(s.took / 1000).toFixed(1)}초` + (s.skipped ? ` · ${s.skipped}줄은 넘겼습니다 (한 번에 60건)` : '');
}

/** 표 모양(text/html)과 탭으로 나눈 글자(text/plain)를 함께 클립보드에 담는다 → 담았는지 */
async function ptClip(html, text) {
  try {
    if (navigator.clipboard && window.ClipboardItem) {
      await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]);
      return true;
    }
  } catch (e) { /* 아래 방법으로 다시 */ }
  const put = (e) => { e.clipboardData.setData('text/html', html); e.clipboardData.setData('text/plain', text); e.preventDefault(); };
  document.addEventListener('copy', put, { once: true });
  const done = document.execCommand('copy');
  document.removeEventListener('copy', put);
  return done;
}

async function ptSolveCopy() {
  const deals = ((pt.solved || {}).deals || []).filter((d) => d.ok);
  if (!deals.length) return toast('복사할 표가 없습니다.', true);
  const grid = [PT_SOLVE_HEAD].concat(deals.map(ptSolveRow));
  const box = 'border:1px solid #999;padding:3px 8px;';
  const html = '<table style="border-collapse:collapse;font-size:10pt">' + grid.map((r, ri) => '<tr>' + r.map((v, k) => {
    const st = box + (ri === 0 ? 'text-align:center;font-weight:bold;background:#D9D9D9;' : (k === 0 || k === 12 ? 'text-align:left;' : k < 3 ? 'text-align:center;' : 'text-align:right;')
      + (k === PT_SOLVE_KEY ? 'font-weight:bold;' : '') + (String(v).startsWith('(') ? 'color:#FF0000;' : ''));
    return `<td style="${st}">${esc(v)}</td>`;
  }).join('') + '</tr>').join('') + '</table>';
  const done = await ptClip(html, grid.map((r) => r.join(String.fromCharCode(9))).join(String.fromCharCode(10)));
  toast(done ? `역산 표 ${deals.length}건을 복사했습니다 — 엑셀·한글·워드에 붙여 넣으세요.` : '표를 복사하지 못했습니다. 브라우저가 복사를 막았습니다.', !done, 4000);
}

/** 칸 값 → 화면·복사에 쓰는 글자 (리뷰 보고서 양식: 음수는 괄호, 0은 '-').
    mil = 원 값을 백만 단위로, milw = 같은 값에 '백만'을 붙여, n = 정수, p1·p2 = % */
function ptCell(v, k) {
  if (v === null || v === undefined || v === '') return '';
  if (k === 'mil' || k === 'milw' || k === 'n') {
    const m = k === 'n' ? Math.sign(v) * Math.round(Math.abs(v)) : ptMil(v);
    if (k === 'milw') return m.toLocaleString('en-US') + '백만';
    return m === 0 ? '-' : m < 0 ? `(${Math.abs(m).toLocaleString('en-US')})` : m.toLocaleString('en-US');
  }
  if (k === 'p1' || k === 'p2') {
    const d = k === 'p1' ? 1 : 2, x = Number((v * 100).toFixed(d));
    if (x === 0) return k === 'p1' ? '-' : (0).toFixed(d) + '%';
    return x < 0 ? `(${Math.abs(x).toFixed(d)}%)` : x.toFixed(d) + '%';
  }
  return String(v);
}

function ptTable(grid) {
  const len = (r) => r.reduce((n, [, k]) => n + (PT_SPAN[k] || 1), 0);
  const w = Math.max(...grid.map(len));
  return '<table class="ptrev">' + grid.map((r) => {
    if (!r.length) return `<tr class="gap"><td colspan="${w}"></td></tr>`;
    if (r.length <= 2) return `<tr><td class="name" colspan="${w}">${r.map(([v]) => esc(v)).join(' ')}</td></tr>`;
    const cells = r.map(([v, k]) => {
      const s = esc(ptCell(v, k));
      if (k === 'h') return `<th>${s}</th>`;
      if (k === '') return '<td class="none"></td>';
      if (PT_SPAN[k]) return `<td class="t name2" colspan="${PT_SPAN[k]}">${s}</td>`;
      return `<td class="${PT_NUM[k] ? (s.startsWith('(') ? 'neg' : '') : 't'}">${s}</td>`;
    }).join('');
    return `<tr>${cells}${'<td class="none"></td>'.repeat(w - len(r))}</tr>`;
  }).join('') + '</table>';
}

function ptDealHtml(d, i) {
  const notes = (d.errors || []).map((e) => `<li class="err">${esc(e.text)}</li>`)
    .concat((d.notices || []).slice().sort((a, b) => (a.level === 'warn' ? 0 : 1) - (b.level === 'warn' ? 0 : 1))
      .map((n) => `<li class="${n.level === 'warn' ? 'warn' : ''}">${esc(n.text)}</li>`));
  const title = esc(d.name || `${i + 1}번째 줄`);
  if (!d.ok) {
    return `<div class="card ptdeal"><div class="cardhead">${title} <span class="tag bad">계산하지 못함</span></div><ul class="ptnotes">${notes.join('')}</ul>
      <div class="note">위에 적힌 칸을 Temp DW 시트에서 확인한 뒤 다시 붙여 넣어 주세요. 칸 이름은 DW 시트의 열 글자입니다.</div></div>`;
  }
  const T = d.temp || {};
  let cmp = '<div class="note">이 행에는 Temp가 저장해 둔 결과(U~Y열)가 없어 Temp 값과 견주지 못했습니다.</div>';
  if (T.has) {
    const gap = (c) => (T.exact ? c.diff / 1e6 : ptMil(c.ours) - ptMil(c.temp));
    const gapText = (c) => ptSigned(gap(c), T.exact ? 1 : 0);
    const pct = (c) => (T.exact ? c.pct : (ptMil(c.temp) ? (ptMil(c.ours) - ptMil(c.temp)) / ptMil(c.temp) : null));
    const rows = T.rows.map((c) => `<tr><td>${esc(c.name)}</td><td>${ptCell(c.ours, 'mil')}</td><td>${ptCell(c.temp, 'mil')}</td>
      <td class="${c.same ? '' : 'big'}">${gapText(c)}</td><td>${pct(c) == null ? '' : ptSigned(pct(c) * 100, 2) + '%'}</td>
      <td class="look">${c.same ? '' : esc(c.look)}</td></tr>`).join('');
    const verdict = T.same
      ? `<span class="tag good">Temp 저장값과 같음</span> <span class="muted">${T.rows.length}칸 모두 백만 원 단위까지 같습니다.</span>`
      : `<span class="tag warn">Temp 저장값과 다름</span> <span class="muted">${T.rows.filter((c) => !c.same).map((c) => `${esc(c.name)} ${gapText(c)}백만`).join(' · ')}</span>`;
    cmp = `<div class="ptcmp"><div>Temp 저장값(U~Y열)과 비교 ${verdict}</div><div class="scroll"><table class="res">
      <tr><th>구분</th><th>이 화면(백만)</th><th>Temp 저장값(백만)</th><th>차이(백만)</th><th>차이율</th><th style="text-align:left">차이가 나면 먼저 볼 칸</th></tr>${rows}</table></div>`
      + (T.exact ? '' : '<div class="note">붙여 넣은 값이 백만 단위로 반올림돼 있어 그보다 작은 차이는 볼 수 없습니다. 엑셀에서 바로 복사해 붙이면 원 단위까지 견줍니다.</div>') + '</div>';
  }
  return `<div class="card ptdeal"><div class="cardhead">${title}<span class="muted">계산 ${(d.ms / 1000).toFixed(2)}초 · 격자 ${d.steps}단계</span></div>
    ${notes.length ? `<ul class="ptnotes">${notes.join('')}</ul>` : ''}
    <div class="scroll">${ptTable(d.tables[pt.fmt])}</div>
    <div class="scbar"><button data-copy="${i}">표 복사</button>${d.so ? '' : `<button data-calc="${i}">계산 과정 엑셀 받기</button>`}<button data-bd="${i}">Backdata 엑셀 받기</button>
      <span class="muted">${d.so ? 'Backdata 엑셀 = Temp가 주식선택권에 내려 주는 Backdata 양식(결과값·S_vol·Bootstrap·SO 격자·주가 격자, 값만)'
    : `계산 과정 엑셀 = 이항격자를 엑셀 수식으로 다시 푼 파일(탭 ①과 같은 것) · 격자 ${d.steps}단계${d.steps > 300 ? ' — 만드는 데 수십 초, 파일이 큽니다' : ''}
        · Backdata 엑셀 = Temp가 내려 주는 Backdata 양식(결과값·S_vol·Bootstrap·격자 6장, 값만) — Call이 없는 건만`}</span></div>
    <ul class="ptnotes hidden" data-bdnotes="${i}"></ul>
    ${cmp}
    <details><summary>이 행에서 읽은 값 ${d.inputs.length}칸 (DW 열 글자 · 머리글 · 값)</summary>
      <div class="ptins">${d.inputs.map((x) => `<span><b>${esc(x.cell)}</b>${esc(x.head)}<i>${esc(x.value)}</i></span>`).join('')}</div></details></div>`;
}

/** Backdata 엑셀 — Temp가 내려 주는 Backdata 파일과 같은 시트·같은 칸 자리에 값만 적은 파일. 붙여 넣은 행만 보낸다.
 *  S_vol 주가표는 행의 유사기업 종목코드(FM~FX열)로 야후 수정종가를 받아 채운다 — 이 화면에서 시세를 부르는 곳은 여기뿐이다.
 *  비워 둔 칸·다시 계산한 변동성 같은 알림은 응답 머리글(X-Notes)로 받아 그 건 카드에 적는다 */
async function ptBackdata(i, btn) {
  const d = ((pt.out || {}).deals || [])[i];
  if (!pt.rows || !d || !d.ok) return toast('Backdata 엑셀을 만들 건이 없습니다.', true);
  const label = btn.textContent, box = document.querySelector(`#ptDeals [data-bdnotes="${i}"]`);
  btn.disabled = true; btn.textContent = '만드는 중…';
  if (d.steps > 300) toast(`격자가 ${d.steps}단계라 파일이 큽니다. 유사기업 주가를 받아 만드는 데 수십 초 걸릴 수 있습니다.`, false, 6000);
  try {
    const r = await ptBackdataOf(pt.rows, i, ptSayFor(d));
    const said = ptSaid(r);
    await saveFile(r, 'backdata.xlsx');
    if (box) {
      box.innerHTML = said.map((t) => `<li class="${PT_WARN.test(t) ? 'warn' : ''}"><b>Backdata</b>${esc(t)}</li>`).join('');
      box.classList.toggle('hidden', !said.length);
    }
  } catch (e) { toast(e.message, true, 8000); }
  btn.disabled = false; btn.textContent = label;
}

/* ---- ⑧ 전 건 한 번에 받기: Backdata ZIP · RAS 추정치 엑셀 */
const PT_WARN = /받지 못했|읽지 못해|뿐입니다|비워 두었/;
const ptBackdataOf = (rows, index, texts) => api('/api/paste/backdata', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ rows, index, texts }) });
function ptSaid(r) {
  try { return JSON.parse(decodeURIComponent(r.headers.get('x-notes') || '[]')); } catch (e) { return []; }      // 알림 없이 파일만 받는다
}
const ptOkDeals = () => ((pt.out || {}).deals || []).map((d, i) => ({ d, i })).filter((x) => x.d.ok);
/** 건 → 묶음 이름 (평가기준일이 발행일이면 발행일 측정, 아니면 그 날짜의 후속측정) */
const ptGroupOf = (d) => (d.cond.val_date === d.cond.issue_date ? '발행일 측정' : `${d.cond.val_date} 후속측정`);
const ptGroups = (list) => {
  const m = new Map();
  list.forEach(({ d }) => m.set(ptGroupOf(d), (m.get(ptGroupOf(d)) || 0) + 1));
  return [...m].sort(([a], [b]) => (a === '발행일 측정' ? -1 : b === '발행일 측정' ? 1 : a < b ? -1 : 1));
};

/** Backdata 설명 글 칸. 적은 글은 pt.say에만 두고, 발행회사가 바뀌면 양식의 글로 되돌린다 — 앞 회사에 적은 글이 다음 회사 파일에 들어가지 않게 */
function ptSayRender() {
  const list = ptOkDeals(), base = (pt.out || {}).texts || {};
  const who = [...new Set(list.map(({ d }) => d.company || d.name))].sort().join('|');
  if (!pt.say || pt.say.who !== who) {
    pt.say = { who, text: { asset: base.asset || '', grade: base.grade || '', rate: base.rate || '', drop: '' }, price: {} };
    $('#ptSayBox').open = list.length > 1;             // 한 건이면 접어 두고, 여러 건이면 펴서 묶음마다 다른 글을 보게 한다
  }
  const line = (label, cell, attr, value, hint) => `<label><span>${esc(label)}<i>${cell}</i></span>
    <input type="text" ${attr} value="${esc(value)}" maxlength="500" autocomplete="off" spellcheck="false" placeholder="${esc(hint || '비우면 빈칸으로 둡니다')}"></label>`;
  const t = pt.say.text;
  $('#ptSay').innerHTML = line('행사자산', 'M14', 'data-say="asset"', t.asset)
    + ptGroups(list).map(([g, n]) => line(`주가 · ${g} ${n}건`, 'N25', `data-group="${esc(g)}"`, pt.say.price[g] ?? base.price ?? '')).join('')
    + line('신용등급', 'N27', 'data-say="grade"', t.grade)
    + line('이자율', 'N28', 'data-say="rate"', t.rate)
    + line('명칭에서 뺄 글자', '파일 이름 · B3 · M8', 'data-say="drop"', t.drop, '예: _검토용 (명칭에 붙여 둔 메모를 빼고 싶을 때만)');
}
const ptSayFor = (d) => ({ ...pt.say.text, price: pt.say.price[ptGroupOf(d)] ?? ((pt.out || {}).texts || {}).price ?? '' });

/** 알림 — [건 이름, 글, 종류] 목록. 같은 글은 한 줄로 묶고, 확인할 것이 아닌 안내는 접어 둔다 */
function ptGetNotes(items, total) {
  const seen = new Map();
  items.forEach(([who, text, cls]) => {
    const key = cls + '|' + text;
    if (!seen.has(key)) seen.set(key, { cls, text, who: [] });
    if (who) seen.get(key).who.push(who);
  });
  const li = (x) => `<li class="${x.cls}">${esc(x.text)} <span class="muted">${x.who.length > 1 && x.who.length === total ? '모든 건' : esc(x.who.join(', '))}</span></li>`;
  const all = [...seen.values()], first = all.filter((x) => x.cls), rest = all.filter((x) => !x.cls);
  const box = $('#ptGetNotes');
  box.innerHTML = first.sort((a, b) => (a.cls < b.cls ? -1 : a.cls > b.cls ? 1 : 0)).map(li).join('')
    + (rest.length ? `<li><details><summary>만든 파일의 안내 ${rest.length}가지</summary><ul class="ptnotes">${rest.map(li).join('')}</ul></details></li>` : '');
  box.classList.toggle('hidden', !all.length);
}

const PT_CRC = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
  return t;
})();
/** 파일 여러 개 → ZIP 하나. 안에 든 엑셀은 이미 압축돼 있어 그대로 담는다 (이름은 UTF-8) */
function ptZip() {
  const enc = new TextEncoder(), parts = [], dir = [], names = new Set(), now = new Date();
  const time = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const date = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  const head = (sig, size, fill) => { const b = new DataView(new ArrayBuffer(size)); b.setUint32(0, sig, true); fill(b); return new Uint8Array(b.buffer); };
  const z = {
    count: 0, size: 0,
    add(name, u8) {
      const dot = name.lastIndexOf('.'), stem = name.slice(0, dot), ext = name.slice(dot);
      for (let k = 2; names.has(name.toLowerCase()); k++) name = `${stem} (${k})${ext}`;                     // 명칭이 같은 건
      names.add(name.toLowerCase());
      let crc = 0xFFFFFFFF;
      for (let i = 0; i < u8.length; i++) crc = PT_CRC[(crc ^ u8[i]) & 255] ^ (crc >>> 8);
      crc = (crc ^ 0xFFFFFFFF) >>> 0;
      const nm = enc.encode(name), at = z.size;
      const body = (b, o) => {
        [20, 0x0800, 0, time, date].forEach((v, k) => b.setUint16(o + 2 * k, v, true));
        [crc, u8.length, u8.length].forEach((v, k) => b.setUint32(o + 10 + 4 * k, v, true));
        b.setUint16(o + 22, nm.length, true);
      };
      parts.push(head(0x04034b50, 30, (b) => body(b, 4)), nm, new Blob([u8]));
      dir.push(head(0x02014b50, 46, (b) => { b.setUint16(4, 20, true); body(b, 6); b.setUint32(42, at, true); }), nm);
      z.size += 30 + nm.length + u8.length; z.count++;
    },
    blob() {
      const len = dir.reduce((n, x) => n + x.length, 0);
      const end = head(0x06054b50, 22, (b) => { b.setUint16(8, z.count, true); b.setUint16(10, z.count, true); b.setUint32(12, len, true); b.setUint32(16, z.size, true); });
      return new Blob([...parts, ...dir, end], { type: 'application/zip' });
    },
  };
  return z;
}
const ptStamp = () => {
  const d = new Date(), p = (n) => String(n).padStart(2, '0');
  return p(d.getFullYear() % 100) + p(d.getMonth() + 1) + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds());
};
const ptTook = (ms) => (ms < 60000 ? `${Math.max(1, Math.round(ms / 1000))}초` : `${Math.floor(ms / 60000)}분 ${Math.round((ms % 60000) / 1000)}초`);
function ptBulkStop() { if (pt.bulk) pt.bulk.stop = true; }

/** 계산된 건 모두 → Backdata 엑셀 한 건씩 만들어 ZIP 하나로. 만드는 중에 다시 누르면 멈춘다 */
async function ptBdAll() {
  if (pt.bulk) return ptBulkStop();
  const list = ptOkDeals(), rows = pt.rows, btn = $('#ptBdAll'), prog = $('#ptGetProg');
  if (!rows || !list.length) return toast('Backdata 엑셀을 만들 건이 없습니다.', true);
  const texts = list.map(({ d }) => ptSayFor(d)), drop = texts[0].drop;               // 누른 때의 글로 끝까지 만든다
  if (drop && !list.some(({ d }) => d.name.includes(drop))) return toast(`'${drop}' 글자가 든 명칭이 없습니다. '명칭에서 뺄 글자' 칸을 확인해 주세요.`, true, 6000);
  const job = pt.bulk = { stop: false }, label = btn.textContent, t0 = performance.now();
  const zip = ptZip(), notes = [], folders = ptGroups(list).length > 1;
  btn.textContent = '멈추기';
  ptGetNotes([]);
  for (let k = 0; k < list.length && !job.stop; k++) {
    const { d, i } = list[k], left = k ? (performance.now() - t0) / k * (list.length - k) : 0;
    prog.textContent = `${list.length}건 가운데 ${k + 1}번째 만드는 중…` + (k > 1 ? ` · 약 ${ptTook(left)} 남음` : '');
    try {
      const r = await ptBackdataOf(rows, i, texts[k]);
      const u8 = new Uint8Array(await (await r.blob()).arrayBuffer());
      zip.add((folders ? ptGroupOf(d) + '/' : '') + fileNameOf(r, 'backdata.xlsx'), u8);
      ptSaid(r).filter((t) => !t.startsWith('결과값 시트의 설명 글')).forEach((t) => notes.push([d.name, t, PT_WARN.test(t) ? 'warn' : '']));
    } catch (e) { notes.push([d.name, `만들지 못했습니다 — ${e.message}`, 'err']); }
  }
  btn.textContent = label;
  pt.bulk = null;
  if (job.stop) { if (pt.out && pt.rows === rows) prog.textContent = '멈췄습니다. 파일은 받지 않았습니다.'; return; }
  ptGetNotes(notes, zip.count);
  prog.textContent = `${list.length}건 가운데 ${zip.count}건 · ${(zip.size / 1e6).toFixed(0)}MB · ${ptTook(performance.now() - t0)}`;
  if (!zip.count) return toast('만든 파일이 없습니다. 아래 알림을 확인해 주세요.', true, 6000);
  saveBlob(zip.blob(), `Backdata_${zip.count}건_${ptStamp()}.zip`, 60000);
}

/** RAS 추정치 엑셀 — 화면이 계산한 값을 Temp DW U~AA열 차례로. 붙여 넣은 줄 순서·빈 줄 자리를 지킨다 */
async function ptRas() {
  const deals = (pt.out || {}).deals || [], btn = $('#ptRas');
  if (!pt.rows || !deals.some((d) => d.ok)) return toast('RAS 추정치 엑셀로 받을 건이 없습니다.', true);
  btn.disabled = true;
  try {
    const done = deals.map((d) => (d.ok ? { fv: ['전체가치', '일반사채', 'Put', '전환권', 'Call'].map((k) => d.lines[k].fv), code: d.cond.code } : null));
    await saveFile(await api('/api/paste/ras', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ rows: pt.rows, deals: done }) }), 'RAS추정치.xlsx');
  } catch (e) { toast(e.message, true, 8000); }
  btn.disabled = false;
}

function ptRender() {
  const out = pt.out;
  if (!out) return;
  document.querySelectorAll('#ptFmt button').forEach((b) => b.classList.toggle('on', b.dataset.fmt === pt.fmt));
  const deals = out.deals || [], okN = deals.filter((d) => d.ok).length;
  $('#ptProg').textContent = out.error ? '' : `${deals.length}건 가운데 ${okN}건 계산 · ${(pt.took / 1000).toFixed(1)}초`
    + (pt.exact ? ' · 엑셀 칸의 실제 값으로 계산' : ' · 상자에 보이는 글자로 계산') + (out.header ? ' · 머리글 이름으로 칸을 맞춤' : '')
    + (out.skipped ? ` · ${out.skipped}줄은 넘겼습니다 (한 번에 60건)` : '');
  $('#ptResult').classList.remove('hidden');
  $('#ptBar').classList.toggle('hidden', !okN);
  $('#ptCopyAll').classList.toggle('hidden', okN < 2);
  $('#ptGet').classList.toggle('hidden', !okN);
  ptSayRender();
  $('#ptDeals').innerHTML = out.error
    ? `<div class="card ptdeal"><div class="cardhead">읽지 못했습니다 <span class="tag bad">계산하지 못함</span></div><ul class="ptnotes"><li class="err">${esc(out.error)}</li></ul></div>`
    : deals.map(ptDealHtml).join('');
}

/** 표 복사 — 표 모양(text/html)과 탭으로 나눈 글자(text/plain)를 함께 담는다. 엑셀·한글·워드에 붙이면 칸이 나뉜다 */
function ptCopyParts(deals) {
  const box = 'border:1px solid #999;padding:3px 8px;';
  const lines = [];
  let html = '<table style="border-collapse:collapse;font-size:10pt">';
  deals.forEach((d, i) => {
    if (i) { html += '<tr><td></td></tr><tr><td></td></tr>'; lines.push('', ''); }
    d.tables[pt.fmt].forEach((r) => {
      const texts = r.map(([v, k]) => ptCell(v, k));
      lines.push(r.map(([, k], ci) => texts[ci] + '\t'.repeat((PT_SPAN[k] || 1) - 1)).join('\t'));   // 두 칸짜리는 빈 칸을 하나 더
      const top = r.length && r[0][0] === '구분', end = r.length && r[0][0] === 'Call';                // 리뷰 보고서처럼 표 위·아래는 굵은 줄
      html += '<tr>' + (r.length ? r.map(([v, k], ci) => {
        const boxed = r.length > 2 && k !== '';
        const st = (boxed ? box + (top ? 'border-top:2px solid #000;' : '') + (end ? 'border-bottom:2px solid #000;' : '') : '')
          + (k === 'h' ? 'text-align:center;' + (v === '전체가치' ? 'font-weight:bold;background:#D9D9D9;' : '')
            : PT_NUM[k] ? 'text-align:right;' + (texts[ci].startsWith('(') ? 'color:#FF0000;' : '') : boxed ? 'text-align:center;' : '')
          + (!boxed || PT_SPAN[k] ? 'font-weight:bold;' : '');
        return `<td style="${st}"${PT_SPAN[k] ? ` colspan="${PT_SPAN[k]}"` : ''}>${esc(texts[ci])}</td>`;
      }).join('') : '<td></td>') + '</tr>';
    });
  });
  return { html: html + '</table>', text: lines.join('\n') };
}

async function ptCopy(i) {
  const all = ((pt.out || {}).deals || []);
  const deals = (i == null ? all : [all[i]]).filter((d) => d && d.ok);
  if (!deals.length) return toast('복사할 표가 없습니다.', true);
  const { html, text } = ptCopyParts(deals);
  let done = false;
  try {
    if (navigator.clipboard && window.ClipboardItem) {
      await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]);
      done = true;
    }
  } catch (e) { /* 아래 방법으로 다시 */ }
  if (!done) {
    const put = (e) => { e.clipboardData.setData('text/html', html); e.clipboardData.setData('text/plain', text); e.preventDefault(); };
    document.addEventListener('copy', put, { once: true });
    done = document.execCommand('copy');
    document.removeEventListener('copy', put);
  }
  toast(done ? `표 ${deals.length}개를 복사했습니다 — 엑셀·한글·워드에 붙여 넣으세요.` : '표를 복사하지 못했습니다. 브라우저가 복사를 막았습니다.', !done, 4000);
}

async function ptXlsx() {
  if (!pt.rows || !((pt.out || {}).deals || []).some((d) => d.ok)) return toast('엑셀로 받을 표가 없습니다.', true);
  const btn = $('#ptXlsx');
  btn.disabled = true;
  try {
    const r = await api('/api/paste/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ rows: pt.rows, fmt: pt.fmt }) });
    await saveFile(r, '리뷰표.xlsx');
  } catch (e) { toast(e.message, true, 8000); }
  btn.disabled = false;
}

/** 계산 과정 엑셀 — 그 건의 이항격자를 엑셀 수식으로 (탭 ①의 [계산 과정 엑셀 받기]와 같은 파일). 붙여 넣은 행만 보낸다 */
async function ptCalc(i, btn) {
  const d = ((pt.out || {}).deals || [])[i];
  if (!pt.rows || !d || !d.ok) return toast('계산 과정 엑셀을 만들 건이 없습니다.', true);
  const label = btn.textContent;
  btn.disabled = true; btn.textContent = '만드는 중…';
  if (d.steps > 300) toast(`격자가 ${d.steps}단계라 만드는 데 수십 초 걸립니다. 받은 파일은 엑셀이 여는 데도 시간이 걸립니다.`, false, 6000);
  try {
    const r = await api('/api/paste/calc', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ rows: pt.rows, index: i }) });
    await saveFile(r, '계산과정.xlsx');
  } catch (e) { toast(e.message, true, 8000); }
  btn.disabled = false; btn.textContent = label;
}

/* ------------------------------------------------------------ ⑨ 후속사건 점검: 보고기간말 뒤 공시 → 묶음·주요 금액·K-IFRS 제1010호 문단 */
const ss = { list: [], evs: [], running: false, stop: false, ready: false };
const SS_PILL = { bad: 'bad', warn: 'warn' };          // 색은 묶음만 뜻한다 (그 밖은 회색)
const ssPill = (tone, text) => `<span class="bkpill ${SS_PILL[tone] || ''}">${esc(text)}</span>`;
const ssEmpty = (r) => (r.blank ? `${r.blank} 칸이 '-'` : r.missing ? '금액을 읽지 못함' : r.no_field ? '청구금액 칸 없음' : r.skipped ? '원문을 읽지 않음 (한도)' : r.failed ? '원문을 받지 못함' : '');
function ssInit() {
  if (ss.ready) return;
  ss.ready = true;
  $('#ssStart').onclick = ssRun;
  $('#ssStop').onclick = () => { ss.stop = true; $('#ssProg').textContent += ' — 중지하는 중…'; };
  $('#ssCsv').onclick = ssCsv;
  $('#ssNames').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); ssRun(); } });
  $('#ssTable').addEventListener('click', (e) => {
    if (evClick(ss.evs, e)) return;
    const tr = e.target.closest('tr[data-i]');
    if (tr && !e.target.closest('a')) { const z = ss.list[+tr.dataset.i]; z.open = !z.open; ssRender(); }
  });
}
async function ssRun() {
  if (ss.running) return;
  const names = [...new Set($('#ssNames').value.split(/[,\n]/).map((s) => s.trim()).filter(Boolean))];
  if (!names.length) { toast('회사 이름을 넣어 주세요.', true); return; }
  if (names.length > 10) { toast('공시 원문을 여러 건 읽기 때문에 한 번에 10곳까지만 됩니다 (DART 하루 조회 한도).', true, 6000); return; }
  const end = $('#ssEnd').value, until = $('#ssUntil').value;
  if (end && until && until <= end) { toast('끝 날은 보고기간말보다 뒤여야 합니다.', true); return; }
  ss.running = true; ss.stop = false;
  ss.list = names.map((name) => ({ name, open: names.length === 1 }));
  $('#ssStart').disabled = true; $('#ssStop').disabled = false; $('#ssResult').classList.remove('hidden');
  const t0 = Date.now();
  let done = 0;
  const prog = () => { $('#ssProg').textContent = `${done}/${names.length}곳 · ${Math.round((Date.now() - t0) / 1000)}초`; };
  ssRender(); prog();
  for (const z of ss.list) {
    if (ss.stop) break;
    z.state = '공시 목록과 원문을 읽는 중… (회사마다 5~40초)'; ssRender();
    try {
      const c = await bkFind(z.name);
      if (!c) throw new Error('회사를 찾지 못했습니다.');
      const qs = new URLSearchParams({ corp_code: c.corp_code });
      if (end) qs.set('end', end);
      if (until) qs.set('until', until);
      z.o = await api('/api/subseq?' + qs);
      ssSeen(z);
      z.state = '';
    } catch (e) { z.state = '못함: ' + e.message; }
    done += 1; prog(); ssRender();
  }
  $('#ssProg').textContent += ss.stop ? ' — 중지됨' : ' — 완료';
  ss.running = false;
  $('#ssStart').disabled = false; $('#ssStop').disabled = true;
}
function ssSeen(z) {                  // 지난번 점검 때의 공시(접수번호)와 견줘 '새로'를 단다 — 이 PC 브라우저에만 남는다
  const o = z.o, key = `subseq.seen.${o.corp.corp_code}.${o.end}`;
  let before = null;
  try { before = JSON.parse(localStorage.getItem(key) || 'null'); } catch (e) { before = null; }
  const seen = new Set((before && before.rcs) || []);
  o.rows.forEach((r) => { r.isNew = !!before && !seen.has(r.rc); });
  z.newN = o.rows.filter((r) => r.isNew).length;
  z.last = before ? before.at : null;
  const now = new Date(), p2 = (n) => String(n).padStart(2, '0');
  const at = `${now.getFullYear()}-${p2(now.getMonth() + 1)}-${p2(now.getDate())} ${p2(now.getHours())}:${p2(now.getMinutes())}`;
  try { localStorage.setItem(key, JSON.stringify({ at, rcs: o.rows.map((r) => r.rc) })); } catch (e) { /* 기억하지 못해도 결과는 보인다 */ }
}
function ssRow(r, E) {
  const tags = [r.sub ? '종속회사' : '', r.fixes ? `정정 ${r.fixes}번 반영` : (r.fixed ? '정정 공시' : ''), r.withdrawn ? '철회' : ''].filter(Boolean);
  const say = r.amt_raw ? `${r.kind} ${r.amt_label} ${r.amt_raw}원` : r.kind;
  const title = r.ev ? evA(E, { t: r.title, rc: r.ev.rc, marks: r.ev.marks, say }, r.ev.t) : esc(r.title);
  const amt = r.amount != null
    ? `${fdEok(r.amount)} ${evA(E, { t: '근거', rc: r.ev.rc, marks: r.ev.marks, say }, r.ev.t)}<small>${esc(r.amt_label || '')} ${esc(r.amt_raw || '')}원</small>`
      + (r.ratio != null ? `<small>${esc(r.ratio_label)} ${esc(r.ratio_raw)}%</small>` : '')
    : `<span class="muted">${esc(ssEmpty(r) || '-')}</span>`;
  return `<tr class="lsrow"><td class="l">${esc(r.date)}${r.isNew ? '<span class="ssnew">새로</span>' : ''}</td>
    <td class="l">${ssPill(r.tone, r.gname)}<small>${esc(r.kind)}</small></td>
    <td class="l">${title}${tags.length ? `<small>${esc(tags.join(' · '))}</small>` : ''}${r.detail.map(([k, v]) => `<small>${esc(k)}: ${esc(v)}</small>`).join('')}${r.note ? `<small class="ssnote">${esc(r.note)}</small>` : ''}</td>
    <td>${amt}</td>
    <td class="l see">${esc(r.see)}</td></tr>`;
}
function ssDetail(z) {
  const o = z.o, E = ss.evs, all = o.rows.length + o.other.length + (o.audit ? 1 : 0);
  const say = `${esc(o.how)} ${esc(o.end)}의 다음 날부터 ${esc(o.until)}까지 공시 <b>${all}건</b> 가운데 <b>${o.rows.length}건</b>을 묶음으로 나눴습니다.`
    + (o.audit ? ` 감사보고서 제출 공시는 <b>${esc(o.audit.date)}</b>입니다.` : ' 기간 안에 이 회사의 감사보고서 제출 공시는 없습니다.');
  const line = o.audit ? `<tr class="ssline"><td colspan="5" class="l">${esc(o.audit.date)} ${evA(E, { t: '감사보고서 제출', rc: o.audit.rc }, o.audit.t)}
    — 이 선 아래는 그 해 감사의 후속사건 기간이 끝난 뒤입니다 (선은 공시일이라 감사보고서일·재무제표 발행승인일과 며칠 다를 수 있음)</td></tr>` : '';
  let drawn = !line;
  const rows = o.rows.map((r) => {
    const pre = !drawn && r.after ? line : '';
    if (pre) drawn = true;
    return pre + ssRow(r, E);
  }).join('') + (drawn ? '' : line);
  return `<p class="bksay">${say}</p>
    ${o.notes.length ? `<ul class="lswhy">${o.notes.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>` : ''}
    ${o.rows.length ? `<div class="scroll"><table class="sctable bkser lsrows ssrows"><tr><th class="l">공시일</th><th class="l">묶음</th><th class="l">공시 제목</th><th>주요 금액</th>
      <th class="l">볼 곳 (K-IFRS 제1010호)</th></tr>${rows}</table></div>` : '<p class="muted">묶음에 드는 공시를 찾지 못했습니다.</p>'}
    ${o.other.length ? `<details><summary>그 밖의 공시 ${o.other.length}건 (정기보고서·주총·지분 보고 등)</summary>
      <ul class="lswhy">${o.other.map((x) => `<li>${esc(x.date)} ${evA(E, { t: x.title, rc: x.rc })}</li>`).join('')}</ul></details>` : ''}
    <p class="muted">공시 제목이나 '근거'를 누르면 원문 창이 열리고 읽은 금액에 형광펜이 칠해집니다. 수정할 사건인지 공시할 사건인지는 정하지 않습니다. ${esc(o.basis)}</p>`;
}
function ssRender() {
  ss.evs = [];
  $('#ssTable').innerHTML = '<tr><th class="l">회사</th><th class="l">기간</th><th class="l">묶음별 건수</th><th>새로</th></tr>'
    + ss.list.map((z, i) => {
      if (!z.o) return `<tr><td class="l">${esc(z.name)}</td><td colspan="3" class="l muted">${esc(z.state || '기다리는 중')}</td></tr>`;
      const o = z.o;
      const chips = o.groups.filter((g) => o.counts[g.g]).map((g) => `<span>${ssPill(g.tone, `${g.name} ${o.counts[g.g]}`)}</span>`).join('');
      return `<tr data-i="${i}" class="bkrow"><td class="l">${z.open ? '▾' : '▸'} <b>${esc(o.corp.corp_name)}</b><small>${esc(o.corp.stock_code || '')}</small></td>
        <td class="l">${esc(o.start)} ~ ${esc(o.until)}<small>보고기간말 ${esc(o.end)}${o.audit ? ` · 감사보고서 제출 ${esc(o.audit.date)}` : ''}</small></td>
        <td class="l lshot">${chips || '<span class="muted">묶음에 드는 공시 없음</span>'}</td>
        <td>${z.last ? `${z.newN}건` : '-'}<small>${z.last ? `지난 점검(${esc(z.last)}) 뒤` : '처음 점검'}</small></td></tr>`
        + (z.open ? `<tr class="bkdetail"><td colspan="4"><div class="bkdin">${ssDetail(z)}</div></td></tr>` : '');
    }).join('');
}
function ssCsv() {
  const ok = ss.list.filter((z) => z.o);
  if (!ok.length) { toast('저장할 결과가 없습니다.', true); return; }
  const q = (x) => `"${String(x == null ? '' : x).replace(/"/g, '""')}"`;
  const H = ['회사', '종목코드', '점검일', '보고기간말', '기간 시작', '기간 끝', '감사보고서 제출 공시일', '구분', '공시일', '묶음', '종류', '공시 제목', '종속회사',
    '정정 반영(번)', '철회', '감사보고서 제출 뒤', '새로', '금액(원)', '금액 칸', '비율(%)', '비율 칸', '설명', '볼 곳 (K-IFRS 제1010호)', '메모', '근거 공시 (DART 접수번호)'];
  const lines = [H.map(q).join(',')];
  ok.forEach((z) => {
    const o = z.o;
    const head = { 회사: o.corp.corp_name, 종목코드: o.corp.stock_code, 점검일: o.asof, 보고기간말: o.end, '기간 시작': o.start, '기간 끝': o.until,
      '감사보고서 제출 공시일': o.audit ? o.audit.date : '' };
    const put = (x) => lines.push(H.map((h) => q({ ...head, ...x }[h])).join(','));
    o.rows.forEach((r) => put({ 구분: '묶음', 공시일: r.date, 묶음: r.gname, 종류: r.kind, '공시 제목': r.title, 종속회사: r.sub ? '예' : '', '정정 반영(번)': r.fixes || '',
      철회: r.withdrawn ? '예' : '', '감사보고서 제출 뒤': r.after ? '예' : '', 새로: r.isNew ? '예' : '', '금액(원)': r.amount != null ? Math.round(r.amount) : ssEmpty(r),
      '금액 칸': r.amt_label, '비율(%)': r.ratio_raw, '비율 칸': r.ratio_label, 설명: r.detail.map(([k, v]) => `${k}: ${v}`).join(' / '), '볼 곳 (K-IFRS 제1010호)': r.see,
      메모: r.note, '근거 공시 (DART 접수번호)': r.rc }));
    if (o.audit) put({ 구분: '감사보고서 제출', 공시일: o.audit.date, '공시 제목': o.audit.t, '근거 공시 (DART 접수번호)': o.audit.rc });
    o.other.forEach((x) => put({ 구분: '그 밖의 공시', 공시일: x.date, '공시 제목': x.title, '근거 공시 (DART 접수번호)': x.rc }));
    o.notes.forEach((s) => put({ 구분: '자료 메모', 메모: s }));
    put({ 구분: '근거 자료', '공시 제목': 'DART 공시 목록과 원문', 메모: `${o.basis} 수정할 사건인지 공시할 사건인지는 정하지 않았습니다.` });
  });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));
  a.download = `후속사건점검_${ok[0].o.asof}.csv`;               // 맨 앞 ﻿는 엑셀이 한글을 알아보게 하는 표시(BOM)
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

/* ------------------------------------------------------------ ⑪ 중점 이슈 판정: 금감원 2026년 중점심사 회계이슈 네 가지 → 이슈마다 해당·살펴볼 것·해당 없음·읽지 못함 */
const fc = { list: [], evs: [], running: false, stop: false, ready: false };
const FC_PILL = { hit: 'bad', look: 'warn', none: 'good', unread: '' };      // 해당 = 빨강 · 살펴볼 것 = 노랑 · 해당 없음 = 초록 · 읽지 못함 = 회색
const FC_LABEL = { hit: '해당', look: '살펴볼 것', none: '해당 없음', unread: '읽지 못함' };
const FC_SHORT = { fx: '국외 매출·매출채권', inv: '재고자산 평가손실', ip: '투자부동산', prov: '충당부채·우발부채' };
const FC_NO = ['', '①', '②', '③', '④'];
const FC_MARKET = { Y: '유가증권시장', K: '코스닥시장', N: '코넥스시장', E: '기타법인' };
const fcPill = (I) => `<span class="bkpill ${FC_PILL[I.v] || ''}">${esc(I.label)}</span>`;
const fcCount = (o) => ['hit', 'look', 'none', 'unread'].filter((v) => o.counts[v]).map((v) => `${FC_LABEL[v]} ${o.counts[v]}`).join(' · ');
const fcRep = (o) => (o.report && o.report.rc ? `${o.report.t}${o.basis ? ` · ${o.basis}` : ''}` : '정기보고서 없음');
function fcInit() {
  if (fc.ready) return;
  fc.ready = true;
  $('#fcStart').onclick = fcRun;
  $('#fcStop').onclick = () => { fc.stop = true; $('#fcProg').textContent += ' — 중지하는 중…'; };
  $('#fcCsv').onclick = fcCsv;
  $('#fcNames').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); fcRun(); } });
  $('#fcTable').addEventListener('click', (e) => {
    if (evClick(fc.evs, e)) return;
    const tr = e.target.closest('tr[data-i]');
    if (tr && !e.target.closest('a')) { const z = fc.list[+tr.dataset.i]; z.open = !z.open; fcRender(); }
  });
  fcRulesInit();
}
/* 기준표: 판정하기 전에도 네 이슈의 기준을 바로 보여 준다 (글은 focus.criteria — 판정이 쓰는 같은 상수, ④ 기준표와 같은 모양).
   판정을 시작하면 결과가 바로 보이게 접고, 손으로 여닫은 뒤로는 그대로 둔다 */
function fcRulesDraw(o) {
  const sig = JSON.stringify(o);
  if (sig === fc.rulesSig) return;
  fc.rulesSig = sig;
  const li = (xs) => xs.map((x) => `<li>${esc(x)}</li>`).join('');
  const cell = (xs, h) => (xs.length
    ? `<td data-h="${esc(h)}">${xs.length > 1 ? `<ul>${li(xs)}</ul>` : esc(xs[0])}</td>`
    : `<td class="none" data-h="${esc(h)}">—</td>`);
  const rows = o.rows.map((r) => `<tr><td><b>${FC_NO[r.no]} ${esc(r.name)}</b><small>${esc(r.ind)}</small></td>`
    + `<td data-h="${esc(o.cols[0])}">“${esc(r.select)}”</td>${cell(r.hit, o.cols[1])}${cell(r.look, o.cols[2])}${cell(r.none, o.cols[3])}</tr>`).join('');
  const own = o.rows.filter((r) => r.unread.length).map((r) => `<li>${FC_NO[r.no]} ${esc(r.name)}: ${esc(r.unread.join(' / '))}</li>`).join('');
  const fss = o.refs[0], link = (x, say) => `<a class="link" target="_blank" rel="noopener" href="${esc(x.url)}">${esc(say)} ↗</a>`;
  const day = (fss.t.match(/\((\d{4}\.\d{1,2}\.\d{1,2}\.)/) || [])[1];
  $('#fcRulesWhen').textContent = `${day ? `금감원 보도자료 ${day} · ` : ''}${o.checked} 원문 확인`;
  $('#fcRulesBody').innerHTML = `<div class="scroll"><table class="lsrule fcrule"><tr class="h"><th>이슈 · 대상 업종</th>${o.cols.map((c) => `<th>${esc(c)}</th>`).join('')}</tr>${rows}</table></div>
    <div class="lsrules-say"><b>${esc(o.labels.unread)}</b>은 이럴 때입니다 — 결과에 까닭과 원문에서 볼 곳을 적습니다.<ul><li>네 이슈 모두: ${esc(o.unread_all)}</li>${own}</ul></div>
    <p class="lsrules-say">'해당'은 금감원이 적은 업종·계정 조건에 든다는 뜻이며, 실제로 심사 대상으로 뽑힌다는 뜻이 아닙니다 (선정 결과는 공개되지 않습니다). ${esc(o.when)}
      '수출 비중이 높은'·'재고자산 비중이 높은'의 문턱은 금감원이 밝히지 않아 가르지 않고 비중만 보여 줍니다. 선정 문구는 ${link(fss, fss.t)}에서 그대로 옮겼습니다.</p>
    <details><summary>이슈별 회사 유의사항과 볼 기준서 문단</summary><ul>${o.rows.map((r) => `<li><b>${FC_NO[r.no]} ${esc(r.name)}</b><ul>${li(r.care)}${r.std.map((s) => `<li>볼 문단: ${esc(s)}</li>`).join('')}</ul></li>`).join('')}</ul></details>
    <details><summary>업종을 맞춘 방법과 '크게 움직임' 기준</summary><ul><li>${esc(o.ksic)}</li><li>${esc(o.rule)}</li></ul></details>
    <details><summary>이 화면이 보지 않는 것 ${o.skipped.length}가지</summary><ul>${li(o.skipped)}</ul></details>`;
}
function fcRulesInit() {
  $('#fcRules > summary').addEventListener('click', () => { fc.rulesTouched = true; });
  const pre = window.CBR_CONFIG && window.CBR_CONFIG.focusRules;       // 웹: 빌드 때 넣어 둔 표를 먼저 그린다 (파이썬 엔진을 기다리지 않게)
  if (pre) fcRulesDraw(pre);
  api('/api/focus/rules').then(fcRulesDraw).catch(() => {
    if (!pre) $('#fcRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });
}
async function fcRun() {
  if (fc.running) return;
  const names = [...new Set($('#fcNames').value.split(/[,\n]/).map((s) => s.trim()).filter(Boolean))];
  if (!names.length) { toast('회사 이름을 넣어 주세요.', true); return; }
  if (names.length > 10) { toast('정기보고서 원문을 읽기 때문에 한 번에 10곳까지만 됩니다 (DART 하루 조회 한도).', true, 6000); return; }
  if (!fc.rulesTouched) $('#fcRules').open = false;
  const rep = $('#fcRep').value;
  fc.running = true; fc.stop = false;
  fc.list = names.map((name) => ({ name, open: names.length === 1 }));
  $('#fcStart').disabled = true; $('#fcStop').disabled = false; $('#fcResult').classList.remove('hidden');
  const t0 = Date.now();
  let done = 0;
  const prog = () => { $('#fcProg').textContent = `${done}/${names.length}곳 · ${Math.round((Date.now() - t0) / 1000)}초`; };
  fcRender(); prog();
  for (const z of fc.list) {
    if (fc.stop) break;
    z.state = '공시 목록과 정기보고서를 읽는 중… (회사마다 5~40초)'; fcRender();
    try {
      const c = await bkFind(z.name);
      if (!c) throw new Error('회사를 찾지 못했습니다.');
      z.o = await api('/api/focus?' + new URLSearchParams({ corp_code: c.corp_code, rep }));
      z.state = '';
    } catch (e) { z.state = '못함: ' + e.message; }
    done += 1; prog(); fcRender();
  }
  $('#fcProg').textContent += fc.stop ? ' — 중지됨' : ' — 완료';
  fc.running = false;
  $('#fcStart').disabled = false; $('#fcStop').disabled = true;
}
function fcCard(I, i) {               // 이슈 하나 — 판정 · 왜 · 표 · 읽은 것 · 크게 움직인 것 · 금감원이 적은 것
  const E = fc.evs, name = `${FC_NO[I.no]} ${I.name}`;
  const lines = (xs, evs, tones) => (xs.length ? `<ul class="lswhy oblines">${xs.map((x, k) => obLi(E, x, (evs || [])[k], (tones || [])[k])).join('')}</ul>` : '');
  const f = I.fss;
  return `<div class="obcard" id="fcc-${i}-${I.no}">
    <div class="obhead"><b>${esc(name)}</b>${fcPill(I)}<span class="obsay">${esc(I.say)}</span></div>
    ${lines(I.why, I.whyev)}${I.table && I.table.rows.length ? obTable(E, { name, table: I.table }) : ''}${lines(I.lines, I.evs, I.tones)}
    ${lines(I.alerts.map((a) => a.text), [], I.alerts.map((a) => a.tone))}
    <details class="obfold"><summary>금감원이 적은 것 — 심사대상 선정 문구 · 회사 유의사항 · 볼 기준서 문단</summary>
      <p class="fcquote"><span class="muted">심사대상 선정 (보도자료 원문)</span> “${esc(f.select)}”</p>
      <p class="muted">회사 유의사항 (요약)</p><ul class="lswhy">${f.care.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>
      <p class="muted">볼 기준서 문단</p><ul class="lswhy">${f.std.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></details></div>`;
}
function fcDetail(o, i) {
  const E = fc.evs;
  const rep = o.report && o.report.rc ? evA(E, { t: o.report.t, rc: o.report.rc, say: `${o.corp.corp_name} — 읽은 정기보고서` }) : '정기보고서 없음';
  return `<p class="bksay">${fcCount(o)} <span class="muted">읽은 보고서 ${rep}${o.basis ? ` · ${esc(o.basis)} 재무제표` : ''} · 점검일 ${esc(o.asof)}</span></p>
    ${o.notes.length ? `<b>자료 메모</b><ul>${o.notes.map((s) => `<li>${esc(s)}</li>`).join('')}</ul>` : ''}
    ${o.ylab && o.plab ? `<p class="muted">표의 '당기·전기'는 재무상태표 줄이면 ${esc(o.ylab[0])}·${esc(o.ylab[1])}, 매출 줄이면 ${esc(o.plab[0])}·${esc(o.plab[1])}입니다. 금액은 억원·만원으로 줄여 적었고, 근거를 누르면 원문 숫자를 봅니다.</p>` : ''}
    ${o.issues.map((I) => fcCard(I, i)).join('')}
    <details><summary>이 화면이 보지 않는 것</summary><ul>${o.skipped.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></details>
    <details><summary>업종을 맞춘 방법과 '크게 움직임' 기준</summary><p class="lsrules-say">${esc(o.ksic)}</p><p class="lsrules-say">${esc(o.rule)} — 이 화면이 정한 기준이며 금감원의 문턱이 아닙니다.</p></details>
    <p class="lsrefs"><span class="muted">기준이 된 자료 (${esc(o.checked)} 원문 확인)</span> ${o.refs.map((x) => evA(E, x)).join(' ')}</p>
    <p class="muted">'근거'가 붙은 줄과 표의 '근거'를 누르면 원문 창이 열리고 그 자리에 형광펜이 칠해집니다. ↗ 표시는 바깥 사이트로 나갑니다. '해당'은 금감원이 적은 조건에 든다는 뜻이며, 실제로 심사 대상이 된다는 뜻은 아닙니다.</p>`;
}
function fcRender() {
  fc.evs = [];
  $('#fcTable').innerHTML = '<tr><th class="l">회사</th><th class="l">네 이슈 판정</th></tr>'
    + fc.list.map((z, i) => {
      if (!z.o) return `<tr><td class="l fcco">${esc(z.name)}</td><td class="l muted">${esc(z.state || '기다리는 중')}</td></tr>`;
      const o = z.o;
      return `<tr data-i="${i}" class="bkrow"><td class="l fcco">${z.open ? '▾' : '▸'} <b>${esc(o.corp.corp_name)}</b><small>${esc([o.corp.stock_code, FC_MARKET[o.corp.corp_cls], fcRep(o)].filter(Boolean).join(' · '))}</small></td>
        <td class="l lshot fdhot fcsum">${o.issues.map((I) => `<span>${fcPill(I)} <b>${FC_NO[I.no]} ${esc(FC_SHORT[I.key] || I.name)}</b> ${esc(I.say)}</span>`).join('')}</td></tr>`
        + (z.open ? `<tr class="bkdetail"><td colspan="2"><div class="bkdin">${fcDetail(o, i)}</div></td></tr>` : '');
    }).join('');
}
function fcCsv() {
  const ok = fc.list.filter((z) => z.o);
  if (!ok.length) { toast('저장할 결과가 없습니다.', true); return; }
  const q = (x) => `"${String(x == null ? '' : x).replace(/"/g, '""')}"`;
  const lines = [['회사', '종목코드', '점검일', '읽은 보고서', '기준', '이슈', '판정', '구분', '내용', '근거 공시 (DART 접수번호)'].map(q).join(',')];
  ok.forEach(({ o }) => {
    const row = (...xs) => lines.push([o.corp.corp_name, o.corp.stock_code, o.asof, o.report && o.report.rc ? o.report.t : '정기보고서 없음', o.basis, ...xs].map(q).join(','));
    const rc = (ev) => (ev && ev.rc) || '';
    o.issues.forEach((I) => {
      const name = `${FC_NO[I.no]} ${I.name}`;
      row(name, I.label, '판정', I.say, o.report ? o.report.rc : '');
      I.why.forEach((x, k) => row(name, I.label, '왜', x, rc(I.whyev[k])));
      if (I.table) I.table.rows.forEach((r, k) => row(name, I.label, '표', r.map((v, j) => (j ? `${I.table.head[j]}: ${v}` : v)).join(' / '), rc(I.table.evs[k])));
      I.lines.forEach((x, k) => row(name, I.label, '내용', x, rc(I.evs[k])));
      I.alerts.forEach((a) => row(name, I.label, '어림 알림', a.text, ''));
      row(name, '', '금감원 심사대상 선정 문구', I.fss.select, '');
      I.fss.care.forEach((s) => row(name, '', '회사 유의사항 (요약)', s, ''));
      I.fss.std.forEach((s) => row(name, '', '볼 기준서 문단', s, ''));
    });
    o.notes.forEach((s) => row('', '', '자료 메모', s, ''));
    o.skipped.forEach((s) => row('', '', '이 화면이 보지 않는 것', s, ''));
    row('', '', '기준', `${o.refs.map((x) => `${x.t} ${x.url}`).join(' / ')} (${o.checked} 원문 확인) / ${o.ksic} / ${o.rule} / '해당'은 금감원이 적은 조건에 든다는 뜻이며 실제 심사 대상이라는 뜻이 아닙니다.`, '');
  });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));      // 맨 앞 글자는 엑셀이 한글을 알아보게 하는 표시(BOM)
  a.download = `중점이슈판정_${ok[0].o.asof}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

/* ------------------------------------------------------------ 계약서 대조 (이 PC에서만 — 웹 사이트에서는 카드를 떼어 낸다)
 * 계약서 PDF를 이 PC의 서버로 넘기면 윈도우 글자 인식으로 읽어 항목마다 { 값, 근거 문구, 쪽, 상자 }를 돌려준다.
 * 화면은 그 값을 지금 입력값과 나란히 놓고, 줄을 누르면 오른쪽 원문 창에 계약서 그 쪽의 그림과 형광펜을 띄운다.
 * 계약서는 서버 메모리에만 있다 — 닫기·다른 회차 고르기·화면 닫기 때 지운다. 주소에는 작업 번호·쪽·항목 이름만 싣는다. */
const CT_KINDS = ['CB', 'BW', 'EB', 'RCPS', 'CPS'];
const CT_MAX = 60 * 1024 * 1024;       // 이보다 큰 파일은 받지 않는다 (스캔 계약서는 보통 수 MB ~ 20MB)
const CT_EPS = 5e-7;                   // 이율·횟수는 이 안이면 같은 값 (소수 표현 오차만 흡수 — 금액은 1원 미만)
const CT_HELP = '파일을 이 카드에 끌어다 놓아도 됩니다.';
const DOC_HINT = '입력칸을 누르면 근거가 여기 표시됩니다';
const ct = { id: null, res: null, name: '', seq: 0, of: null, on: null };
const ctKey = (it) => (it ? [it.rcept_no, it.kind, it.bd_tm, it.key || ''].join('|') : '');
const ctNone = (v) => v == null || v === '' || (Array.isArray(v) && !v.length);
const ctPost = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });

function ctMeta() {                    // 항목 → [화면 이름, 형식] (입력칸과 같은 이름·형식)
  const m = {}, word = KIND_WORD[st.issue.kind] || '전환';
  groupsFor(st.issue.kind).forEach((g) => g.rows.forEach(([k, label, type]) => { m[k] = [label.replace('전환', word), type]; }));
  return m;
}
function ctText(type, v) {
  if (ctNone(v)) return '';
  if (type === 'sched') return `${v.length}회 일정`;
  if (type === 'pct' || type === 'money') return assumeShow(type, v);
  if (type === 'ratio' || type === 'num') return String(+Number(v).toFixed(6));
  return String(v);
}
function ctSame(type, a, b) {
  if (type === 'sched') return a.length === b.length && a.every(([d, r], i) => d === b[i][0] && Math.abs(r - b[i][1]) <= CT_EPS);
  if (type === 'money') return Math.abs(Number(a) - Number(b)) < 0.5;
  if (type === 'pct' || type === 'ratio' || type === 'num') return Math.abs(Number(a) - Number(b)) <= CT_EPS;
  return String(a).trim() === String(b).trim();
}
function ctGap(type, theirs, ours) {   // 차이 = 계약서 − 입력값
  const sign = (d) => (d > 0 ? '+' : '');
  if (type === 'sched') {
    if (theirs.length !== ours.length) return `횟수 다름 (계약서 ${theirs.length}회 · 입력 ${ours.length}회)`;
    const i = theirs.findIndex(([d, r], j) => d !== ours[j][0] || Math.abs(r - ours[j][1]) > CT_EPS);
    return `${i + 1}번째 다름`;
  }
  if (type === 'money') { const d = Number(theirs) - Number(ours); return `${sign(d)}${fmt(d, Number.isInteger(d) ? 0 : 2)}`; }
  if (type === 'pct') { const d = (Number(theirs) - Number(ours)) * 100; return `${sign(d)}${+d.toFixed(4)}%p`; }
  if (type === 'ratio' || type === 'num') { const d = Number(theirs) - Number(ours); return `${sign(d)}${+d.toFixed(6)}`; }
  return '다름';
}

function ctInit() {
  const card = $('#ctCard');
  if (!card) return;
  if (window.CBR_WEB) { card.remove(); return; }                  // 웹에는 윈도우 글자 인식이 없다
  $('#ctFile').addEventListener('change', (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) ctOpen(f); });
  $('#ctClose').onclick = () => ctReset();
  card.addEventListener('dragover', (e) => { e.preventDefault(); card.classList.add('drag'); });
  card.addEventListener('dragleave', (e) => { if (!card.contains(e.relatedTarget)) card.classList.remove('drag'); });
  card.addEventListener('drop', (e) => { e.preventDefault(); card.classList.remove('drag'); const f = e.dataTransfer.files[0]; if (f) ctOpen(f); });
  // 화면을 닫거나 새로 고치면 서버가 들고 있던 계약서도 지운다
  window.addEventListener('pagehide', () => { if (ct.id) navigator.sendBeacon('/api/contract/close', JSON.stringify({ id: ct.id })); });
}

function ctLayout(it) {                // 회차를 불러온 뒤: 종류에 맞춰 카드를 보이고, 다른 회차로 바뀌었으면 앞 계약서를 지운다
  const card = $('#ctCard');
  if (!card) return;
  card.classList.toggle('hidden', !CT_KINDS.includes(it.kind));
  if (ct.of && ct.of !== ctKey(it)) ctReset(false);
  else ctRender();
}

function ctSay(text, warn = false) {
  const m = $('#ctMsg');
  m.textContent = text; m.className = 'muted' + (warn ? ' warnc' : '');
}

function ctReset(back = true) {
  const had = ct.id;
  Object.assign(ct, { id: null, res: null, name: '', seq: ct.seq + 1, of: null, on: null });
  if (had) ctPost('/api/contract/close', { id: had }).catch(() => { /* 서버가 꺼졌으면 이미 지워졌다 */ });
  if (!$('#ctCard')) return;
  $('#ctTable').classList.add('hidden'); $('#ctTable').innerHTML = '';
  $('#ctWarn').innerHTML = ''; $('#ctCount').textContent = '';
  $('#ctClose').classList.add('hidden');
  ctSay(CT_HELP);
  if (st.currentDoc === 'contract') {                              // 오른쪽 창에 떠 있던 계약서 그림도 지운다
    const fr = $('#doc');
    fr.onload = null; st.currentDoc = null; fr.src = 'about:blank';
    $('#evBox').classList.add('hidden');
    $('#docTitle').textContent = DOC_HINT;
    if (back && st.issue) showDoc(st.issue.rcept_no);
  }
}

async function ctOpen(file) {
  if (!$('#ctCard') || !st.issue || !CT_KINDS.includes(st.issue.kind)) return;
  if (!/\.pdf$/i.test(file.name) && file.type !== 'application/pdf') { ctSay('PDF 파일만 읽을 수 있습니다 — 한글·워드 파일은 PDF로 저장해서 넣어 주세요.', true); return; }
  if (file.size > CT_MAX) { ctSay(`파일이 너무 큽니다 (${Math.round(file.size / 1048576)}MB) — ${CT_MAX / 1048576}MB까지 읽습니다.`, true); return; }
  ctReset();
  const my = ct.seq, of = ctKey(st.issue), kind = st.issue.kind, t0 = Date.now();
  $('#ctClose').classList.remove('hidden');                       // 읽는 중에도 멈출 수 있게
  ctSay('파일을 여는 중…');
  try {
    const b64 = await new Promise((resolve, reject) => {
      const rd = new FileReader();
      rd.onload = () => resolve(String(rd.result).split(',')[1] || '');
      rd.onerror = () => reject(new Error('파일을 열지 못했습니다.'));
      rd.readAsDataURL(file);
    });
    if (my !== ct.seq) return;
    const r = await ctPost('/api/contract/read', { kind, data_b64: b64 });     // 파일 이름은 보내지 않는다
    if (my !== ct.seq) { ctPost('/api/contract/close', { id: r.id }).catch(() => {}); return; }
    Object.assign(ct, { id: r.id, of, name: file.name });
    for (;;) {
      await new Promise((ok) => setTimeout(ok, 700));
      if (my !== ct.seq) return;
      const s = await api('/api/contract/status?id=' + ct.id);
      if (my !== ct.seq) return;
      if (s.state === 'error') throw new Error(s.error || '계약서를 읽지 못했습니다.');
      if (s.state === 'done') { ct.res = s.result; break; }
      ctSay(s.total ? `글자를 읽는 중… ${s.done} / ${s.total}쪽` : '글자 인식을 준비하는 중…');
    }
    ctSay(`${file.name} · ${ct.res.pages}쪽 · ${Math.round((Date.now() - t0) / 1000)}초`);
    ctRender();
    toast(`계약서에서 ${ct.res.found}개 항목의 조항을 찾았습니다. 줄을 누르면 그 조항을 보여 줍니다.`, false, 5000);
  } catch (e) {
    if (my !== ct.seq) return;
    ctReset(false);
    ctSay(e.message, true);
  }
}

function ctRender() {
  const t = $('#ctTable');
  if (!t || !ct.res || !st.issue) return;
  const meta = ctMeta(), keys = ct.res.order.filter((k) => meta[k]);
  let found = 0, same = 0, diff = 0, empty = 0, skip = 0;
  const body = keys.map((k) => {
    const f = ct.res.fields[k] || {}, [label, type] = meta[k];
    const theirs = f.value, ours = fv(k), has = !ctNone(theirs), na = !has && f.na;   // na: 못 읽은 것이 아니라 그 조항이 없는 항목 ('리픽싱 없음' 등)
    let mark = '', cls = '';
    if (has) {
      found += 1;
      if (ctNone(ours)) { mark = '? 입력값 없음'; cls = 'big'; empty += 1; }
      else if (ctSame(type, theirs, ours)) { mark = '✓'; cls = 'ok'; same += 1; }
      else { mark = '✗ ' + ctGap(type, theirs, ours); cls = 'big'; diff += 1; }
    } else if (na) skip += 1;
    const spots = (f.spots || []).length ? f.spots : null, near = !spots && (f.near || []).length ? f.near : null;
    const where = spots ? `${spots[0].page}쪽` : near ? `근처 ${near[0].page}쪽` : '';
    const tip = has && type === 'sched' ? theirs.map(([d, r]) => `${d}  ${(r * 100).toFixed(4)}%`).join('\n') : (f.note || '');
    const val = has
      ? esc(ctText(type, theirs)) + (f.conf === 'mid' ? ' <sup>계산</sup>' : '') + (f.note && f.conf !== 'mid' ? ' <sup>참고</sup>' : '')
      : `<span class="muted">${na ? esc(f.na) : '찾지 못함'}</span>`;
    return `<tr class="row${ct.on === k ? ' on' : ''}" data-ct="${esc(k)}"><td>${esc(label)}</td><td title="${esc(tip)}">${val}</td>
      <td>${esc(ctText(type, ours))}</td><td class="${cls}">${esc(mark)}</td><td>${where ? `<button class="mini">${esc(where)}</button>` : ''}</td></tr>`;
  }).join('');
  t.innerHTML = '<tr><th>항목</th><th>계약서</th><th>지금 입력값</th><th title="차이 = 계약서 − 입력값">판정</th><th>조항</th></tr>' + body;
  t.classList.remove('hidden');
  t.querySelectorAll('tr.row').forEach((tr) => tr.addEventListener('click', () => ctShow(tr.dataset.ct)));
  const tmOf = (x) => (String(x ?? '').match(/\d+/) || [''])[0];
  const warn = [...(ct.res.warnings || [])];
  const tmC = tmOf((ct.res.fields['회차'] || {}).value), tmS = tmOf(st.issue.bd_tm);
  if (tmC && tmS && tmC !== tmS) warn.unshift(`계약서는 제${tmC}회, 지금 화면은 제${tmS}회입니다 — 다른 회차의 계약서일 수 있습니다.`);
  // 입력값에는 Call이 있는데 이 문서에는 매도청구권이라는 말이 없다 → 그 값의 출처가 다른 문서라는 뜻이므로 알린다
  if ((ct.res.fields['Call초일'] || {}).na === '조항 없음' && meta['Call초일'] && !ctNone(fv('Call초일'))) {
    warn.push('지금 입력값에는 Call 조건이 있는데 이 계약서에는 매도청구권 조항이 없습니다 — 별도 약정서나 공시에서 온 값인지 확인하세요.');
  }
  $('#ctWarn').innerHTML = warn.map((w) => `<div>${esc(w)}</div>`).join('');
  $('#ctCount').textContent = `조항 찾음 ${found}/${keys.length - skip} · 일치 ${same} · 불일치 ${diff}${empty ? ` · 입력값 없음 ${empty}` : ''}${skip ? ` · 해당 없음 ${skip}` : ''}`;
  $('#ctCount').className = 'muted' + (diff || empty ? ' warnc' : '');
  $('#ctClose').classList.remove('hidden');
}

function ctFrame(url) {                // 원문 창에 계약서 화면을 띄운다
  const fr = $('#doc'), prev = fr.onload;
  fr.onload = () => { st.currentDoc = 'contract'; };              // 계약서 안에서 쪽을 넘겨도 '계약서를 보는 중'으로 남는다
  if (prev && st.currentDoc !== 'contract') { try { prev(); } catch (e) { /* 무시 */ } }   // 공시 원문이 뜨기를 기다리던 쪽이 멈추지 않게 풀어 준다
  st.currentDoc = 'contract';
  fr.src = url;
}

async function ctShow(key) {
  const f = ct.res && ct.res.fields[key];
  if (!f || !ct.id) return;
  const my = ct.seq, [label, type] = ctMeta()[key] || [key, 'text'];
  ct.on = key;
  document.querySelectorAll('#ctTable tr.row').forEach((r) => r.classList.toggle('on', r.dataset.ct === key));
  document.querySelectorAll('.frow.active').forEach((r) => r.classList.remove('active'));
  const spots = (f.spots || []).length ? f.spots : null, near = !spots && (f.near || []).length ? f.near : null;
  const box = $('#evBox'), head = `<b>${esc(label)}</b>`;
  box.classList.remove('hidden');
  if (!spots && !near) {
    box.innerHTML = `${head} · ${esc(f.note || (ctNone(f.value) ? '계약서에서 찾지 못했습니다 — 조항을 직접 확인하세요.' : '조항의 자리를 찾지 못했습니다 — 계약서에서 직접 확인하세요.'))}`;
    return;
  }
  const url = `/api/contract/view?id=${ct.id}&key=${encodeURIComponent(key)}&t=${encodeURIComponent(label)}`;
  try { await api(url); } catch (e) {                               // 서버가 계약서를 더 들고 있지 않으면 (다시 켰거나 다른 창에서 새로 열었을 때)
    if (my === ct.seq) { ctReset(false); ctSay(e.message, true); box.innerHTML = `${head} · ${esc(e.message)}`; }
    return;
  }
  if (my !== ct.seq) return;
  ctFrame(url + '#hl');
  $('#docTitle').textContent = `계약서 — ${ct.name}`;
  $('#docLink').classList.add('hidden');
  const open = `<a href="${esc(url)}#hl" target="_blank" rel="noopener">새 창에서 크게 보기 ↗</a>`;
  box.innerHTML = spots
    ? `${head} = ${esc(ctText(type, f.value))} · 계약서 ${spots[0].page}쪽 · 문구 <span class="q">${esc(f.quote || '')}</span> · ${open}
       ${f.note ? `<div class="muted">${esc(f.note)}</div>` : ''}
       <div class="muted">글자 인식으로 읽은 값입니다 — 그림의 글자와 같은지 확인하세요.</div>`
    : f.na
      ? `${head} · ${esc(f.note || f.na)} 관련 조항 근처(${near[0].page}쪽)를 띄웠습니다 · ${open}`
      : `${head} · 값은 읽지 못했습니다. 관련 조항 근처(${near[0].page}쪽)를 띄웠습니다 · ${open}
       ${f.note ? `<div class="muted">${esc(f.note)}</div>` : ''}`;
}

/* ------------------------------------------------------------ ⑫ 기한 달력: 상장회사의 정기보고서·외부감사 법정 기한 → 석 달 달력 + 날짜순 목록 */
const dl = { list: [], evs: [], running: false, stop: false, ready: false, day: '', rules: null };
const DL_GROUP = { rep: '보고서', aud: '감사·내부회계', agm: '정기주총' };
const DL_WD = ['일', '월', '화', '수', '목', '금', '토'];
const dlIso = (y, m, d) => `${y}-${String(m + 1).padStart(2, '0')}-${String(d).padStart(2, '0')}`;      // m은 0부터 (1월 = 0)
function dlToday() {                    // 서버가 센 날(오늘)을 기준으로 — 결과가 없으면 이 PC의 오늘
  const z = dl.list.find((x) => x.o);
  if (z) return z.o.asof;
  const t = new Date();
  return dlIso(t.getFullYear(), t.getMonth(), t.getDate());
}
const dlSort = (a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0);
function dlInit() {
  if (dl.ready) return;
  dl.ready = true;
  $('#dlStart').onclick = dlRun;
  $('#dlStop').onclick = () => { dl.stop = true; $('#dlProg').textContent += ' — 중지하는 중…'; };
  $('#dlCsv').onclick = dlCsv;
  $('#dlNames').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); dlRun(); } });
  $('#dlResult').addEventListener('click', (e) => {
    if (evClick(dl.evs, e)) return;
    if (e.target.closest('#dlAll')) { dl.day = ''; dlRender(); return; }
    const td = e.target.closest('td[data-d]');
    if (td && td.classList.contains('has')) { dl.day = dl.day === td.dataset.d ? '' : td.dataset.d; dlRender(); }
  });
  dlRulesInit();
}
/* 기준표: 달력을 만들기 전에도 기한마다 세는 법·쉬는 날 처리·근거 법령을 보여 준다 (글은 deadline.criteria — 계산이 쓰는 같은 상수, ④·⑪ 기준표와 같은 모양) */
function dlRulesDraw(o) {
  const sig = JSON.stringify(o);
  if (sig === dl.rulesSig) return;
  dl.rulesSig = sig; dl.rules = o;
  const link = (x) => `<a class="link" target="_blank" rel="noopener" href="${esc(x.url)}">${esc(x.t)} ↗</a>`;
  const rows = o.rows.map((r) => `<tr><td><b>${esc(r.name)}</b><small>${esc(DL_GROUP[r.group] || '')}</small></td>`
    + `<td data-h="세는 법">${esc(r.how)}</td><td data-h="쉬는 날이면">${esc(r.roll)}</td>`
    + `<td data-h="근거">${r.law.map((x) => `<span class="nx">${esc(x)}</span>`).join('')}${(r.refs || []).map((x) => `<span class="nx">${link(x)}</span>`).join('')}</td></tr>`).join('');
  $('#dlRulesWhen').textContent = `${o.checked} 법령 현행 원문·금감원 안내 확인`;
  $('#dlRulesBody').innerHTML = `<div class="scroll"><table class="lsrule dlrule"><tr class="h"><th>기한</th><th>세는 법</th><th>쉬는 날이면</th><th>근거 (시행일)</th></tr>${rows}</table></div>
    <p class="lsrules-say">${esc(o.agm)}</p>
    <p class="lsrules-say">${esc(o.reads)} 오늘부터 ${o.horizon}일 안의 기한을 놓습니다.</p>
    <details><summary>공휴일 표 ${o.holi.days.length}일 (${esc(o.holi.from)} ~ ${esc(o.holi.to)})</summary><ul><li>${o.holi.days.map((h) => `${esc(h.date)}(${esc(h.wd)}) ${esc(h.name)}`).join(' · ')}</li>${o.holi.refs.map((x) => `<li>${link(x)}</li>`).join('')}<li>일요일은 따로 셉니다. 임시공휴일은 넣지 않았습니다.</li></ul></details>
    <details><summary>이 화면이 세지 않는 것 ${o.skipped.length}가지</summary><ul>${o.skipped.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  if (dl.list.some((z) => z.o)) dlRender();          // 공휴일을 달력에 칠한다
}
function dlRulesInit() {
  $('#dlRules > summary').addEventListener('click', () => { dl.rulesTouched = true; });
  const pre = window.CBR_CONFIG && window.CBR_CONFIG.deadlineRules;    // 웹: 빌드 때 넣어 둔 표를 먼저 그린다 (파이썬 엔진을 기다리지 않게)
  if (pre) dlRulesDraw(pre);
  api('/api/deadline/rules').then(dlRulesDraw).catch(() => {
    if (!pre) $('#dlRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });
}
async function dlRun() {
  if (dl.running) return;
  const names = [...new Set($('#dlNames').value.split(/[,\n]/).map((s) => s.trim()).filter(Boolean))];
  if (!names.length) { toast('회사 이름을 넣어 주세요.', true); return; }
  if (names.length > 10) { toast('공시 원문을 읽기 때문에 한 번에 10곳까지만 됩니다 (DART 하루 조회 한도).', true, 6000); return; }
  if (!dl.rulesTouched) $('#dlRules').open = false;
  dl.running = true; dl.stop = false; dl.day = '';
  dl.list = names.map((name) => ({ name }));
  $('#dlStart').disabled = true; $('#dlStop').disabled = false; $('#dlResult').classList.remove('hidden');
  const t0 = Date.now();
  let done = 0;
  const prog = () => { $('#dlProg').textContent = `${done}/${names.length}곳 · ${Math.round((Date.now() - t0) / 1000)}초`; };
  dlRender(); prog();
  for (const z of dl.list) {
    if (dl.stop) break;
    z.state = '공시 목록과 소집결의를 읽는 중… (회사마다 3~20초)'; dlRender();
    try {
      const c = await bkFind(z.name);
      if (!c) throw new Error('회사를 찾지 못했습니다.');
      z.o = await api('/api/deadline?' + new URLSearchParams({ corp_code: c.corp_code }));
      z.state = '';
    } catch (e) { z.state = '못함: ' + e.message; }
    done += 1; prog(); dlRender();
  }
  $('#dlProg').textContent += dl.stop ? ' — 중지됨' : ' — 완료';
  dl.running = false;
  $('#dlStart').disabled = false; $('#dlStop').disabled = true;
}
function dlCalendar(all, today) {
  const byDay = {}, hol = {};
  all.forEach((it) => { (byDay[it.date] = byDay[it.date] || []).push(it); });
  ((dl.rules && dl.rules.holi.days) || []).forEach((h) => { hol[h.date] = h.name; });
  const [ty, tm] = today.split('-').map(Number);
  let out = '';
  for (let k = 0; k < 3; k += 1) {
    const y = ty + Math.floor((tm - 1 + k) / 12), m = (tm - 1 + k) % 12;
    const first = new Date(y, m, 1).getDay(), n = new Date(y, m + 1, 0).getDate();
    let cells = '<td class="off"></td>'.repeat(first);
    for (let d = 1; d <= n; d += 1) {
      const iso = dlIso(y, m, d), wd = (first + d - 1) % 7, its = byDay[iso] || [];
      const cls = [wd === 0 || wd === 6 || hol[iso] ? 'rest' : '', iso === today ? 'today' : '', iso < today ? 'past' : '', its.length ? 'has' : '', dl.day === iso ? 'sel' : ''];
      const tip = [hol[iso], ...its.map((it) => `${it.co.corp_name} · ${it.short}`)].filter(Boolean).join('\n');
      const dots = its.slice(0, 4).map((it) => `<i class="dl-${it.group}"></i>`).join('') + (its.length > 4 ? `<small>+${its.length - 4}</small>` : '');
      cells += `<td data-d="${iso}" class="${cls.filter(Boolean).join(' ')}"${tip ? ` title="${esc(tip)}"` : ''}><b>${d}</b>${dots}</td>`;
      if (wd === 6 && d < n) cells += '</tr><tr>';
    }
    cells += '<td class="off"></td>'.repeat((7 - ((first + n) % 7)) % 7);
    out += `<div class="dlmon"><h4>${y}년 ${m + 1}월</h4><table class="dlgrid"><tr>${DL_WD.map((w) => `<th>${w}</th>`).join('')}</tr><tr>${cells}</tr></table></div>`;
  }
  return `<div class="dlmons">${out}</div><p class="dlkey"><i class="dl-rep"></i>보고서 <i class="dl-aud"></i>감사·내부회계 <i class="dl-agm"></i>정기주총 · 빨간 날짜 = 토요일·일요일·공휴일 · 점이 있는 날을 누르면 그날 기한만 봅니다</p>`;
}
function dlRender() {
  dl.evs = [];
  const today = dlToday();
  const ok = dl.list.filter((z) => z.o && z.o.ok);
  const all = ok.flatMap((z) => z.o.items.map((it) => ({ ...it, co: z.o.corp }))).sort(dlSort);
  $('#dlCal').innerHTML = dlCalendar(all, today);
  const rows = dl.day ? all.filter((it) => it.date === dl.day) : all;
  $('#dlFilter').innerHTML = dl.day ? `<b>${esc(dl.day)}</b> 기한만 보는 중 <button id="dlAll" class="mini">모두 보기</button>` : '';
  const pill = (t, c) => (t ? ` <span class="bkpill ${c}">${esc(t)}</span>` : '');
  const evl = (ev, say) => (ev ? evA(dl.evs, { t: ev.t, rc: ev.rc, marks: ev.marks, say }) : '');
  $('#dlTable').innerHTML = '<tr><th class="l">날짜</th><th>남은 날</th><th class="l">회사</th><th class="l">기한</th><th class="l">계산과 근거</th></tr>'
    + (rows.length ? rows.map((it) => `<tr><td class="l dldate">${esc(it.date)} (${esc(it.wd)})</td><td class="dldays">${it.days === 0 ? '오늘' : `D-${it.days}`}</td>`
      + `<td class="l dlco"><b>${esc(it.co.corp_name)}</b><small>${esc(it.fy)}</small></td>`
      + `<td class="l dlname">${esc(it.name)}${pill(it.status, 'good')}${pill(it.flag, 'warn')}</td>`
      + `<td class="l dlcalc">${esc(it.calc)}${it.note ? `<small>${esc(it.note)}</small>` : ''}${it.flag_say ? `<small class="dlwarn">${esc(it.flag_say)}</small>` : ''}`
      + `<small class="muted">${it.law.map(esc).join(' / ')}</small>`
      + (it.ev || it.status_ev ? `<small>${[evl(it.ev, `${it.co.corp_name} ${it.short}`), evl(it.status_ev, `${it.co.corp_name} ${it.short} ${it.status}`)].filter(Boolean).join(' ')}</small>` : '')
      + '</td></tr>').join('')
      : `<tr><td class="l muted" colspan="5">${ok.length ? '오늘부터 1년 안에 날짜가 정해진 기한이 없습니다.' : '아직 결과가 없습니다.'}</td></tr>`);
  const waits = ok.flatMap((z) => z.o.waits.map((w) => ({ ...w, co: z.o.corp })));
  $('#dlWaits').innerHTML = waits.length ? '<h4 class="dlh">주총일이 아직 없는 기한 — 정기주총 소집결의 공시가 나오면 날짜가 생깁니다</h4>'
    + waits.map((w) => `<div class="dlwait"><b>${esc(w.co.corp_name)}</b> · ${esc(w.fy)}${pill(w.why, '')}${w.ev ? ` ${evl(w.ev, `${w.co.corp_name} 소집결의`)}` : ''}`
      + (w.bound.length ? `<div>주총일과 상관없이 늦어도: ${w.bound.map((b) => `${esc(b.short)} <b>${esc(b.date)}(${esc(b.wd)})</b>${pill(b.flag, 'warn')}`).join(' · ')}
        <small class="muted">— 사업보고서 기한 ${esc(w.y_due)}에서 셈 (시행령 제8조 ②·제27조 ②). 주총이 그보다 앞이면 더 이릅니다.</small></div>` : '')
      + `<div class="muted">작년 (참고, ${esc(w.last_fy)}): ${w.refs.length ? w.refs.map((r) => `${esc(r.name)} ${esc(r.date)}(${esc(r.wd)}) ${evl(r.ev, `${w.co.corp_name} ${r.name}`)}`).join(' · ') : '공시 목록에서 찾지 못함'}</div></div>`).join('') : '';
  const lines = [];
  dl.list.forEach((z) => {
    if (!z.o) { if (z.state) lines.push(`<li><b>${esc(z.name)}</b> — ${esc(z.state)}</li>`); return; }
    const co = z.o.corp;
    if (!z.o.ok) { lines.push(`<li><b>${esc(co.corp_name)}</b> — 세지 않음: ${esc(z.o.why)}</li>`); return; }
    const head = `<b>${esc(co.corp_name)}</b> <small class="muted">${esc([co.stock_code, co.market, `${+co.acc_mt}월 결산`, z.o.basis].filter(Boolean).join(' · '))}</small>`;
    lines.push(`<li>${head}${z.o.lines.length ? `<ul>${z.o.lines.map((x) => `<li>${esc(x.text)}${x.ev ? ` ${evl(x.ev, `${co.corp_name} 메모`)}` : ''}</li>`).join('')}</ul>` : ''}</li>`);
  });
  $('#dlLines').innerHTML = lines.length ? `<h4 class="dlh">회사별 메모</h4><ul class="dllines">${lines.join('')}</ul>` : '';
}
function dlCsv() {
  const ok = dl.list.filter((z) => z.o && z.o.ok);
  if (!ok.length) { toast('저장할 결과가 없습니다.', true); return; }
  const q = (x) => `"${String(x == null ? '' : x).replace(/"/g, '""')}"`;
  const lines = [['날짜', '요일', '남은 날', '회사', '종목코드', '사업연도', '기한', '상태', '표시', '계산', '비고', '근거 법령 (시행일)', '근거 공시 (DART 접수번호)'].map(q).join(',')];
  const all = ok.flatMap((z) => z.o.items.map((it) => ({ ...it, co: z.o.corp }))).sort(dlSort);
  all.forEach((it) => lines.push([it.date, it.wd, it.days, it.co.corp_name, it.co.stock_code, it.fy, it.name, it.status, it.flag, it.calc,
    [it.note, it.flag_say].filter(Boolean).join(' / '), it.law.join(' / '), (it.ev || it.status_ev || {}).rc || ''].map(q).join(',')));
  ok.forEach(({ o }) => {
    o.waits.forEach((w) => lines.push(['', '', '', o.corp.corp_name, o.corp.stock_code, w.fy, '주총에 묶인 기한', w.why, '',
      w.bound.map((b) => `${b.short} 늦어도 ${b.date}`).join(' / '), `작년(${w.last_fy}): ${w.refs.map((r) => `${r.name} ${r.date}`).join(' / ') || '못 찾음'}`,
      '외부감사법 시행령 제8조 ②·제27조 ② (사업보고서 기한에서 셈)', (w.ev || {}).rc || ''].map(q).join(',')));
    o.lines.forEach((x) => lines.push(['', '', '', o.corp.corp_name, o.corp.stock_code, '', '메모', '', '', x.text, '', '', (x.ev || {}).rc || ''].map(q).join(',')));
  });
  if (dl.rules) lines.push(['', '', '', '', '', '', '기준', '', '', `세는 법과 근거 법령은 화면의 기준표 — ${dl.rules.checked} 법령 현행 원문·금감원 안내 확인, 공휴일 표 ${dl.rules.holi.from}~${dl.rules.holi.to}`, '', '', ''].map(q).join(','));
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['\ufeff' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }));      // 맨 앞 글자는 엑셀이 한글을 알아보게 하는 표시(BOM)
  a.download = `기한달력_${ok[0].o.asof}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

/* ------------------------------------------------------------ 시작 */
function defaultValDate() {
  const t = new Date();
  const qEnd = [[3, 31], [6, 30], [9, 30], [12, 31]];
  let y = t.getFullYear(), best = null;
  for (const yy of [y - 1, y]) for (const [m, d] of qEnd) { const dt = new Date(yy, m - 1, d); if (dt < t) best = dt; }
  return `${best.getFullYear()}-${String(best.getMonth() + 1).padStart(2, '0')}-${String(best.getDate()).padStart(2, '0')}`;
}

window.addEventListener('DOMContentLoaded', () => {
  $('#val_date').value = defaultValDate();
  $('#btnSearch').onclick = doSearch;
  $('#q').addEventListener('keydown', (e) => { if (e.key === 'Enter') doSearch(); });
  $('#btnMarket').onclick = loadMarket;
  $('#btnPeers').onclick = loadPeers;
  $('#btnVolXlsx').onclick = exportVol;
  $('#btnValue').onclick = doValue;
  $('#btnReview').onclick = () => doExport('review');
  $('#btnDW').onclick = () => doExport('dw');
  $('#btnDW2').onclick = () => doExport('dw');
  $('#btnReview2').onclick = () => doExport('review');
  $('#btnCalc').onclick = () => doExport('calc');
  $('#btnCalc2').onclick = () => doExport('calc');
  ['#rf', '#rd'].forEach((id) => $(id).addEventListener('input', () => {        // 사람이 넣은 값은 자동 값으로 덮지 않는다 (웹)
    if (st.curveManual || isSO()) return;
    st.curveManual = true;
    if (window.CBR_WEB) $('#curveNote').textContent = '직접 넣은 Rf·Rd를 씁니다. 자동 값으로 바꾸려면 [등급·곡선 다시 불러오기]를 누르세요.';
  }));
  ['#rf', '#rd'].forEach((id) => $(id).addEventListener('paste', (e) => {
    const vals = excelPasteNumbers(e);
    if (!vals) return;                                  // 엑셀 표가 아니면 평소처럼 붙여 넣기
    e.preventDefault();
    $(id).value = vals.join('\t');
    $(id).dispatchEvent(new Event('input', { bubbles: true }));
    markStale();
    toast(`엑셀 셀의 실제 값 ${vals.length}칸을 넣었습니다 (화면에 보이는 반올림 값 대신).`, false, 3500);
  }));
  ['#S', '#sigma', '#steps_per_year'].forEach((id) => $(id).addEventListener('change', () => { st.market.source = '수동 입력'; markStale(); }));
  $('#val_date').addEventListener('change', () => { if (st.issue) loadIssue(st.issue, true); });
  $('#btnCurves').onclick = async () => {
    const me = st.rateFor, typed = st.curveManual ? [$('#rf').value, $('#rd').value] : null;
    st.gradeManual = false; st.curveManual = false; pcFailed = 0;
    await loadCredit(); await loadCurves();
    if (typed && me === st.rateFor && !$('#rf').value && !$('#rd').value) {      // 못 받았으면 직접 넣은 값을 되돌린다
      [$('#rf').value, $('#rd').value] = typed;
      st.curveManual = true; curveCount();
      $('#curveNote').insertAdjacentHTML('beforeend', KEEP_NOTE);
    }
  };
  $('#btnBook').onclick = doBook;
  ctInit();
  $('#evClose').onclick = evClose;
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !$('#evPane').classList.contains('hidden')) evClose(); });
  document.querySelectorAll('#tabs .tab').forEach((b) => { b.onclick = () => showTab(b.dataset.tab); });
  const tabAsked = location.hash.slice(1);                 // 주소의 #탭 — 탭 버튼이 있는 것만 연다 (웹 빌드에서 가려 둔 탭은 주소로도 안 열린다)
  if (tabAsked !== 'review' && [...document.querySelectorAll('#tabs .tab')].some((b) => b.dataset.tab === tabAsked)) showTab(tabAsked);
  ['#rf', '#rd', '#credit_grade'].forEach((id) => $(id).addEventListener('input', () => curveCount()));
  $('#placement').addEventListener('change', async () => { checkRates(); st.gradeManual = false; await loadCredit(); await loadCurves(); });
  $('#credit_grade').addEventListener('change', () => { st.gradeManual = true; curveCount(); loadCurves(); renderAssume(); });
  ['#period', '#window'].forEach((id) => $(id).addEventListener('change', loadMarket));
  $('#volMethod').addEventListener('change', () => { applyVolMethod(); markStale(); localStorage.setItem('volMethod', $('#volMethod').value); });
  if (localStorage.getItem('volMethod')) $('#volMethod').value = localStorage.getItem('volMethod');
  document.addEventListener('visibilitychange', () => { if (!document.hidden) checkNew(); });
  $('#issue_basis').addEventListener('change', (e) => {
    const iss = (st.fields['발행일'] || {}).value;
    if (e.target.checked && iss) { $('#val_date').value = iss; if (st.issue) loadIssue(st.issue, true); }
    markStale();
  });
  $('#use_tables').addEventListener('change', markStale);
  fillGradeOptions();
  curveCount(false);
});
