/* ㉘ WACC 계산 — 유사기업을 넣으면 공시 · 시세로 유사기업 표를 채우고 WACC를 계산, DCF · WACC · Proxy 시트 엑셀로 받는다.
   DCF 입력값(받은 추정치)은 넣었을 때만 계산한다 — 비워 두면 WACC · Proxy만 채워지고 DCF 시트는 양식만 실린다.
   app.js의 $, esc, fmt, toast, api, saveFile을 쓴다. 계산은 모두 wacc.py (/api/wacc/…) — 여기서는 넣은 값을 보내고 결과를 그리기만 한다. */
(() => {
  const box = $('#waccTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const PARAMS = [
    ['rf', '무위험이자율 (Rf)', '예: 국고채 10년 수익률'],
    ['mrp', '시장위험프리미엄 (MRP)', '예: 한공회 권고 범위 안의 값'],
    ['srp', '규모프리미엄 (SRP)', '예: 한공회 규모위험 프리미엄 표의 분위'],
    ['csr', '회사특수위험', '넣지 않으면 0'],
    ['kd', '세전 부채비용 (Kd)', '예: 신용등급별 회사채 수익률'],
    ['tax', '대상회사 세율', '지방소득세 포함'],
  ];
  const S = { edits: {}, alias: {}, res: null, open: {}, busy: false, seq: 0, d: { rows: {}, life: {} } };
  const DROWS = [
    ['rev', '매출액', ''], ['cogs', '매출원가', ''], ['opex', '판매관리비', ''],
    ['ebit', '영업이익', '위 세 줄을 다 넣으면 비워도 됨'], ['tax', '법인세', '비우면 아래 세율로 계산'],
    ['da', '감가상각비', ''], ['nwc', '순운전자본 변동', '부호는 아래에서 고름'],
    ['inv1', '유형자산 투자', '회사 투자계획'], ['inv2', '무형자산 투자', '없으면 비움'], ['inv3', '그 밖의 투자', '없으면 비움'],
  ];
  const DINV = ['inv1', 'inv2', 'inv3'];
  const DSCAL = [['tax_rate', '세율 (%)', '법인세 줄을 비웠을 때'], ['g', '영구성장률 (%)', ''], ['noa', '비영업자산', '없으면 0'], ['ibd', '이자부부채', '없으면 0'], ['shares', '총 주식 수', '']];

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">평가 업무 · 할인율</div>
    <h1>유사기업을 넣으면 WACC와 근거 표까지</h1>
    <p>유사기업(상장사)의 재무제표 · 주식수 · 종가 · 베타를 공시와 시세에서 받아 유사기업 표를 채우고 가중평균자본비용을 계산합니다. 무위험이자율 · 프리미엄 · 부채비용처럼 판단이 들어가는 값은 넣은 값만 씁니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>

  <details id="wcRules" class="card lsrules">
    <summary><span class="kicker">기준</span><span>무엇을 어디서 받아 어떻게 계산하나</span><span id="wcRulesWhen" class="lsrules-when"></span></summary>
    <div id="wcRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>

  <div class="card">
    <div class="cardhead"><span class="kicker">1</span>유사기업과 평가기준일</div>
    <div class="bkform">
      <label>평가기준일<input id="wcDate" type="date"></label>
      <label>대상회사 이름 <small class="muted">(엑셀 제목 · 비워도 됨)</small><input id="wcTarget" type="text" maxlength="40" autocomplete="off"></label>
      <label class="grow">유사기업 <small class="muted">(상장사 이름 또는 종목코드 — 쉼표나 줄바꿈으로 나눔, ${12}곳까지)</small>
        <textarea id="wcPeers" rows="2" spellcheck="false" placeholder="종목코드 6자리 또는 회사 이름"></textarea></label>
    </div>
    <div class="cardhead" style="margin-top:18px"><span class="kicker">2</span>직접 넣는 값 <small class="muted" style="font-weight:400">% 단위 · 비워 두면 계산하지 않고 어느 칸인지 알립니다</small></div>
    <div class="wcparams">
      ${PARAMS.map(([k, nm, ph]) => `<div class="wcparam"><label>${esc(nm)}<span class="wcpct"><input id="wcP_${k}" type="text" inputmode="decimal" autocomplete="off"><i>%</i></span></label>
        <label class="wcnote">근거 메모 <small class="muted">(엑셀에 적힘)</small><input id="wcN_${k}" type="text" maxlength="200" autocomplete="off" placeholder="${esc(ph)}"></label></div>`).join('')}
    </div>
    <div class="bkform" style="margin-top:14px">
      <label>베타 기간<select id="wcPeriod"><option value="5">5년 주간</option><option value="2">2년 주간</option></select></label>
      <label>유사기업 비차입베타<select id="wcBstat"><option value="mean">평균</option><option value="median">중앙값</option></select></label>
      <label>목표 부채/시가총액<select id="wcDstat"><option value="mean">평균</option><option value="median">중앙값</option></select></label>
    </div>
    <details class="wckic"><summary>한국공인회계사회 베타 조회 값 붙여넣기 <small class="muted">(붙여 넣으면 계산한 베타 대신 이 값을 씁니다)</small></summary>
      <textarea id="wcKic" rows="4" spellcheck="false" placeholder="베타 조회 화면의 표에서 유사기업 줄을 통째로 복사해 붙여 넣습니다 (조회일자 … 5년베타 포인트수)"></textarea>
    </details>
    <div class="cardhead" style="margin-top:18px"><span class="kicker">3</span>DCF 입력값 <small class="muted" style="font-weight:400">받은 추정치 · 비워 두면 WACC · Proxy만 채우고 DCF 시트는 양식만 실립니다</small></div>
    <div class="bkform">
      <label>금액 단위<select id="wcD_unit"><option value="">고르세요</option><option value="1">원</option><option value="1000">천원</option><option value="1000000">백만원</option></select></label>
      <label>추정 첫 해<input id="wcD_y0" type="text" inputmode="numeric" maxlength="4" autocomplete="off" placeholder="예: 2026"></label>
      <label>추정 연수<select id="wcD_n">${[1, 2, 3, 4, 5, 6, 7, 8, 9, 10].map((k) => `<option value="${k}"${k === 5 ? ' selected' : ''}>${k}년</option>`).join('')}</select></label>
    </div>
    <div class="scroll wcdscroll"><table class="bktable wcdgrid"><tbody id="wcD_grid"></tbody></table></div>
    <p class="note">엑셀에서 한 줄(여러 해)을 복사해 그 줄의 첫 해 칸에 붙여 넣으면 옆 칸까지 채워집니다. 여러 줄을 한꺼번에 붙여 넣으면 아래 줄로 이어집니다(줄 이름이 같이 복사되면 이름은 건너뜀). 빈 해는 0으로 채우지 않고 어느 칸인지 알립니다.</p>
    <div class="bkform wcdopts">
      <label>순운전자본 변동 줄의 부호<select id="wcD_nwc_sign"><option value="">고르세요</option><option value="cf">현금흐름표 부호 — 음수면 돈이 나감</option><option value="inc">증가액 — 양수면 돈이 나감</option></select></label>
      <label>감가상각비 줄<select id="wcD_da_mode"><option value="">고르세요</option><option value="asis">회사 추정 그대로 (신규 투자분 상각이 들어 있음)</option><option value="split">기존 자산분만 (신규 투자분은 투자액 ÷ 내용연수로 다시 계산)</option></select></label>
      ${DSCAL.map(([k, nm, ph]) => `<label>${esc(nm)}<input id="wcD_${k}" type="text" inputmode="decimal" autocomplete="off" placeholder="${esc(ph)}"></label>`).join('')}
    </div>
    <p class="note">투자액은 추정기간에 넣은 투자계획을 빼고, 영구기간만 투자액 = 감가상각비로 둡니다. 투자액 줄이 비어 있으면 감가상각비로 대신 채우지 않습니다.</p>
    <div class="scbar">
      <button id="wcRun" class="primary alt">계산</button>
      <button id="wcXlsx" disabled>DCF · WACC · Proxy 엑셀 받기</button>
      <span id="wcState" class="note" style="margin:0"></span>
    </div>
  </div>
  <div id="wcOut"></div>`;

  const today = new Date();
  $('#wcDate').value = '';
  $('#wcDate').max = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;

  /* ---------- 기준표 */
  function drawRules(o) {
    if (!o || !o.checks) return;
    const checks = o.checks.map((c) => `<tr><td data-h="받는 것"><b>${esc(c.name)}</b></td><td data-h="어떻게">${esc(c.how)}</td><td data-h="알리는 것">${esc(c.diff)}</td></tr>`).join('');
    $('#wcRulesWhen').textContent = `${o.checked} 확인`;
    $('#wcRulesBody').innerHTML = `
      <div class="scroll vcrulewrap"><table class="lsrule vcrule"><tr class="h"><th>받는 것</th><th>어떻게</th><th>알리는 것 · 한계</th></tr>${checks}</table></div>
      <div class="lsrules-say"><b>읽는 법</b><ul>${o.read.map((t) => `<li>${esc(t)}</li>`).join('')}</ul></div>
      <div class="lsrules-say"><b>하지 않는 것</b><ul>${o.skip.map((t) => `<li>${esc(t)}</li>`).join('')}</ul></div>
      <p class="lsrules-say"><small class="muted">세율표 근거: ${esc(o.src)}</small></p>`;
  }
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).wacc;
  drawRules(pre);
  api('/api/wacc/rules').then(drawRules).catch(() => {
    if (!pre) $('#wcRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------- DCF 입력 칸 (줄 × 해) */
  const dN = () => Number($('#wcD_n').value) || 5;
  function drawGrid() {
    const n = dN();
    const y0 = parseInt($('#wcD_y0').value, 10);
    const yr = (j) => (y0 >= 1990 && y0 <= 2100 ? String(y0 + j) : `${j + 1}번째 해`);
    const head = `<tr><th class="l">줄</th>${Array.from({ length: n }, (_, j) => `<th>${esc(yr(j))}</th>`).join('')}<th>내용연수(년)</th></tr>`;
    const body = DROWS.map(([k, nm, hint]) => {
      const row = S.d.rows[k] || [];
      const cells = Array.from({ length: n }, (_, j) => `<td data-h="${esc(yr(j))}"><input class="wcdin" data-r="${k}" data-j="${j}" type="text" inputmode="decimal" autocomplete="off" value="${esc(row[j] || '')}"></td>`).join('');
      const life = DINV.includes(k) ? `<td data-h="내용연수(년)"><input class="wcdin life" data-life="${k}" type="text" inputmode="decimal" autocomplete="off" value="${esc(S.d.life[k] || '')}" title="'기존 자산분만'을 골랐을 때 씁니다"></td>` : '<td class="none"></td>';
      return `<tr class="wcdrow"><td class="l">${esc(nm)}${hint ? `<small>${esc(hint)}</small>` : ''}</td>${cells}${life}</tr>`;
    }).join('');
    $('#wcD_grid').innerHTML = head + body;
  }
  const isNum = (s) => { const t = String(s).replace(/[\s,₩원]/g, ''); return /^\(?[△▲−–-]?\d*\.?\d+\)?$/.test(t) || /^[-–—−]$/.test(t); };
  function pasteGrid(t, text) {
    const order = DROWS.map((r) => r[0]);
    const r0 = order.indexOf(t.dataset.r);
    const j0 = Number(t.dataset.j);
    const n = dN();
    text.replace(/\r/g, '').replace(/\n+$/, '').split('\n').forEach((ln, li) => {
      const k = order[r0 + li];
      if (!k) return;
      const cells = ln.split('\t').map((c) => c.trim());
      let named = false;
      while (cells.length && cells[0] !== '' && !isNum(cells[0])) { cells.shift(); named = true; }
      while (named && cells.length > 1 && cells[0] === '') cells.shift();
      const row = S.d.rows[k] || (S.d.rows[k] = []);
      cells.forEach((c, i) => { if (j0 + i < n) row[j0 + i] = c; });
    });
    drawGrid();
  }
  function dcfState() {
    const n = dN();
    const rows = {};
    DROWS.forEach(([k]) => { rows[k] = Array.from({ length: n }, (_, j) => ((S.d.rows[k] || [])[j] || '').trim()); });
    const o = { unit: $('#wcD_unit').value, y0: $('#wcD_y0').value.trim(), n, rows, life: { ...S.d.life }, nwc_sign: $('#wcD_nwc_sign').value, da_mode: $('#wcD_da_mode').value };
    DSCAL.forEach(([k]) => { o[k] = $(`#wcD_${k}`).value.trim(); });
    return o;
  }
  drawGrid();

  /* ---------- 보낼 상태 */
  const names = () => $('#wcPeers').value.split(/[,\n]+/).map((t) => t.trim()).filter(Boolean);
  function state() {
    const params = { period: $('#wcPeriod').value, beta_stat: $('#wcBstat').value, de_stat: $('#wcDstat').value };
    const notes = {};
    PARAMS.forEach(([k]) => { params[k] = $(`#wcP_${k}`).value.trim(); notes[k] = $(`#wcN_${k}`).value.trim(); });
    return {
      date: $('#wcDate').value, target: $('#wcTarget').value.trim(), params, notes, kicpa: $('#wcKic').value,
      peers: names().map((q) => ({ q, ...(S.edits[S.alias[q] || q] || {}) })),
      dcf: dcfState(),
    };
  }

  const pct = (v, d = 2) => (v == null ? '' : `${fmt(v * 100, d)}%`);
  const mil = (v) => (v == null ? '' : fmt(v / 1e6, 0));
  const b3 = (v) => (v == null ? '<span class="muted">없음</span>' : fmt(v, 3));

  /* ---------- 결과 그리기 */
  function draw() {
    const R = S.res;
    const el = $('#wcOut');
    if (!R) { el.innerHTML = ''; return; }
    const need = R.need.length ? `<div class="alert warn"><div class="h">아직 계산하지 못했습니다 — 채울 칸 ${R.need.length}곳</div><ul>${R.need.map((t) => `<li>${esc(t)}</li>`).join('')}</ul></div>` : '';
    const say = R.say.length ? `<div class="alert info"><div class="h">확인할 것</div><ul>${R.say.map((t) => `<li>${esc(t)}</li>`).join('')}</ul></div>` : '';
    const per = R.opts.period;
    const rows = R.peers.map((p, i) => {
      if (p.error) return `<tr class="wcrow"><td class="l" data-h="유사기업"><b>${esc(p.q)}</b></td><td class="l bad" colspan="10">${esc(p.error)}</td></tr>`;
      const ed = p.edit || {};
      const open = S.open[p.q];
      const inp = (k, v, ph, w) => `<input class="wcin${ed[k] ? ' on' : ''}" data-q="${esc(p.q)}" data-k="${k}" type="text" inputmode="decimal" value="${ed[k] ? esc(k === 'tax' ? v : Number(v).toLocaleString('ko-KR', { maximumFractionDigits: 4 })) : ''}" placeholder="${esc(ph)}" style="width:${w}px" title="비워 두면 받은 값을 씁니다">`;
      return `<tr class="wcrow${open ? ' open' : ''}">
        <td class="l" data-h="유사기업"><button class="wcname" data-open="${esc(p.q)}" title="이자부부채 계정 · 받은 자료 보기">${open ? '▾' : '▸'} ${esc(p.name)}</button><small>${esc(p.code)} · ${esc(p.fs.div)} ${esc(p.fs.report)}</small></td>
        <td data-h="이자부부채(백만)">${mil(p.debt)}<small>계정 ${p.pick.length}개</small></td>
        <td data-h="종가">${inp('price', p.price, fmt(p.price0.close, 0), 78)}<small>${esc(p.price0.date)}</small></td>
        <td data-h="유통주식수">${inp('out', p.out, p.shares.out == null ? '넣어 주세요' : fmt(p.shares.out, 0), 104)}<small>결산일 ${esc(p.shares.stlm)}</small></td>
        <td data-h="시가총액(백만)">${mil(p.mcap)}</td>
        <td data-h="부채/시가총액">${pct(p.de, 1)}</td>
        <td data-h="세율(%)">${inp('tax', p.tax == null ? '' : +(p.tax * 100).toFixed(4), p.tax0.rate == null ? '넣어 주세요' : fmt(p.tax0.rate * 100, 1), 62)}</td>
        <td data-h="2년 조정베타" class="${per === '2' ? 'wcuse' : ''}">${b3(p.b2)}</td>
        <td data-h="2년 비차입" class="${per === '2' ? 'wcuse' : ''}">${b3(p.u2)}</td>
        <td data-h="5년 조정베타" class="${per === '5' ? 'wcuse' : ''}">${b3(p.b5)}</td>
        <td data-h="5년 비차입" class="${per === '5' ? 'wcuse' : ''}">${b3(p.u5)}</td>
      </tr>${open ? `<tr class="bkdetail"><td colspan="11">${detail(p)}</td></tr>` : ''}`;
    }).join('');
    const agg = (key, label) => {
      const a = R.agg[key];
      return `<tr class="wcagg"><td class="l" data-h="">${label}</td><td></td><td></td><td></td><td></td>
        <td data-h="부채/시가총액" class="${R.opts.de_stat === key ? 'wcuse' : ''}">${pct(a.de, 1)}</td><td data-h="세율">${pct(a.tax, 1)}</td>
        <td data-h="2년 조정베타">${b3(a.b2)}</td><td data-h="2년 비차입" class="${per === '2' && R.opts.beta_stat === key ? 'wcuse' : ''}">${b3(a.u2)}</td>
        <td data-h="5년 조정베타">${b3(a.b5)}</td><td data-h="5년 비차입" class="${per === '5' && R.opts.beta_stat === key ? 'wcuse' : ''}">${b3(a.u5)}</td></tr>`;
    };
    const st = R.steps;
    const step = (nm, v, how, key) => `<tr class="${key ? 'wckey' : ''}"><td class="l" data-h="항목">${nm}</td><td data-h="값">${v}</td><td class="l wchow" data-h="계산">${how}</td></tr>`;
    const steps = st ? `
      <div class="card">
        <div class="cardhead"><span class="kicker">WACC</span><b class="wcbig">${pct(st.wacc, 2)}</b><span class="muted" style="font-weight:400">자기자본비용 ${pct(st.ke)} × ${pct(st.we, 1)} + 세후 부채비용 ${pct(st.kd_after)} × ${pct(st.wd, 1)}</span></div>
        <div class="scroll wcwrap"><table class="bktable wcsteps"><tbody>
          <tr><th class="l">항목</th><th>값</th><th class="l">계산</th></tr>
          ${step('무위험이자율 (Rf)', pct(st.rf, 3), '넣은 값')}
          ${step('시장위험프리미엄 (MRP)', pct(st.mrp), '넣은 값')}
          ${step('유사기업 비차입베타', fmt(st.bu, 4), `${esc(R.labels.period)} 비차입 조정베타의 ${esc(R.labels.beta_stat)} (베타 출처: ${esc(R.opts.beta_src === '한공회' ? '한공회 붙여넣기' : '대시보드 계산')})`)}
          ${step('목표 부채/시가총액', pct(st.de, 2), `유사기업 부채/시가총액의 ${esc(R.labels.de_stat)}`)}
          ${step('대상회사 세율', pct(st.tax, 1), '넣은 값')}
          ${step('차입베타', fmt(st.bl, 4), `${fmt(st.bu, 4)} × (1 + (1 − ${pct(st.tax, 1)}) × ${pct(st.de, 2)})`)}
          ${step('규모프리미엄 (SRP)', pct(st.srp), '넣은 값')}
          ${step('회사특수위험', pct(st.csr), st.csr ? '넣은 값' : '넣지 않음 (0)')}
          ${step('자기자본비용 (Ke)', pct(st.ke), `${pct(st.rf, 3)} + ${pct(st.mrp)} × ${fmt(st.bl, 4)} + ${pct(st.srp)}${st.csr ? ` + ${pct(st.csr)}` : ''}`)}
          ${step('세전 부채비용 (Kd)', pct(st.kd, 3), '넣은 값')}
          ${step('세후 부채비용', pct(st.kd_after), `${pct(st.kd, 3)} × (1 − ${pct(st.tax, 1)})`)}
          ${step('부채 비중', pct(st.wd, 2), `${pct(st.de, 2)} ÷ (1 + ${pct(st.de, 2)})`)}
          ${step('자기자본 비중', pct(st.we, 2), '1 − 부채 비중')}
          ${step('WACC', pct(st.wacc, 4), `${pct(st.ke)} × ${pct(st.we, 2)} + ${pct(st.kd_after)} × ${pct(st.wd, 2)}`, true)}
        </tbody></table></div>
      </div>` : '';
    el.innerHTML = `
      <div class="card">
        <div class="cardhead"><span class="kicker">유사기업</span>평가기준일 ${esc(R.date)} <small class="muted" style="font-weight:400">금액은 백만원 · 칸에 값을 넣으면 받은 값 대신 씁니다 · 굵은 칸이 WACC에 쓰인 값</small></div>
        ${need}${say}
        <div class="scroll wcwrap"><table class="bktable wctab"><tbody>
          <tr><th class="l">유사기업</th><th>이자부부채</th><th>종가</th><th>유통주식수</th><th>시가총액</th><th>부채/<br>시가총액</th><th>세율(%)</th><th>2년<br>조정베타</th><th>2년<br>비차입</th><th>5년<br>조정베타</th><th>5년<br>비차입</th></tr>
          ${rows}${R.peers.some((p) => !p.error) ? agg('mean', '평균') + agg('median', '중앙값') : ''}
        </tbody></table></div>
      </div>${steps}${dcfCard(R.dcf, !!st)}`;
    $('#wcXlsx').disabled = !st;
  }

  /* ---------- DCF 결과 */
  function dcfCard(D, hasW) {
    if (!D) return '';
    const list = (cls, h, a) => (a && a.length ? `<div class="alert ${cls}"><div class="h">${h}</div><ul>${a.map((t) => `<li>${esc(t)}</li>`).join('')}</ul></div>` : '');
    if (D.need.length) {
      return `<div class="card"><div class="cardhead"><span class="kicker">DCF</span>아직 계산하지 못했습니다</div>
        ${list('warn', `채울 칸 ${D.need.length}곳${hasW ? ' — WACC와 엑셀의 WACC · Proxy 시트는 그대로 나옵니다 (DCF 시트는 양식만)' : ''}`, D.need)}${list('info', '확인할 것', D.say)}</div>`;
    }
    const won = (v) => (v === '' || v == null ? '—' : `${fmt(v, 0)}원`);
    const cell = (k, v) => (v == null || v === '' ? '' : k === 'per' ? fmt(v, 2) : k === 'pvif' ? fmt(v, 4) : fmt(v, 0));
    const strong = { ebit: 1, nop: 1, fcf: 1, pv: 1 };
    const head = `<tr><th class="l">${esc(D.unit)}</th>${D.years.map((y) => `<th>${esc(String(y))}</th>`).join('')}<th>영구기간</th></tr>`;
    const lines = D.lines.map((l) => `<tr class="${strong[l.k] ? 'wcdb' : ''}${l.k === 'cap' ? ' wcdcap' : ''}"><td class="l">${esc(l.name)}</td>${l.v.map((v) => `<td>${cell(l.k, v)}</td>`).join('')}<td>${cell(l.k, l.t)}</td></tr>`).join('');
    const s = D.sum;
    const sum = [['추정기간 현재가치 합계', fmt(s.cum, 0)], ['영구가치의 현재가치', fmt(s.tv, 0)], ['영업가치', fmt(s.ev, 0)], ['(+) 비영업자산', fmt(s.noa, 0)], ['(−) 이자부부채', fmt(s.ibd, 0)],
      ['주식가치', fmt(s.eq, 0)], ['총 주식 수', fmt(s.shares, 0)], ['적용 WACC · 영구성장률', `${pct(s.wacc, 2)} · ${pct(s.g, 2)}`]]
      .map(([a, b]) => `<tr><td class="l">${a}</td><td>${b}</td></tr>`).join('');
    const sens = D.sens.ps.map((row, i) => `<tr><th>${pct(D.sens.w[i], 2)}</th>${row.map((v, j) => `<td class="${i === 2 && j === 2 ? 'wcuse' : ''}">${v === '' ? '—' : fmt(v, 0)}</td>`).join('')}</tr>`).join('');
    const a = D.alt;
    return `<div class="card">
      <div class="cardhead"><span class="kicker">DCF</span><b class="wcbig">${won(s.ps)}</b><span class="muted" style="font-weight:400">주당 가치 · 금액은 ${esc(D.unit)} · 감가상각비 줄: ${D.mode === 'split' ? '기존 자산분 + 신규 투자분 다시 계산' : '회사 추정 그대로'}</span></div>
      ${list('info', '확인할 것', D.say)}
      <div class="wcdcmp">
        <div><small>투자계획 반영 (추정기간 투자액 ${fmt(D.capex.plan, 0)})</small><b>${won(s.ps)}</b></div>
        <div><small>견줄 값 — 추정기간에도 투자액 = 감가상각비</small><b>${won(a.ps)}</b></div>
        <div><small>차이</small><b>${a.diff === '' ? '—' : `${a.diff > 0 ? '+' : '−'}${fmt(Math.abs(a.diff), 0)}원`}</b></div>
      </div>
      <div class="scroll wcdscroll"><table class="bktable wcdtab"><tbody>${head}${lines}</tbody></table></div>
      <div class="wcdtwo">
        <div class="scroll"><table class="bktable wcdsum"><tbody>${sum}<tr class="wckey"><td class="l">주당 가치</td><td>${won(s.ps)}</td></tr></tbody></table></div>
        <div><div class="scroll"><table class="bktable wcdsens"><tbody><tr><th class="l">WACC ＼ 영구성장률</th>${D.sens.g.map((v) => `<th>${pct(v, 2)}</th>`).join('')}</tr>${sens}</tbody></table></div>
          <p class="note">민감도 — 주당 가치(원). 엑셀 DCF 시트에 같은 표가 수식으로 들어갑니다.</p></div>
      </div>
    </div>`;
  }

  function detail(p) {
    const picked = new Set(p.pick);
    const acct = (x) => `<label class="wcacct${x.pick === 'ask' ? ' ask' : ''}"><input type="checkbox" data-q="${esc(p.q)}" data-acct="${x.i}"${picked.has(x.i) ? ' checked' : ''}>
      <span>${esc(x.nm)}${x.pick === 'ask' ? ' <em class="bkpill warn">확인 필요</em>' : ''}</span><b>${fmt(x.a, 0)}</b></label>`;
    const cb = p.calc_beta || {};
    const diff = (v) => (Math.abs(v) < 5e-7 ? '0.000000' : `${v > 0 ? '+' : '−'}${fmt(Math.abs(v), 6)}`);
    const cmp = (k) => {
      const mine = cb[`adj${k}`], used = p[`b${k}`];
      if (p.beta_src !== '한공회') return `${k}년 ${mine == null ? `없음 (수익률 ${cb[`n${k}`] || 0}개)` : `${fmt(mine, 6)} (실질 ${fmt(cb[`raw${k}`], 6)} · ${cb[`n${k}`]}개)`}`;
      return `${k}년 한공회 ${used == null ? '없음' : fmt(used, 6)} · 계산값 ${mine == null ? '없음' : `${fmt(mine, 6)} (차이 ${used == null ? '—' : diff(mine - used)})`}`;
    };
    const sh = p.shares;
    return `<div class="wcdet">
      <div><h4>이자부부채로 더할 계정 <small class="muted">${esc(p.fs.div)} 재무상태표 · ${esc(p.fs.names[0])} · 원</small></h4>
        <div class="wcaccts">${p.liab.map(acct).join('') || '<span class="muted">부채 계정을 찾지 못했습니다.</span>'}</div>
        ${p.others.length ? `<details class="wcother"><summary>부채 묶음 밖의 계정 ${p.others.length}개 보기</summary><div class="wcaccts">${p.others.map(acct).join('')}</div></details>` : ''}
        <p class="note">소계와 세부 계정이 함께 있으면 한쪽만 고르세요. 고른 계정이 엑셀 Proxy 시트에 노란 칸으로 표시됩니다.</p></div>
      <div><h4>받은 자료</h4>
        <dl class="wcsrc">
          <div><dt>재무제표</dt><dd>${esc(p.fs.div)} · ${esc(p.fs.report)} · 결산일 ${esc(p.fs.stlm)}</dd></div>
          <div><dt>주식수 (DART 주식의 총수)</dt><dd>발행 ${fmt(sh.issued, 0)} − 자기 ${sh.treasury == null ? '읽지 못함' : fmt(sh.treasury, 0)} = 유통 ${sh.out == null ? '—' : fmt(sh.out, 0)}</dd></div>
          <div><dt>종가 (네이버 일별 시세)</dt><dd>${esc(p.price0.date)} · ${fmt(p.price0.close, 0)}원</dd></div>
          <div><dt>세율</dt><dd>${esc(p.tax0.why || '')}</dd></div>
          <div><dt>베타 (기준일자 ${esc(p.beta_end || cb.end || '')})</dt><dd>${cmp('2')}<br>${cmp('5')}</dd></div>
        </dl></div>
    </div>`;
  }

  /* ---------- 계산 · 엑셀 */
  async function run(quiet) {
    const st = state();
    if (!st.date) return toast('평가기준일을 넣어 주세요.', true);
    if (!st.peers.length) return toast('유사기업을 한 곳 이상 넣어 주세요.', true);
    const seq = ++S.seq;
    S.busy = true;
    $('#wcRun').disabled = true;
    $('#wcState').textContent = quiet ? '다시 계산하는 중…' : `유사기업 ${st.peers.length}곳의 공시 · 시세를 받는 중…`;
    try {
      const R = await post('/api/wacc/calc', st);
      if (seq !== S.seq) return;
      const typed = names();
      R.peers.forEach((p, i) => { if (!p.error && typed[i]) S.alias[typed[i]] = p.q; });
      S.res = R;
      draw();
      $('#wcState').textContent = R.steps ? '' : '빠진 칸을 채우면 WACC가 나옵니다.';
    } catch (e) {
      if (seq !== S.seq) return;
      $('#wcState').textContent = '';
      toast(e.message || '계산하지 못했습니다.', true, 6000);
    } finally {
      if (seq === S.seq) { S.busy = false; $('#wcRun').disabled = false; }
    }
  }
  let timer = 0;
  const later = () => { clearTimeout(timer); if (S.res) timer = setTimeout(() => run(true), 500); };

  $('#wcRun').onclick = () => run(false);
  $('#wcXlsx').onclick = async () => {
    const btn = $('#wcXlsx');
    btn.disabled = true;
    try {
      const r = await post('/api/wacc/xlsx', state());
      await saveFile(r, 'WACC.xlsx');
    } catch (e) { toast(e.message || '엑셀을 만들지 못했습니다.', true, 6000); }
    btn.disabled = !(S.res && S.res.steps);
  };
  ['wcPeriod', 'wcBstat', 'wcDstat'].forEach((id) => { $(`#${id}`).onchange = later; });
  PARAMS.forEach(([k]) => { $(`#wcP_${k}`).addEventListener('change', later); });
  $('#wcKic').addEventListener('change', later);
  ['wcD_unit', 'wcD_nwc_sign', 'wcD_da_mode'].concat(DSCAL.map(([k]) => `wcD_${k}`)).forEach((id) => { $(`#${id}`).addEventListener('change', later); });
  $('#wcD_n').addEventListener('change', () => { drawGrid(); later(); });
  $('#wcD_y0').addEventListener('change', () => { drawGrid(); later(); });
  $('#wcD_grid').addEventListener('input', (ev) => {
    const t = ev.target;
    if (t.dataset.life) S.d.life[t.dataset.life] = t.value;
    else if (t.dataset.r) (S.d.rows[t.dataset.r] || (S.d.rows[t.dataset.r] = []))[Number(t.dataset.j)] = t.value;
  });
  $('#wcD_grid').addEventListener('change', later);
  $('#wcD_grid').addEventListener('paste', (ev) => {
    const t = ev.target;
    const text = (ev.clipboardData || window.clipboardData).getData('text') || '';
    if (!t.dataset.r || !/[\t\n]/.test(text.replace(/[\r\n]+$/, ''))) return;
    ev.preventDefault();
    pasteGrid(t, text);
    later();
  });
  $('#wcOut').addEventListener('click', (ev) => {
    const b = ev.target.closest('[data-open]');
    if (!b) return;
    S.open[b.dataset.open] = !S.open[b.dataset.open];
    draw();
  });
  $('#wcOut').addEventListener('change', (ev) => {
    const t = ev.target;
    const q = t.dataset.q;
    if (!q) return;
    const e = S.edits[q] || (S.edits[q] = {});
    if (t.dataset.k) {
      const v = t.value.trim();
      if (v) e[t.dataset.k] = v; else delete e[t.dataset.k];
    } else if (t.dataset.acct != null) {
      const p = S.res.peers.find((x) => x.q === q);
      const set = new Set(e.pick || p.pick);
      const i = Number(t.dataset.acct);
      if (t.checked) set.add(i); else set.delete(i);
      e.pick = [...set].sort((a, b) => a - b);
    }
    clearTimeout(timer);
    run(true);
  });
})();
