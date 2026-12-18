/* ㉘ WACC 계산 — 유사기업을 넣으면 공시 · 시세로 유사기업 표를 채우고 WACC를 계산, WACC · Proxy 시트 엑셀로 받는다.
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
  const S = { edits: {}, alias: {}, res: null, open: {}, busy: false, seq: 0 };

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
    <div class="scbar">
      <button id="wcRun" class="primary alt">계산</button>
      <button id="wcXlsx" disabled>WACC · Proxy 엑셀 받기</button>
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

  /* ---------- 보낼 상태 */
  const names = () => $('#wcPeers').value.split(/[,\n]+/).map((t) => t.trim()).filter(Boolean);
  function state() {
    const params = { period: $('#wcPeriod').value, beta_stat: $('#wcBstat').value, de_stat: $('#wcDstat').value };
    const notes = {};
    PARAMS.forEach(([k]) => { params[k] = $(`#wcP_${k}`).value.trim(); notes[k] = $(`#wcN_${k}`).value.trim(); });
    return {
      date: $('#wcDate').value, target: $('#wcTarget').value.trim(), params, notes, kicpa: $('#wcKic').value,
      peers: names().map((q) => ({ q, ...(S.edits[S.alias[q] || q] || {}) })),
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
      </div>${steps}`;
    $('#wcXlsx').disabled = !st;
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
