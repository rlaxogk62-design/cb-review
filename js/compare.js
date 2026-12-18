/* ㉒ 동종 회사 비교 화면 — 계산은 compare.py(식은 dupont.py, 숫자는 kfin.py). PC·웹 모두 — app.js의 toolInit이 붙인다.
 * 회사 이름 여러 개 → 한 곳씩 DART 주요계정을 읽고(2회 조회) 대상 회사를 나머지의 중앙값·범위와 견준다.
 * app.js의 $, esc, fmt, toast, api, saveFile, bkFind, evLi, evClick을 쓴다.
 */
'use strict';
(function () {
  const box = $('#cmpTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';
  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const S = { r: null, codes: [], fs: 'auto', mode: 'avg', back: 0, view: 'cells', cell: null, evs: [], running: false, lost: [], rules: '' };
  const FLAG = { far: ['크게 벗어남', 'warn'], out: ['범위 밖', 'info'] };

  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">분석적 절차 · 회사 비교</div>
    <h1>비교회사들 사이에서 대상 회사가 어디에 있는지</h1>
    <p>회사 이름을 여러 개 넣으면 사업보고서의 비율을 나란히 계산해, 대상 회사가 나머지 회사들의 <b>중앙값과 범위</b>에서
      얼마나 떨어져 있는지 보여 줍니다. 앞 해와의 변화도 같은 방식으로 견줍니다. 벗어난 칸은 물어볼 자리이지 잘못이라는 뜻이 아닙니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="bkform cmform">
      <label>대상 회사<input id="cmMe" placeholder="회사 이름 또는 종목코드" autocomplete="off"></label>
      <label class="grow">비교회사 (한 줄에 하나 또는 쉼표로, 14곳까지)<textarea id="cmPeers" rows="4" placeholder="회사B&#10;회사C&#10;123456"></textarea></label>
    </div>
    <div class="scbar"><button id="cmRun" class="primary alt">견주기</button><button id="cmXlsx" disabled>수식 엑셀</button><span id="cmProg" class="muted"></span></div>
    <div class="note">회사마다 DART를 2회 조회합니다. 비교회사는 직접 고르셔야 합니다 — 사업보고서의 경쟁사나 평가보고서의 유사기업을 넣으세요.</div>
  </div>
  <details class="card lsrules" id="cmRules" open><summary><span class="kicker">기준</span><span>비율의 식과 벗어남 표시</span></summary><div id="cmRulesBody"></div></details>
  <div id="cmOut" class="hidden"></div>`;

  function rulesDraw(o) {
    if (S.rules === JSON.stringify(o)) return;
    S.rules = JSON.stringify(o);
    $('#cmRulesBody').innerHTML = `<ul class="kfhow">${o.how.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>
      <div class="scroll"><table class="lsrule kfrule"><tr class="h"><th>비율</th><th>식</th></tr>${o.ratios.map((r) => `<tr><td><b>${esc(r.name)}</b></td><td>${esc(r.f)}</td></tr>`).join('')}</table></div>
      <p class="lsrules-say"><b>읽는 것</b>: ${esc(o.read)}</p>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).compare;
  if (pre) rulesDraw(pre);
  api('/api/compare/rules').then(rulesDraw).catch(() => { if (!pre) $('#cmRulesBody').textContent = '기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.'; });

  const show = (u, v) => {
    if (v == null) return '—';
    if (S.view === 'diff') {
      const x = u === '%' ? v * 100 : v, t = Math.abs(x).toFixed(u === '%' ? 1 : 2);
      return `${+t === 0 ? '' : x > 0 ? '+' : '−'}${t}${u === '%' ? '%p' : u}`;
    }
    return u === '%' ? `${(v * 100).toFixed(1)}%` : `${v.toFixed(2)}${u}`;
  };
  const eok = (v) => (v == null ? '—' : `${fmt(v / 1e8)}억`);

  /* 점 띠 — 나머지 회사는 회색 점, 대상은 올리브 점, 세로선은 중앙값 */
  function strip(r) {
    const vs = S.r.cos.map((c, j) => ({ n: c.corp.corp_name, v: c[S.view][r.k].v, me: !j })).filter((x) => x.v != null);
    const st = S.r.stat[S.view][r.k];
    if (vs.length < 2 || !st.n) return '';
    const lo = Math.min(...vs.map((x) => x.v)), hi = Math.max(...vs.map((x) => x.v)), w = hi - lo || 1, at = (v) => 4 + ((v - lo) / w) * 92;
    return `<span class="cmstrip"><u style="left:${at(st.med)}%" title="중앙값 ${show(r.unit, st.med)}"></u>${[...vs].reverse().map((x) => `<i class="${x.me ? 'me' : ''}" style="left:${at(x.v)}%" title="${esc(x.n)} ${show(r.unit, x.v)}"></i>`).join('')}</span>`;
  }
  function detail(cols) {
    const c = S.r.cos[S.cell.j], r = S.r.ratios.find((x) => x.k === S.cell.k), v = c[S.view][r.k], diff = S.view === 'diff';
    return `<tr class="bkdetail"><td colspan="${cols}"><div class="kfcalc">${esc(c.corp.corp_name)} · ${esc(r.name)}${diff ? ' 변화' : ''}: ${diff ? '올해 − 앞 해' : esc(r.f)}
      ${v.f ? ` = <b>${esc(v.f)}</b>` : ''}${v.v != null ? ` = <b>${show(r.unit, v.v)}</b>${diff ? '' : ' <span class="muted">(금액은 백만 단위)</span>'}` : ''}${v.why ? `<div class="warnc">${esc(v.why)}</div>` : ''}</div>
      <ul class="lswhy">${evLi(S.evs, `${c.corp.corp_name} ${r.name} — ${c.end} 결산`, c.cells[r.k].ev)}</ul></td></tr>`;
  }

  function draw() {
    const r = S.r, out = $('#cmOut');
    out.classList.remove('hidden'); S.evs = [];
    const al = r.notes.map((n) => `<div class="alert warn">${esc(n)}</div>`).join('')
      + r.gone.concat(S.lost).map((g) => `<div class="alert bad">${esc(g.corp.corp_name)}: 넣지 않았습니다 — ${esc(g.why)}</div>`).join('');
    $('#cmXlsx').disabled = r.cos.length < 2;
    const me = r.cos[0], st = r.stat[S.view], hit = r.ratios.filter((x) => st[x.k].flag);
    const btn = (j, k, u, w) => {
      const v = r.cos[j][S.view][k], on = S.cell && S.cell.k === k && S.cell.j === j && S.cell.w === w;
      return `<button class="kfcell${on ? ' on' : ''}${v.v == null ? ' none' : ''}" data-cell="${j}:${k}:${w}" title="${esc(v.why || '식과 근거 보기')}">${show(u, v.v)}</button>`;
    };
    const chips = (name, list, cur) => `<div class="chips">${list.map(([k, n]) => `<button class="chip${cur === k ? ' on' : ''}" data-${name}="${k}">${n}</button>`).join('')}</div>`;
    out.innerHTML = `<div class="card"><div class="cardhead"><span>${esc(me.corp.corp_name)}</span><span class="muted">${esc(me.end)} 결산 · ${esc(me.fs)} · 비교회사 ${r.cos.length - 1}곳</span></div>${al}
      <div class="kfopts">${chips('view', [['cells', '비율'], ['diff', '앞 해와의 변화']], S.view)}${chips('back', [[0, '최근 해'], [1, '한 해 전']], S.back)}${chips('fs', [['auto', '연결 먼저'], ['OFS', '별도만']], S.fs)}${chips('mode', [['avg', '평균 잔액'], ['end', '기말 잔액']], S.mode)}</div>
      <p class="kfsay">${hit.length ? `나머지 회사들에서 벗어난 비율 ${hit.length}개: ${hit.map((x) => `${esc(x.name)} ${show(x.unit, me[S.view][x.k].v)} (중앙값 ${show(x.unit, st[x.k].med)})`).join(' · ')}` : '나머지 회사들의 범위를 벗어난 비율이 없습니다.'}</p>
      <div class="cmwrap"><table class="bktable kftab cmsum"><tr><th class="l">비율</th><th>대상 회사</th><th>중앙값</th><th>나머지 범위</th><th class="l">자리</th><th class="l">순위 · 표시</th></tr>
      ${r.ratios.map((x) => {
        const s = st[x.k], f = s.flag && FLAG[s.flag];
        return `<tr><td class="l">${esc(x.name)}</td><td data-h="대상">${btn(0, x.k, x.unit, 'a')}</td><td data-h="중앙값">${show(x.unit, s.med)}</td><td data-h="범위">${s.n ? `${show(x.unit, s.lo)} ~ ${show(x.unit, s.hi)}` : '—'}</td>
          <td class="l cms">${strip(x)}</td><td class="l">${s.rank ? `<span class="muted">${s.n + 1}곳 가운데 높은 쪽 ${s.rank}번째</span>` : ''}${f ? ` <span class="bkpill ${f[1]}">${f[0]}</span>` : ''}</td></tr>${S.cell && S.cell.w === 'a' && S.cell.k === x.k ? detail(6) : ''}`;
      }).join('')}</table></div>
      <p class="note cmkey"><span class="me">대상 회사</span><span class="pe">비교회사</span><span class="md">비교회사 중앙값</span></p></div>
    <div class="card"><div class="cardhead">회사별 <span class="muted">칸을 누르면 식과 근거가 나옵니다 · 굵은 주황은 나머지 회사들의 울타리 밖</span></div>
      <div class="scroll"><table class="bktable kftab cmall"><tr><th class="l">회사</th><th>매출액</th><th>자산총계</th>${r.ratios.map((x) => `<th>${esc(x.name.replace(/ \(.*/, ''))}</th>`).join('')}</tr>
      ${r.cos.map((c, j) => `<tr${j ? '' : ' class="kfmain"'}><td class="l">${esc(c.corp.corp_name)}<small>${esc(c.corp.stock_code || '비상장')} · ${esc(c.end)} · ${esc(c.fs)}</small></td><td>${eok(c.size.rev)}</td><td>${eok(c.size.assets)}</td>
        ${r.ratios.map((x) => `<td class="${c[S.view][x.k].flag ? 'warn' : ''}">${btn(j, x.k, x.unit, 'b')}</td>`).join('')}</tr>${S.cell && S.cell.w === 'b' && S.cell.j === j ? detail(r.ratios.length + 3) : ''}`).join('')}</table></div></div>`;
  }

  async function table() {
    S.r = await post('/api/compare/table', { codes: S.codes, fs: S.fs, mode: S.mode, back: S.back });
    S.cell = null; draw();
  }
  async function run() {
    if (S.running) return;
    const me = $('#cmMe').value.trim(), names = $('#cmPeers').value.split(/[\n,]+/).map((x) => x.trim()).filter(Boolean);
    if (!me) { toast('대상 회사를 넣어 주세요.', true); return; }
    if (!names.length) { toast('비교회사를 한 곳 이상 넣어 주세요.', true); return; }
    if (names.length > 14) { toast('비교회사는 14곳까지 넣을 수 있습니다.', true); return; }
    S.running = true; $('#cmRun').disabled = true;
    const all = [me, ...names], codes = [], lost = [];
    try {
      for (let i = 0; i < all.length; i++) {
        $('#cmProg').textContent = `${i + 1}/${all.length} ${all[i]} 읽는 중…`;
        try {
          const c = await bkFind(all[i]);
          if (codes.includes(c.corp_code)) { lost.push({ corp: { corp_name: all[i] }, why: '이미 넣은 회사와 같은 회사입니다' }); continue; }
          await post('/api/compare/one', { corp_code: c.corp_code, fs: S.fs });
          codes.push(c.corp_code);
        } catch (e) {
          if (!i) throw new Error(`대상 회사: ${e.message}`);          // 대상 회사를 못 읽으면 멈춘다 — 비교회사가 대상 자리로 올라오지 않게
          lost.push({ corp: { corp_name: all[i] }, why: e.message });
        }
      }
      if (codes.length < 2) throw new Error(`견줄 비교회사를 읽지 못했습니다 — ${lost.map((x) => `${x.corp.corp_name}: ${x.why}`).join(' / ')}`);
      S.codes = codes; S.lost = lost; S.back = 0; S.view = 'cells';
      await table();
      $('#cmRules').open = false;
    } catch (e) { toast(e.message, true); }
    $('#cmProg').textContent = ''; S.running = false; $('#cmRun').disabled = false;
  }
  box.addEventListener('click', async (e) => {
    if (S.r && evClick(S.evs, e)) return;
    const b = e.target.closest('button');
    if (!b) return;
    const d = b.dataset, was = { fs: S.fs, mode: S.mode, back: S.back };
    try {
      if (b.id === 'cmRun') await run();
      else if (b.id === 'cmXlsx') {
        const r = await fetch('/api/compare/xlsx', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ codes: S.codes, fs: S.fs, mode: S.mode, back: S.back }) });
        if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || '엑셀을 만들지 못했습니다.');
        await saveFile(r, '동종회사비교.xlsx');
      } else if (d.view) { S.view = d.view; S.cell = null; draw(); }
      else if (d.back) { S.back = +d.back; await table(); }
      else if (d.fs) { S.fs = d.fs; await table(); }
      else if (d.mode) { S.mode = d.mode; await table(); }
      else if (d.cell) { const [j, k, w] = d.cell.split(':'); S.cell = S.cell && S.cell.k === k && S.cell.j === +j && S.cell.w === w ? null : { j: +j, k, w }; draw(); }
    } catch (err) { Object.assign(S, was); toast(err.message, true); }
  });
}());
