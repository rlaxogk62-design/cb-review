/* ⑯ 공시 점검표 화면 — 계산은 disclose.py. PC·웹 모두 — app.js의 toolInit이 탭을 처음 열 때 붙인다.
 * 공시: 회사 이름 → DART에서 그해 감사보고서·연결감사보고서 원문을 받는다 (회사마다 2~3회 조회, ⑬과 같은 캐시).
 * 내 PC 파일: 고른 파일을 이 화면에서 읽어 /api/disclose/file 로만 보낸다 — PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자 (밖으로 나가지 않고 저장하지 않음).
 * 확인함·해당 없음·메모는 이 화면의 변수에만 두고 조서 엑셀에 싣는다 (새로 고치면 사라짐).
 * app.js의 $, esc, fmt, toast, api, saveFile, bkFind를 쓴다.
 */
'use strict';
(function () {
  const box = $('#discTab');
  if (!box || box.dataset.on) return;
  box.dataset.on = '1';

  const post = (path, body) => api(path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
  const ST = { ok: '있음', miss: '못 찾음', cond: '해당할 때만', unk: '해당 여부 모름', unseen: '재무제표에 안 보임', na: '요구 안 함' };
  const ORDER = ['miss', 'cond', 'unk', 'ok', 'unseen', 'na'];
  const TONE = { ok: 'good', miss: 'bad', cond: 'warn', unk: 'info', unseen: 'line0', na: 'line0' };
  const dc = { mode: 'dart', res: null, g: 0, st: 'open', open: new Set(), marks: {}, files: [], running: false, rulesTouched: false, rulesSig: '', timer: null };
  const grp = () => (dc.res ? dc.res.groups[dc.g] : null);
  const mk = (id) => `${dc.g}:${id}`;

  const y0 = new Date().getFullYear();
  box.innerHTML = `
  <section class="hero">
    <div class="eyebrow">감사 마무리 · 공시 점검</div>
    <h1>감사보고서 주석의 필수 공시를 기준서 문단별로 점검</h1>
    <p>공시된 감사보고서를 회사 이름으로 부르거나 PC의 보고서 파일을 넣으면, K-IFRS 기준서 27개에서 고른 공시 문단마다
      그 공시가 <b>어느 주석에 있는지</b> 찾아 보여 주고, 재무제표에 그 계정이 있는데 <b>못 찾은 공시</b>를 따로 모읍니다.
      찾은 글을 읽어 확인 표시와 메모를 붙이고 조서 엑셀로 받습니다.</p>
    <div class="heroart" aria-hidden="true"><i class="main"></i><i class="inset"></i></div>
  </section>
  <div class="card">
    <div class="chips dcmode" role="tablist">
      <button class="chip on" data-m="dart">공시에서 부르기</button>
      <button class="chip" data-m="file">내 PC 파일 넣기</button>
    </div>
    <div id="dcDart" class="bkform">
      <label class="grow">회사 이름 또는 종목코드<input id="dcName" placeholder="예: 회사A 또는 123456" autocomplete="off"></label>
      <label>사업연도<select id="dcYear"><option value="">가장 최근 공시</option>${[1, 2, 3, 4].map((k) => `<option>${y0 - k}</option>`).join('')}</select></label>
      <label>상장 여부<select id="dcListedD"><option value="auto">종목코드로 (있으면 상장)</option><option value="상장">상장</option><option value="비상장">비상장</option><option value="모름">모름</option></select></label>
    </div>
    <div id="dcFile" class="hidden">
      <div class="ftfiles">
        <div><label class="ctpick"><input type="file" id="dcFiles" accept=".xml,.html,.htm,.zip,.dsd" multiple><span>감사보고서 파일</span></label>
          <span id="dcFilesName" class="muted">연결·별도를 같이 넣으려면 두 파일을 함께 고르거나 DART 원문 묶음(ZIP)을 넣으세요</span></div>
      </div>
      <div class="bkform">
        <label class="grow">회사 이름 (조서 엑셀 표지에만 씁니다 · 비워도 됨)<input id="dcCorp" autocomplete="off"></label>
        <label>상장 여부<select id="dcListedF"><option value="모름">모름</option><option value="상장">상장</option><option value="비상장">비상장</option></select></label>
      </div>
    </div>
    <div class="scbar"><button id="dcStart" class="primary alt">점검하기</button><button id="dcXlsx" disabled>조서 엑셀</button><span id="dcProg" class="muted"></span></div>
    <div class="note" id="dcNoteDart">DART에서 그해 사업보고서에 붙은 감사보고서·연결감사보고서(사업보고서가 없으면 감사보고서 공시)를 받습니다 — 회사마다 2~3회 조회.</div>
    <div class="note hidden" id="dcNoteFile">DART XML·HTML, DART 원문 묶음(ZIP)·DSD를 읽습니다 (PDF·한글·워드는 읽지 않음). 넣은 파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다
      — PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다. 새로 고치면 결과와 메모가 사라지니 조서 엑셀을 받아 두세요.</div>
  </div>
  <details id="dcRules" class="card lsrules" open>
    <summary><span class="kicker">기준</span><span>무엇을 어디서 찾나 — 기준서 문단 · 볼 곳 · 함께 있어야 할 낱말</span><span id="dcRulesWhen" class="lsrules-when"></span></summary>
    <div id="dcRulesBody"><p class="lsrules-say">기준표를 불러오는 중…</p></div>
  </details>
  <div id="dcResult" class="card hidden"></div>`;

  /* ---------------------------------------------------------------- 기준표 (disclose.criteria — 계산이 쓰는 같은 표) */
  function rulesDraw(o) {
    const sig = JSON.stringify(o);
    if (sig === dc.rulesSig) return;
    dc.rulesSig = sig;
    $('#dcRulesWhen').textContent = `기준서 ${o.stds.length}개 · 문단 ${o.n}개 · 원문 대조 ${o.checked}`;
    const st = o.status.map((s) => `<tr><td><span class="bkpill ${TONE[s.k] || ''}">${esc(s.name)}</span></td><td>${esc(s.say)}</td></tr>`).join('');
    const std = o.stds.map((s) => `<details class="dcstd"><summary><b>${esc(s.std)}</b> ${esc(s.name)} <small>${s.items.length}개</small></summary>
      <div class="scroll"><table class="lsrule dcrule"><tr class="h"><th>문단</th><th>점검할 공시</th><th>볼 곳</th><th>함께 있어야 할 낱말</th><th>해당 여부</th></tr>
      ${s.items.map((x) => `<tr><td data-h="문단"><b>${esc(s.std)}.${esc(x.para)}</b></td><td data-h="점검할 공시">${esc(x.say)}${x.scope ? `<small>${esc(x.scope)}</small>` : ''}</td>
        <td data-h="볼 곳">${esc(x.where)}</td><td data-h="낱말">${esc(x.need)}</td>
        <td data-h="해당 여부">${esc(x.when)}${x.cond ? `<small>해당할 때만: ${esc(x.cond)}</small>` : ''}${x.must ? `<small>이게 보이면 꼭: ${esc(x.must)}</small>` : ''}</td></tr>`).join('')}
      </table></div></details>`).join('');
    $('#dcRulesBody').innerHTML = `<p class="lsrules-say"><b>읽는 법</b>: ${esc(o.means)}</p>
      <div class="scroll"><table class="lsrule dcstat"><tr class="h"><th>판정</th><th>뜻</th></tr>${st}</table></div>
      <p class="lsrules-say"><b>찾는 법</b>: ${esc(o.how)}</p>
      <p class="lsrules-say"><b>해당 여부</b>: ${esc(o.when)}</p>
      <div class="dcstds">${std}</div>
      <p class="lsrules-say"><b>읽는 것</b>: ${esc(o.read)} ${esc(o.listed)}</p>
      <p class="lsrules-say">기준서 문단은 ${esc(o.src)}으로 ${esc(o.checked)}에 대조했습니다 (기준서 글은 옮기지 않고 짧게 줄여 적음). ${esc(o.tested)}</p>
      <details><summary>이 화면이 보지 않는 것 ${o.skip.length}가지</summary><ul>${o.skip.map((x) => `<li>${esc(x)}</li>`).join('')}</ul></details>`;
  }
  $('#dcRules > summary').addEventListener('click', () => { dc.rulesTouched = true; });
  const pre = ((window.CBR_CONFIG || {}).toolRules || {}).disclose;   // 웹: 빌드 때 넣어 둔 표를 먼저 그린다
  if (pre) rulesDraw(pre);
  api('/api/disclose/rules').then(rulesDraw).catch(() => {
    if (!pre) $('#dcRulesBody').innerHTML = '<p class="lsrules-say">기준표를 불러오지 못했습니다. 화면을 새로 고쳐 주세요.</p>';
  });

  /* ---------------------------------------------------------------- 넣기 */
  box.querySelector('.dcmode').addEventListener('click', (e) => {
    const b = e.target.closest('.chip');
    if (!b || dc.running) return;
    dc.mode = b.dataset.m;
    box.querySelectorAll('.dcmode .chip').forEach((x) => x.classList.toggle('on', x === b));
    $('#dcDart').classList.toggle('hidden', dc.mode !== 'dart');
    $('#dcFile').classList.toggle('hidden', dc.mode !== 'file');
    $('#dcNoteDart').classList.toggle('hidden', dc.mode !== 'dart');
    $('#dcNoteFile').classList.toggle('hidden', dc.mode !== 'file');
  });
  const readB64 = (f) => new Promise((ok, no) => {
    const r = new FileReader();
    r.onload = () => ok(String(r.result).replace(/^data:[^,]*,/, ''));
    r.onerror = () => no(new Error(`${f.name}: 파일을 읽지 못했습니다.`));
    r.readAsDataURL(f);
  });
  $('#dcFiles').addEventListener('change', (e) => {
    dc.files = Array.from(e.target.files || []).slice(0, 2);
    const say = $('#dcFilesName');
    if (!say.dataset.base) say.dataset.base = say.textContent;
    say.textContent = dc.files.length ? dc.files.map((f) => `${f.name} · ${fmt(f.size / 1024)}KB`).join(' / ') + (e.target.files.length > 2 ? ' (앞의 두 파일만 읽음)' : '') : say.dataset.base;
    say.classList.toggle('picked', !!dc.files.length);
  });
  $('#dcName').addEventListener('keydown', (e) => { if (e.key === 'Enter') run(); });
  $('#dcStart').addEventListener('click', run);
  $('#dcXlsx').addEventListener('click', xlsx);

  function tick(t0, say) {
    clearInterval(dc.timer);
    const f = () => { $('#dcProg').textContent = `${say} ${Math.round((Date.now() - t0) / 1000)}초`; };
    f();
    dc.timer = setInterval(f, 1000);
  }
  async function run() {
    if (dc.running) return;
    let body, path;
    try {
      if (dc.mode === 'dart') {
        const name = $('#dcName').value.trim();
        if (!name) { toast('회사 이름이나 종목코드를 넣어 주세요.', true); return; }
        dc.running = true; $('#dcStart').disabled = true;
        tick(Date.now(), '회사를 찾는 중…');
        const c = await bkFind(name);
        const lv = $('#dcListedD').value;
        body = { corp_code: c.corp_code, name: c.corp_name, year: $('#dcYear').value, listed: lv === 'auto' ? !!c.stock_code : lv };
        path = '/api/disclose/dart';
        tick(Date.now(), `${c.corp_name}: DART에서 감사보고서를 받아 점검하는 중… (10~40초)`);
      } else {
        if (!dc.files.length) { toast('감사보고서 파일을 넣어 주세요.', true); return; }
        dc.running = true; $('#dcStart').disabled = true;
        tick(Date.now(), '파일을 읽는 중…');
        body = { corp: $('#dcCorp').value.trim(), listed: $('#dcListedF').value, files: [] };
        for (const f of dc.files) body.files.push({ name: f.name, b64: await readB64(f) });
        path = '/api/disclose/file';
        tick(Date.now(), '점검하는 중… (보고서가 크면 30초까지)');
      }
      const r = await post(path, body);
      dc.res = r; dc.g = 0; dc.st = 'open'; dc.open = new Set(); dc.marks = {};
      clearInterval(dc.timer);
      const m = r.groups.reduce((s, g) => s + g.count.miss, 0);
      $('#dcProg').textContent = `${r.made} · 못 찾음 ${fmt(m)}개`;
      if (!dc.rulesTouched) $('#dcRules').open = false;
      $('#dcXlsx').disabled = false;
      draw();
    } catch (e) {
      clearInterval(dc.timer);
      $('#dcProg').textContent = '';
      toast(e.message, true, 9000);
    } finally {
      dc.running = false; $('#dcStart').disabled = false;
    }
  }
  async function xlsx() {
    if (!dc.res) return;
    const b = $('#dcXlsx');
    b.disabled = true;
    try {
      const r = await post('/api/disclose/xlsx', { id: dc.res.id, marks: dc.marks });
      await saveFile(r, '공시점검표.xlsx');
    } catch (e) { toast(e.message, true, 9000); } finally { b.disabled = false; }
  }

  /* ---------------------------------------------------------------- 결과 */
  const listedSay = (v) => (v === true ? '상장' : v === false ? '비상장' : '상장 여부 모름');
  function draw() {
    const R = dc.res, g = grp();
    if (!R || !g) return;
    const el = $('#dcResult');
    el.classList.remove('hidden');
    const tabs = R.groups.length > 1
      ? `<div class="chips dcgrp">${R.groups.map((x, i) => `<button class="chip${i === dc.g ? ' on' : ''}" data-g="${i}">${esc(x.doc.label)}</button>`).join('')}</div>` : '';
    const d = g.doc;
    const src = d.url ? `<a class="link" target="_blank" rel="noopener" href="${esc(d.url)}">${esc(d.src)} ↗</a>` : esc(d.src);
    const say = g.say.length ? `<div class="alert warn"><ul>${g.say.map((s) => `<li>${esc(s)}</li>`).join('')}</ul></div>` : '';
    const both = R.both && g.kind === '별도' ? '<div class="note">연결재무제표를 같이 냈으므로 주당이익(1033.4)·영업부문(1108.4)·타 기업 지분 공시(1112.6(2))는 이 별도재무제표에 요구하지 않습니다.</div>' : '';
    el.innerHTML = `<div class="cardhead"><span class="kicker">결과</span> ${esc(R.corp || '')}${R.year ? ` ${R.year}년` : ''} 공시 점검표
        <span class="muted" id="dcHeadSay"></span></div>
      ${tabs}<div class="ftdocs"><div><b>${esc(d.label)}</b> ${src}<small>${esc(d.name)}${d.fy ? ` · 사업연도 끝 ${esc(d.fy)}` : ''} · 주석 ${fmt(g.notes)}개 · ${listedSay(R.listed)}</small></div></div>
      <div class="dcsum">${ORDER.map((k) => `<button class="dcsumk${dc.st === k ? ' on' : ''}" data-st="${k}"><span class="bkpill ${TONE[k]}">${esc(ST[k])}</span><b>${fmt(g.count[k] || 0)}</b></button>`).join('')}</div>
      ${say}${both}
      <div class="ftbar"><div class="chips dcfil">
        ${[['open', '확인할 것 (못 찾음·해당할 때만·모름)'], ['all', '전체'], ...ORDER.map((k) => [k, ST[k]]), ['undone', '확인 안 한 것']]
    .map(([k, nm]) => `<button class="chip${dc.st === k ? ' on' : ''}" data-st="${k}">${esc(nm)}</button>`).join('')}</div></div>
      <div id="dcList"></div>`;
    headSay();
    list();
  }
  function headSay() {
    const g = grp(), el = $('#dcHeadSay');
    if (!g || !el) return;
    const n = g.items.filter((x) => { const m = dc.marks[mk(x.id)] || {}; return m.ok || m.na; }).length;
    el.textContent = `${dc.res.made} · 확인함·해당 없음 ${fmt(n)} / ${fmt(g.items.length)}`;
  }
  function shown(x) {
    const m = dc.marks[mk(x.id)] || {};
    if (dc.st === 'all') return true;
    if (dc.st === 'open') return ['miss', 'cond', 'unk'].includes(x.st);
    if (dc.st === 'undone') return !m.ok && !m.na && x.st !== 'na';
    return x.st === dc.st;
  }
  function list() {
    const g = grp();
    const rows = g.items.filter(shown);
    if (!rows.length) { $('#dcList').innerHTML = '<p class="muted">이 묶음에 해당하는 항목이 없습니다.</p>'; return; }
    let html = '', last = '';
    for (const x of rows) {
      if (x.std !== last) {
        last = x.std;
        html += `<tr class="dcstdrow"><td colspan="5"><b>${esc(x.std)}</b> ${esc(x.sname || '')}</td></tr>`;
      }
      html += rowHtml(x);
    }
    $('#dcList').innerHTML = `<div class="scroll"><table class="bktable dctable"><tr><th class="l">판정</th><th class="l">문단 · 점검할 공시</th><th class="l">찾은 곳 · 까닭</th><th>확인함</th><th>해당 없음</th></tr>${html}</table></div>`;
  }
  function rowHtml(x) {
    const m = dc.marks[mk(x.id)] || {};
    const open = dc.open.has(x.id);
    const place = x.st === 'ok' ? `<b>${esc(x.where)}</b>` : esc(x.why);
    return `<tr class="bkrow dcrow${open ? ' on' : ''}${m.ok || m.na ? ' done' : ''}" data-id="${esc(x.id)}">
      <td class="l"><span class="bkpill ${TONE[x.st] || ''}">${esc(ST[x.st])}</span></td>
      <td class="l dcwhat"><b>${esc(x.std)}.${esc(x.para)}</b> ${esc(x.say)}${x.cond ? `<small>해당할 때만: ${esc(x.cond)}</small>` : ''}</td>
      <td class="l dcwhere">${place}${x.st === 'ok' && x.snip ? `<small>${esc(cutSnip(x.snip))}</small>` : ''}</td>
      <td><label class="ftok"><input type="checkbox" data-ok="${esc(x.id)}"${m.ok ? ' checked' : ''}> 확인함</label></td>
      <td><label class="ftok"><input type="checkbox" data-na="${esc(x.id)}"${m.na ? ' checked' : ''}> 해당 없음</label></td></tr>
      ${open ? detail(x) : ''}`;
  }
  function cutSnip(sn) {
    const t = sn.text.replace(/\s+/g, ' ').trim();
    return t.length > 90 ? t.slice(0, 89) + '…' : t;
  }
  function snipHtml(sn) {
    if (!sn) return '';
    const t = sn.text;
    let out = '', at = 0;
    for (const [a, b] of sn.hl || []) {
      if (a < at) continue;
      out += esc(t.slice(at, a)) + '<mark>' + esc(t.slice(a, b)) + '</mark>';
      at = b;
    }
    out += esc(t.slice(at));
    return `<div class="dcsnip">${sn.pre ? '… ' : ''}${out}${sn.post ? ' …' : ''}</div>`;
  }
  function detail(x) {
    const m = dc.marks[mk(x.id)] || {};
    const app = x.app && x.st !== 'na' ? `<div class="muted">해당 근거: ${esc(x.app)}</div>` : '';
    const body = x.st === 'ok'
      ? `<div class="ftwhy">찾은 곳: ${esc(x.where)}</div>${snipHtml(x.snip)}`
      : `<div class="ftwhy">${esc(x.why)}</div>`;
    return `<tr class="bkdetail"><td colspan="5"><div class="ftdet">
      ${body}${app}
      <label class="ftmemo">메모 (조서 엑셀에 들어감)<input data-memo="${esc(x.id)}" value="${esc(m.memo || '')}" placeholder="확인한 주석 번호 · 회사 답변" autocomplete="off"></label>
    </div></td></tr>`;
  }

  $('#dcResult').addEventListener('click', (e) => {
    const gb = e.target.closest('.dcgrp .chip');
    if (gb) { dc.g = +gb.dataset.g; dc.open = new Set(); draw(); return; }
    const fb = e.target.closest('.dcfil .chip, .dcsumk');
    if (fb) {
      dc.st = fb.dataset.st;
      $('#dcResult').querySelectorAll('.dcfil .chip').forEach((x) => x.classList.toggle('on', x.dataset.st === dc.st));
      $('#dcResult').querySelectorAll('.dcsumk').forEach((x) => x.classList.toggle('on', x.dataset.st === dc.st));
      list(); return;
    }
    if (e.target.closest('label.ftok, .ftmemo, a')) return;
    const tr = e.target.closest('tr.dcrow');
    if (!tr) return;
    const id = tr.dataset.id;
    if (dc.open.has(id)) dc.open.delete(id); else dc.open.add(id);
    const nx = tr.nextElementSibling;
    if (nx && nx.classList.contains('bkdetail')) nx.remove();
    tr.classList.toggle('on', dc.open.has(id));
    if (dc.open.has(id)) tr.insertAdjacentHTML('afterend', detail(grp().items.find((x) => x.id === id)));
  });
  $('#dcResult').addEventListener('change', (e) => {
    const id = e.target.dataset.ok || e.target.dataset.na;
    if (id == null) return;
    const m = dc.marks[mk(id)] || (dc.marks[mk(id)] = {});
    if (e.target.dataset.ok != null) m.ok = e.target.checked; else m.na = e.target.checked;
    const tr = e.target.closest('tr');
    if (tr) tr.classList.toggle('done', !!(m.ok || m.na));
    headSay();
  });
  $('#dcResult').addEventListener('input', (e) => {
    const id = e.target.dataset.memo;
    if (id == null) return;
    (dc.marks[mk(id)] || (dc.marks[mk(id)] = {})).memo = e.target.value;
  });
})();
