"""계산 과정 엑셀 — 대시보드 엔진(Temp_v530 방식 TF 이항 격자)과 같은 계산을 엑셀 수식 격자로 다시 푼다.

시트 (Temp 시트와 대응)
  요약      엑셀 수식으로 계산한 값 · 대시보드 값 · 차이 (일치 여부)
  입력      주가·변동성·연간 step·u·d·권면·전환가·리픽싱 하한/상한·만기 원금·만기 지급액 (이름 정의: 주가, 상승, 하락 …)
  단계      단계(i)별 Rf·Rd 격자용 선도금리, 상승확률 p, 할인계수, 쿠폰, Put·Call 행사가, 전환 가능 여부, 리픽싱 조정일,
            (Temp 방식) 현물 할인계수·현금흐름 현가 누적·Put 금액 → 일반사채(P24)·Put(O29)
  S         주가 격자  S(i,j) = 주가 × 상승^(2j − i)
  X         노드별 전환가격 (리픽싱, Temp X 시트) — 리픽싱이 없으면 생략
  전환가치  전환가치 = 권면 ÷ 전환가격 × 주가 (Temp Cr × S)
  CB_전환 · VB_전환 · VE_전환   Put + 전환 (Temp CB·VB·VE 시트: 전체·채권 부분·주식 부분, 최종전환 단계·만기 열 규칙 포함)
  CB_Call · VB_Call · VE_Call   Put + 전환 + Call (Temp 간접법: Call = 한도 × (Call 있는 값 − 없는 값))
  (Temp 방식이 아닌 격자에서는 일반사채·Put도 격자 시트로 만든다)
격자 칸: 3행 = 단계 i, B열 = j(상승 횟수). 노드 (i, j)는 (4+j)행 (3+i)열. j ≤ i인 칸만 쓴다.

수식 칸이 수십만 개라 openpyxl 대신 엑셀 파일(OOXML)을 직접 쓴다 (웹 버전에서도 빠르게)."""
import datetime as dt
import io
import math
import numbers
import zipfile

import engine

MAX_N = 320

S_TEXT, S_BOLD, S_HEAD, S_MONEY, S_PCT6, S_DEC7, S_WON, S_PCT4, S_DEC9, S_PCT2, S_NOTE, S_TITLE, S_DIFF, S_DEC4, S_INT, S_MIL = range(16)
_NUMFMTS = {164: "#,##0.00", 165: "0.000000%", 166: "0.0000000", 167: "0.0000%", 168: "0.000000000", 169: "#,##0.000000", 170: "0.0000", 171: "#,##0.0,,"}
_XFS = [
    (0, 0, 0, False), (0, 1, 0, False), (0, 1, 2, True), (164, 0, 0, False), (165, 0, 0, False), (166, 0, 0, False),
    (3, 0, 0, False), (167, 0, 0, False), (168, 0, 0, False), (10, 0, 0, False), (0, 2, 0, False), (0, 3, 0, False),
    (169, 0, 0, False), (170, 0, 0, False), (1, 0, 0, False), (171, 0, 0, False)]


def _letters(c):
    s = ""
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def _esc(t):
    return str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


class _Sheet:
    def __init__(self, name):
        self.name, self.cells, self.widths, self.freeze = name, {}, {}, None

    def set(self, r, c, v, s=S_TEXT, cache=None):
        """cache: 수식 칸에 미리 넣어 둘 글자 (엑셀이 계산하기 전 — 보호된 보기 — 에 보이는 값)."""
        if v is not None:
            self.cells[(r, c)] = (v, s, cache)

    def xml(self, first):
        out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
        sel = ' tabSelected="1"' if first else ""
        view = f'<sheetView workbookViewId="0"{sel}>'
        if self.freeze:
            r, c = self.freeze
            view += (f'<pane xSplit="{c - 1}" ySplit="{r - 1}" topLeftCell="{_letters(c)}{r}" activePane="bottomRight" state="frozen"/>'
                     f'<selection pane="bottomRight" activeCell="{_letters(c)}{r}" sqref="{_letters(c)}{r}"/>')
        out.append(f"<sheetViews>{view}</sheetView></sheetViews><sheetFormatPr defaultRowHeight=\"16.5\"/>")
        if self.widths:
            out.append("<cols>" + "".join(f'<col min="{c}" max="{c}" width="{w}" customWidth="1"/>'
                                          for c, w in sorted(self.widths.items())) + "</cols>")
        out.append("<sheetData>")
        rows = {}
        for (r, c), v in self.cells.items():
            rows.setdefault(r, []).append((c, v))
        for r in sorted(rows):
            cs = []
            for c, (v, s, cache) in sorted(rows[r], key=lambda t: t[0]):
                ref = f"{_letters(c)}{r}"
                st = f' s="{s}"' if s else ""
                if isinstance(v, str) and v.startswith("=") and cache is not None:
                    cs.append(f'<c r="{ref}"{st} t="str"><f>{_esc(v[1:])}</f><v>{_esc(cache)}</v></c>')
                elif isinstance(v, str) and v.startswith("="):
                    cs.append(f'<c r="{ref}"{st}><f>{_esc(v[1:])}</f></c>')
                elif isinstance(v, bool):
                    cs.append(f'<c r="{ref}"{st} t="b"><v>{int(v)}</v></c>')
                elif isinstance(v, numbers.Integral):
                    cs.append(f'<c r="{ref}"{st}><v>{int(v)}</v></c>')
                elif isinstance(v, numbers.Real) and math.isfinite(v):
                    cs.append(f'<c r="{ref}"{st}><v>{float(v)!r}</v></c>')
                elif isinstance(v, numbers.Real):
                    cs.append(f'<c r="{ref}" t="inlineStr"><is><t>—</t></is></c>')
                else:
                    cs.append(f'<c r="{ref}"{st} t="inlineStr"><is><t xml:space="preserve">{_esc(v)}</t></is></c>')
            out.append(f'<row r="{r}">' + "".join(cs) + "</row>")
        out.append("</sheetData></worksheet>")
        return "".join(out)


class _Book:
    def __init__(self):
        self.sheets, self.names = [], []

    def sheet(self, name):
        s = _Sheet(name)
        self.sheets.append(s)
        return s

    def name(self, nm, sheet, cell):
        col = "".join(ch for ch in cell if ch.isalpha())
        self.names.append((nm, f"{_q(sheet)}!${col}${cell[len(col):]}"))

    def save(self):
        n = len(self.sheets)
        ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
              '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
              '<Default Extension="xml" ContentType="application/xml"/>'
              '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
              '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
              + "".join(f'<Override PartName="/xl/worksheets/sheet{k + 1}.xml" '
                        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for k in range(n))
              + "</Types>")
        rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
                'Target="xl/workbook.xml"/></Relationships>')
        wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
              '<bookViews><workbookView activeTab="0"/></bookViews><sheets>'
              + "".join(f'<sheet name="{_esc(s.name)}" sheetId="{k + 1}" r:id="rId{k + 1}"/>' for k, s in enumerate(self.sheets))
              + "</sheets>"
              + ("<definedNames>" + "".join(f'<definedName name="{_esc(a)}">{_esc(b)}</definedName>' for a, b in self.names)
                 + "</definedNames>" if self.names else "")
              + '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
        wrels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 + "".join(f'<Relationship Id="rId{k + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                           f'Target="worksheets/sheet{k + 1}.xml"/>' for k in range(n))
                 + f'<Relationship Id="rId{n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
                 'Target="styles.xml"/></Relationships>')
        font = '<name val="맑은 고딕"/><family val="3"/><charset val="129"/>'
        styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                  f'<numFmts count="{len(_NUMFMTS)}">'
                  + "".join(f'<numFmt numFmtId="{k}" formatCode="{_esc(v)}"/>' for k, v in _NUMFMTS.items()) + "</numFmts>"
                  f'<fonts count="4"><font><sz val="10"/>{font}</font><font><b/><sz val="10"/>{font}</font>'
                  f'<font><sz val="9"/><color rgb="FF666666"/>{font}</font><font><b/><sz val="13"/>{font}</font></fonts>'
                  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
                  '<fill><patternFill patternType="solid"><fgColor rgb="FFDCE6F1"/><bgColor indexed="64"/></patternFill></fill></fills>'
                  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
                  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                  f'<cellXfs count="{len(_XFS)}">'
                  + "".join(f'<xf numFmtId="{nf}" fontId="{fo}" fillId="{fi}" borderId="0" xfId="0"'
                            + (' applyNumberFormat="1"' if nf else "") + (' applyFont="1"' if fo else "") + (' applyFill="1"' if fi else "")
                            + (' applyAlignment="1"><alignment horizontal="center"/></xf>' if ce else "/>") for nf, fo, fi, ce in _XFS)
                  + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=5) as z:
            z.writestr("[Content_Types].xml", ct)
            z.writestr("_rels/.rels", rels)
            z.writestr("xl/workbook.xml", wb)
            z.writestr("xl/_rels/workbook.xml.rels", wrels)
            z.writestr("xl/styles.xml", styles)
            for k, s in enumerate(self.sheets):
                z.writestr(f"xl/worksheets/sheet{k + 1}.xml", s.xml(k == 0))
        return buf.getvalue()


def _q(sheet):
    return "'" + sheet.replace("'", "''") + "'"


def _col(i):
    return _letters(3 + i)


def _row(j):
    return 4 + j


def _grid(book, title, N, desc, mil=False):
    ws = book.sheet(title)
    ws.set(1, 1, desc, S_BOLD)
    ws.set(2, 1, "노드 (i, j): 3행 = 단계 i, B열 = j(상승 횟수). 값은 수식 (열면 엑셀이 계산). 맨 왼쪽 위 C4가 평가기준일 노드"
              + (" · 표시 단위: 백만 원 (셀 값은 원 — 칸을 누르면 원 단위 수식)" if mil else ""), S_NOTE)
    ws.set(3, 2, "j \\ i", S_HEAD)
    for i in range(N + 1):
        ws.set(3, 3 + i, i, S_HEAD)
        ws.widths[3 + i] = 13
    for j in range(N + 1):
        ws.set(_row(j), 2, j, S_HEAD)
    ws.widths[1], ws.widths[2] = 2, 7
    ws.freeze = (4, 3)
    return ws


def calc_xlsx(st, params, out):
    """st: 화면 상태(회사·회차·평가기준일 표시용), params: api.engine_params(st), out: engine.value(params) (대조용)."""
    p, has_put, has_call, h, mode = engine.prepare(params)
    tc, tk = {}, {}
    _, _, ctx = engine.lattice(p, has_put, False, False)
    engine.lattice(p, has_put, True, False, trace=tc)
    if has_call and not ctx["call_px"]:
        has_call = False
    call_xl = has_call and mode == "temp"
    if call_xl:
        engine.lattice(p, has_put, True, True, trace=tk)
    N = tc["N"]
    temp = bool(tc.get("temp_grid"))
    s_fc = tc.get("s_fc") if temp and tc.get("s_fc") is not None and 0 < tc["s_fc"] < N else None
    senior = tc.get("senior", True)
    m = st.get("meta") or {}
    res = out["result"]
    book = _Book()
    ws = book.sheet("요약")

    wi = book.sheet("입력")
    wi.set(1, 1, "입력 — 대시보드가 계산에 쓴 값 (설명은 회색). 수식 칸은 이 값들로 계산된다", S_BOLD)
    rows = [
        ("평가기준일", p["val_date"], None, "", S_TEXT),
        ("만기일", p["maturity"], None, "", S_TEXT),
        ("발행일", p["issue_date"], None, "", S_TEXT),
        ("권면(잔여총액)", tc["F"], "권면", "평가 대상 사채 금액", S_WON),
        ("주가", tc["S0"], "주가", "평가기준일 주가 (병합·분할 반영 후)", S_MONEY),
        ("변동성 σ", tc["sigma"], "변동성", "연율", S_PCT4),
        ("연간 step", tc["spy"], "연간step", "Temp Input 연간 step", S_INT),
        ("Δt (년)", "=1/연간step", "단위기간", "Temp: 1 ÷ 연간 step", S_DEC9),
        ("상승계수 u", "=ROUND(EXP(ROUND(변동성*SQRT(단위기간),9)),9)", "상승", "Temp Input K14·K16: 9자리 반올림", S_DEC9),
        ("하락계수 d", "=1/상승", "하락", "d = 1 ÷ u", S_DEC9),
        ("단계 수 N", N, "단계수", "ROUND(잔존기간 × 연간 step)", S_INT),
        ("현 전환가격", tc["x0"], "전환가", "평가기준일 현재 전환가격", S_MONEY),
        ("리픽싱 하한", tc.get("refix_floor") or 0, "하한", "리픽싱 없으면 0", S_MONEY),
        ("리픽싱 상한(상향 한도)", tc.get("refix_cap") or tc["x0"], "상한", "'상하' 조정일 때 상한, '하'이면 현 전환가", S_MONEY),
        ("만기 원금 상환액", tc.get("thr", tc["Rm"]), "만기기준",
         f"권면 × 만기상환율({tc['redem_ratio']:.6%}) — Temp C14 (마지막 쿠폰 없음). 만기에 전환가치가 이보다 크면 전환", S_MONEY),
        ("만기 지급액(전환 안 할 때)", tc["Rm"], "만기상환금액",
         "전환 기간이 만기까지면 원금 + 마지막 쿠폰, 만기 전에 끝나면 원금만 (Temp VB 만기 열)", S_MONEY),
        ("Call 한도", h if has_call else 0, "Call한도", "Call 가치 = 한도 × (Call 있는 값 − 없는 값)", S_PCT2),
        ("배당 조정(단계당)", tc.get("qs") or 0, "배당조정", "Temp Input AL: (1+배당수익률)^(1/연간step) − 1 — 보통 0", S_DEC9),
    ]
    for c, t in ((2, "항목"), (3, "값"), (4, "설명")):
        wi.set(3, c, t, S_HEAD)
    for k, (lab, v, nm, note, fmt) in enumerate(rows):
        r = 4 + k
        wi.set(r, 2, lab)
        wi.set(r, 3, v, fmt)
        wi.set(r, 4, note, S_NOTE)
        if nm:
            book.name(nm, "입력", f"C{r}")
    r = 4 + len(rows) + 1
    wi.set(r, 2, "리픽싱", S_BOLD)
    if tc.get("refix"):
        wi.set(r, 3, ("하향(하)" if tc["refix_down"] else "상하향(상하)")
               + f" · 첫 조정일 {tc['refix_first']} · {tc['refix_s0']}단계부터 · 조정 단계는 '단계' 시트 15행")
    else:
        wi.set(r, 3, "없음 — 전환가격은 모든 노드에서 현 전환가격")
    wi.set(r + 1, 2, "금리")
    wi.set(r + 1, 3, "Temp 방식: Rf·Rd 곡선(3개월 이표 par YTM)을 분기 부트스트랩 → 단계별 연복리 현물금리(선형 보간) → "
                     "격자는 한 단계 늦은 연속 선도금리(Temp AX·BG열, 0·1단계는 1→2 구간), 일반사채·Put 현가는 현물 할인계수(Temp AF열) — "
                     "'단계' 시트 5·6·17행 (값)" if temp else
           "Rf·Rd 곡선(입력한 만기별 금리)을 영 곡선으로 바꾼 뒤 단계 구간 선도금리로 쓴다 — '단계' 시트 5·6행 (값)")
    wi.set(r + 2, 2, "Call 방식")
    wi.set(r + 2, 3, {"temp": "Temp 간접법", "option": "옵션 방식(Rf)", "option_rd": "옵션 방식(Rd)",
                      "embedded": "내재 방식(보유가치가 Call가를 넘을 때만 Call)",
                      "embedded_escape": "내재 방식(Call 때 전환으로 피함)"}.get(mode, mode)
           + ("" if not has_call else " · 선순위" if senior else " · 후순위")
           + ("" if call_xl or not has_call else " — 이 방식은 수식 격자를 만들지 않고 대시보드 값을 그대로 보여 줍니다"))
    if temp:
        wi.set(r + 3, 2, "최종전환 단계")
        wi.set(r + 3, 3, (f"{s_fc}단계 — 이 단계는 Put·Call을 보지 않고 전환 vs 채권 보유만 비교 (Temp VB·VE 최종전환일 열)"
                          if s_fc else "없음(만기까지 전환 가능하거나 전환 기간이 이미 끝남)"))
        wi.set(r + 4, 2, "이자 단계")
        wi.set(r + 4, 3, "Temp Input AB·AC열: Mod = ROUNDDOWN(MOD(단계 + 경과단계, 연간step/연간이자지급횟수), 0)이 0인 단계와 만기 "
                         f"(경과단계 {tc.get('K23', 0)} = ROUND(YEARFRAC(평가기준일, 발행일) × 연간step))")
    wi.widths.update({1: 2, 2: 24, 3: 22, 4: 60})

    big = N > MAX_N
    wd = book.sheet("단계")
    wd.set(1, 1, "단계별 값 — 열 = 단계 i. 4·7~9·18행은 수식, 5·6행(금리)과 10~17·19행은 대시보드가 계산한 값", S_BOLD)
    labels = {3: "단계 i", 4: "시점(년) = i·Δt", 5: "Rf 구간 선도금리 (격자용)", 6: "Rd 구간 선도금리 (격자용)",
              7: "상승확률 p = (e^(Rf·Δt − 배당조정) − d) ÷ (u − d)", 8: "Rf 할인계수 e^(−Rf·Δt)", 9: "Rd 할인계수 e^(−Rd·Δt)",
              10: "쿠폰 (그 단계에 받는 이자, 백만 원)", 11: "Put 행사가 (상환금액 + 쿠폰, 백만 원)", 12: "Call 행사가 (백만 원)" + (" — Temp: 이자 없음" if temp else ""),
              13: "전환 가능 (Put·전환 격자)", 14: "전환 가능 (Call 격자: 선순위 Call이면 Call 말일까지 0)", 15: "리픽싱 조정 단계"}
    if temp:
        labels.update({16: "만기 원금 (일반사채 현금흐름, 백만 원)", 17: "현물 할인계수 (일반사채·Put 현가용, Temp AF)",
                       18: "현금흐름 현가 누적 = 앞 칸 + (쿠폰 + 원금) × 할인계수 (1단계부터, 백만 원)", 19: "Put 금액 (쿠폰 제외, Temp AH, 백만 원)"})
    for r_, lab in labels.items():
        wd.set(r_, 2, lab, S_BOLD)
    wd.widths.update({1: 2, 2: 46})
    wd.freeze = (4, 3)
    for i in range(N + 1):
        col, cl = 3 + i, _col(i)
        wd.widths[col] = 12
        wd.set(3, col, i, S_HEAD)
        wd.set(4, col, f"={cl}3*단위기간", S_DEC4)
        if i < N:
            wd.set(5, col, tc["rf"][i], S_PCT6)
            wd.set(6, col, tc["rd"][i], S_PCT6)
            wd.set(7, col, f"=(EXP({cl}5*단위기간-배당조정)-하락)/(상승-하락)", S_DEC7)
            wd.set(8, col, f"=EXP(-{cl}5*단위기간)", S_DEC7)
            wd.set(9, col, f"=EXP(-{cl}6*단위기간)", S_DEC7)
        if tc["coupon"][i]:
            wd.set(10, col, tc["coupon"][i], S_MIL)
        if i in tc["put_px"]:
            wd.set(11, col, tc["put_px"][i], S_MIL)
        if call_xl and i in tk["call_px"]:
            wd.set(12, col, tk["call_px"][i], S_MIL)
        wd.set(13, col, 1 if tc["conv"][i] else 0, S_INT)
        if call_xl:
            wd.set(14, col, 1 if tk["conv"][i] else 0, S_INT)
        if tc.get("refix"):
            wd.set(15, col, 1 if (i >= tc["refix_s0"] and tc["refix_adj"][i]) else 0, S_INT)
        if temp:
            if i == N:
                wd.set(16, col, "=만기기준", S_MIL)
            wd.set(17, col, tc["DF"][i], S_DEC9)
            wd.set(18, col, 0 if i == 0 else f"={_col(i - 1)}18+(N({cl}10)+N({cl}16))*{cl}17", S_MIL)
            if i in tc["put_px"]:
                wd.set(19, col, tc["put_px"][i] - tc["coupon"][i], S_MIL)

    def st_(row, i):
        return f"{_q('단계')}!{_col(i)}${row}"

    if not big:
        wsS = _grid(book, "S", N, "주가 격자 S(i,j) = 주가 × 상승^(2j − i)")
        for i in range(N + 1):
            for j in range(i + 1):
                wsS.set(_row(j), 3 + i, f"=주가*상승^(2*$B{_row(j)}-{_col(i)}$3)", S_MONEY)
        has_x = bool(tc.get("refix"))
        if has_x:
            xs = _grid(book, "X", N, "노드별 전환가격 (리픽싱 · Temp X 시트) — 조정 단계: 주가를 하한·상한 안으로, "
                                     "그 밖: 두 부모의 경로 수 가중평균 (j·X위 + (i−j)·X아래) ÷ i")
            s0, adj, down = tc["refix_s0"], tc["refix_adj"], tc["refix_down"]
            for i in range(N + 1):
                for j in range(i + 1):
                    sref = f"{_q('S')}!{_col(i)}{_row(j)}"
                    if i == 0 or i < s0:
                        f = "=전환가"
                    elif adj[i]:
                        if down:
                            prev = f"{_col(i - 1)}{_row(j - 1) if j >= 1 else _row(0)}"
                            f = f"=MAX(IF({sref}<하한,하한,MIN({prev},{sref})),하한)"
                        else:
                            f = f"=IF({sref}>=상한,상한,IF({sref}<=하한,하한,{sref}))"
                    else:
                        up_ = f"$B{_row(j)}*{_col(i - 1)}{_row(j - 1)}" if j >= 1 else "0"
                        dn_ = f"({_col(i)}$3-$B{_row(j)})*{_col(i - 1)}{_row(j)}" if j <= i - 1 else "0"
                        core = f"({up_}+{dn_})/{_col(i)}$3"
                        f = f"=MAX({core},하한)" if down else f"={core}"
                    xs.set(_row(j), 3 + i, f, S_MONEY)
        wcv = _grid(book, "전환가치", N, "전환가치 = 권면 ÷ 전환가격 × 주가 (Temp Cr × S)", mil=True)
        for i in range(N + 1):
            for j in range(i + 1):
                sref = f"{_q('S')}!{_col(i)}{_row(j)}"
                xref = f"{_q('X')}!{_col(i)}{_row(j)}" if has_x else "전환가"
                wcv.set(_row(j), 3 + i, f"=권면/{xref}*{sref}", S_MIL)

        def debt_grid(title, desc, with_put):
            w = _grid(book, title, N, desc, mil=True)
            for i in range(N + 1):
                for j in range(i + 1):
                    if i == N:
                        f = "=만기상환금액"
                    else:
                        n1, r, r1 = _col(i + 1), _row(j), _row(j + 1)
                        hold = f"{st_(9, i)}*({st_(7, i)}*{n1}{r1}+(1-{st_(7, i)})*{n1}{r})+N({st_(10, i)})"
                        f = f"=MAX(N({st_(11, i)}),{hold})" if with_put else f"={hold}"
                    w.set(_row(j), 3 + i, f, S_MIL)
        if not temp:
            debt_grid("일반사채", "일반사채 = Rd 할인계수 × (p × 위 + (1 − p) × 아래) + 쿠폰 · 만기 = 만기상환금액", False)
            debt_grid("Put", "Put만 = MAX(Put 행사가, Rd 할인계수 × (p × 위 + (1 − p) × 아래) + 쿠폰)", True)

        def tf_grids(suffix, conv_row, call_row):
            cb = _grid(book, "CB_" + suffix, N, f"CB({suffix}) 전체가치 = "
                       + ("MIN(Call 행사가, " if call_row else "") + "MAX(전환가치, Put 행사가, 주식 부분 보유 + 채권 부분 보유)"
                       + (")" if call_row else "") + " — VB + VE와 같다", mil=True)
            vb = _grid(book, "VB_" + suffix, N, f"VB({suffix}) 채권 부분 — 전환이면 0, Put·Call이면 그 행사가, 아니면 Rd로 할인한 채권 부분 + 쿠폰", mil=True)
            ve = _grid(book, "VE_" + suffix, N, f"VE({suffix}) 주식 부분 — 전환이면 전환가치, Put·Call이면 0, 아니면 Rf로 할인한 주식 부분", mil=True)
            CB, VB, VE, CV = _q("CB_" + suffix), _q("VB_" + suffix), _q("VE_" + suffix), _q("전환가치")
            for i in range(N + 1):
                for j in range(i + 1):
                    r, cl = _row(j), _col(i)
                    cv, flag = f"{CV}!{cl}{r}", st_(conv_row, i)
                    if i == N:
                        win = f"AND({flag}=1,{cv}>만기기준)"
                        ve.set(r, 3 + i, f"=IF({win},{cv},0)", S_MIL)
                        vb.set(r, 3 + i, f"=IF({win},0,만기상환금액)", S_MIL)
                        cb.set(r, 3 + i, f"={VE}!{cl}{r}+{VB}!{cl}{r}", S_MIL)
                        continue
                    n1, r1, pu = _col(i + 1), _row(j + 1), st_(7, i)
                    ve_hold = f"{st_(8, i)}*({pu}*{VE}!{n1}{r1}+(1-{pu})*{VE}!{n1}{r})"
                    vb_hold = f"{st_(9, i)}*({pu}*{VB}!{n1}{r1}+(1-{pu})*{VB}!{n1}{r})+N({st_(10, i)})"
                    if i == s_fc:
                        win = f"IF({flag}=1,{cv},0)>{vb_hold}"
                        ve.set(r, 3 + i, f"=IF({win},{cv},0)", S_MIL)
                        vb.set(r, 3 + i, f"=IF({win},0,{vb_hold})", S_MIL)
                        cb.set(r, 3 + i, f"={VE}!{cl}{r}+{VB}!{cl}{r}", S_MIL)
                        continue
                    put_px, v = st_(11, i), f"{CB}!{cl}{r}"
                    core = f"MAX(IF({flag}=1,{cv},0),N({put_px}),{ve_hold}+({vb_hold}))"
                    conv_win = f"AND({flag}=1,{v}={cv},{cv}>0)"
                    put_win = f"AND({put_px}<>\"\",{v}={put_px})"
                    if call_row:
                        call_px = st_(call_row, i)
                        cap = f"IF({call_px}=\"\",9.99E+307,{call_px})"
                        if temp and not senior:
                            cb.set(r, 3 + i, f"=MAX(IF({flag}=1,{cv},0),N({put_px}),MIN({cap},{ve_hold}+({vb_hold})))", S_MIL)
                        else:
                            cb.set(r, 3 + i, f"=MIN({cap},{core})", S_MIL)
                        call_win = f"AND({call_px}<>\"\",{v}={call_px})"
                        vb.set(r, 3 + i, f"=IF({conv_win},0,IF({put_win},{put_px},IF({call_win},{call_px},{vb_hold})))", S_MIL)
                        ve.set(r, 3 + i, f"=IF({conv_win},{cv},IF(OR({put_win},{call_win}),0,{ve_hold}))", S_MIL)
                    else:
                        cb.set(r, 3 + i, f"={core}", S_MIL)
                        vb.set(r, 3 + i, f"=IF({conv_win},0,IF({put_win},{put_px},{vb_hold}))", S_MIL)
                        ve.set(r, 3 + i, f"=IF({conv_win},{cv},IF({put_win},0,{ve_hold}))", S_MIL)
        tf_grids("전환", 13, None)
        if call_xl:
            tf_grids("Call", 14, 12)

    ws.set(1, 1, "계산 과정 엑셀 — 대시보드와 같은 TF 이항 격자를 엑셀 수식으로 다시 계산", S_TITLE)
    ws.set(2, 1, f"{m.get('company') or ''} {m.get('kind') or 'CB'} {m.get('bd_tm') or ''}회 · 평가기준일 {p['val_date']} · "
                 f"격자 {N}단계 · 만든 날 {dt.date.today().isoformat()}", S_NOTE)
    for c, t in ((2, "구분"), (3, "엑셀 계산(수식)"), (4, "대시보드 값"), (5, "차이")):
        ws.set(4, c, t, S_HEAD)
    root = "C4"
    if big:
        xl = dict.fromkeys(("일반사채", "Put", "전환권", "Call", "파생상품 합계", "전체가치"))
    elif temp:
        D = _q("단계")
        if tc["put_px"]:
            s1 = _col(min(tc["put_px"]))
            put_f = f"=MAX({D}!{s1}17*{D}!{s1}19+{D}!{s1}18-C5,0)"
        else:
            put_f = 0
        xl = {"일반사채": f"={D}!{_col(N)}18",
              "Put": put_f,
              "전환권": f"={_q('CB_전환')}!{root}-C5-C6",
              "Call": f"=Call한도*({_q('CB_Call')}!{root}-{_q('CB_전환')}!{root})" if call_xl else (res.get("Call") or 0),
              "파생상품 합계": "=C6+C7+C8",
              "전체가치": "=C5+C9"}
    else:
        xl = {"일반사채": f"={_q('일반사채')}!{root}",
              "Put": f"={_q('Put')}!{root}-{_q('일반사채')}!{root}",
              "전환권": f"={_q('CB_전환')}!{root}-{_q('Put')}!{root}",
              "Call": f"=Call한도*({_q('CB_Call')}!{root}-{_q('CB_전환')}!{root})" if call_xl else (res.get("Call") or 0),
              "파생상품 합계": "=C6+C7+C8",
              "전체가치": "=C5+C9"}
    for k, key in enumerate(["일반사채", "Put", "전환권", "Call", "파생상품 합계", "전체가치"]):
        r = 5 + k
        ws.set(r, 2, key, S_BOLD if key in ("전체가치", "파생상품 합계") else S_TEXT)
        ws.set(r, 3, xl[key], S_MONEY)
        ws.set(r, 4, res.get(key), S_MONEY)
        if not big:
            ws.set(r, 5, f"=C{r}-D{r}", S_DIFF)
    ws.set(12, 2, "판정", S_BOLD)
    if big:
        ws.set(12, 3, f"격자가 {N}단계로 커서 수식 격자를 만들지 않았습니다 (최대 {MAX_N}단계). 연간 step을 줄여 다시 받으세요.")
    else:
        ws.set(12, 3, '=IF(MAX(ABS(E5),ABS(E6),ABS(E7),ABS(E8),ABS(E10))<1,"일치 — 대시보드 값과 엑셀 수식 계산이 같습니다",'
                      '"확인 필요 — 차이 열을 보세요")', S_BOLD,
               cache="아직 계산 전 — 위쪽 노란 줄의 '편집 사용'을 누르세요 (수동 계산 모드면 Ctrl+Alt+F9)")
    notes = [
        "읽는 법",
        "· 입력: 계산에 쓴 값. 이름(주가·상승·하락·권면·전환가·하한·상한·만기기준·만기상환금액·Call한도·배당조정)으로 수식에서 부른다.",
        "· 단계: 열 = 단계 i. 상승확률 p·할인계수·현가 누적은 수식, 금리·쿠폰·Put/Call 행사가·전환 가능 여부·리픽싱 조정일은 대시보드가 계산한 값.",
        "· S → X(리픽싱 전환가) → 전환가치 → CB·VB·VE 순서로 노드마다 수식. 뒤 단계(i+1)의 위(j+1)·아래(j)를 할인해 앞 단계를 구한다.",
        "· TF 분해: 주식 부분(VE)은 Rf로, 채권 부분(VB)은 Rd로 할인. 노드 값 = MIN(Call, MAX(전환가치, Put, 보유)) — 이긴 쪽으로 VE·VB를 나눈다 (전환 → Put → Call → 보유 순).",
        ("· 구성요소 (Temp Input P24·O29·R26): 일반사채 = '단계' 18행 마지막 칸(현금흐름 현가 합) · Put = MAX(첫 Put일 금액 × 할인계수 + 그때까지 현가 − 일반사채, 0) · "
         "전환권 = 'CB_전환' − 일반사채 − Put · Call = Call 한도 × ('CB_Call' − 'CB_전환')." if temp else
         "· 구성요소: 일반사채 = '일반사채' (0,0) · Put = 'Put' − 일반사채 · 전환권 = 'CB_전환' − 'Put' · Call = Call 한도 × ('CB_Call' − 'CB_전환')."),
        "· 노드 (i, j)는 격자 시트의 (4+j)행 (3+i)열 — 맨 왼쪽 위 C4가 평가기준일 값.",
        "· 파일을 열면 엑셀이 모든 수식을 계산한다 (격자가 크면 수십 초). 보호된 보기에서는 계산하지 않으니 '편집 사용'을 누르고, "
        "수동 계산 모드면 Ctrl+Alt+F9.",
    ]
    top = 14
    amt = ((st.get("fields") or {}).get("잔여총액") or {}).get("value")
    if m.get("issue_basis") and amt:
        ib = engine.implied_conv_at_issue(res, float(amt))
        ws.set(top, 2, "발행일 기준 — 화면에서 '발행일 기준'을 켜면 전환권을 발행금액에 맞춰 역산한다 (전체가치 = 발행금액). "
                       "화면에 보이는 값은 이 표의 대시보드 값", S_BOLD)
        a = top + 1
        for k, (lab, f, dv) in enumerate([("발행금액", float(amt), float(amt)),
                                          ("전환권(역산)", f"=C{a}-C5-C6-C8", ib["전환권"]),
                                          ("파생상품 합계", f"=C6+C{a + 1}+C8", ib["파생상품 합계"]),
                                          ("전체가치", f"=C{a}", ib["전체가치"])]):
            r = a + k
            ws.set(r, 2, lab)
            ws.set(r, 3, None if big and k else f, S_MONEY)
            ws.set(r, 4, dv, S_MONEY)
            if not big:
                ws.set(r, 5, f"=C{r}-D{r}", S_DIFF)
        top = a + 5
    for k, t in enumerate(notes):
        ws.set(top + k, 2, t, S_BOLD if k == 0 else S_NOTE)
    ws.widths.update({1: 2, 2: 16, 3: 22, 4: 22, 5: 16})
    return book.save()
