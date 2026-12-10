"""표본감사(MUS) 조서 엑셀 — 법인 MUS 엑셀(v6)의 MUS 시트와 같은 칸·같은 수식에 표본·요약·기록·제외 시트를 붙인 새 파일.

시트
  표지   맨 앞. 회사·보고기간말·조서번호(화면에서 넣은 값 — 비우면 빈칸), 계정과목·상태·만든 시각(다른 시트 칸을 끌어옴),
         서명 칸(작성·검토의 이름·일자·검토 범위 — 엑셀에서 적는다. 도구가 다시 만든 파일은 새 판이라 늘 비어 있다)
  MUS    엑셀 MUS 시트와 같은 칸 배치. 입력과 매크로가 쓰던 칸(B5:G5, C10·D10, E12, D13, C15, C17, C20·D20)은 값,
         K5·C11·D11·C12·D12·F12·E13·C16·C21·D21·G25:I35·C37:I37·C39·C40·C43은 엑셀과 같은 수식(같은 이름: Interval·조정베타 …).
         평가표 C26:D35는 표본 시트의 순위로 끌어오는 수식 — 확인금액을 어느 순서로 적어도 오류율 큰 순서로 RF 증분이 붙는다.
         C15 옆 D15·E15는 표본수 검산(n에서 조건 충족, n−1에서 미충족)
  표본   뽑힌 줄(모집단 열 그대로) + 원본 행 · 확인금액(적는 칸) · 비고 · 오류금액 · 오류율 · 구분 · 순위 · 상한액 기여(수식)
  요약   엑셀 수식 값 · 도구 값 · 차이 · 판정 (엑셀에서 확인금액을 고치면 '확인 필요'가 뜬다 → 도구에 다시 넣기)
  기록   상태·변수와 출처·모집단·표본·추출 기록·엑셀과 다르게 계산한 곳, 다시 읽기용 값
  제외   모집단에서 떼어 낸 음수·0원 줄 (있을 때만)
- 모집단 전체와 추출 수식은 넣지 않는다(파일이 커지고 명세 전체가 남는다).
- 인쇄: 시트마다 A4·폭 1쪽 맞춤(길이는 쪽수 제한 없음)·머리글(회사·보고기간말 / 시트 이름 / 조서번호)·바닥글(쪽 번호).
  표본·제외는 제목 줄을 쪽마다(모집단 열 너비는 칸 글자 길이로), 기록은 '다시 읽기용 값' 줄을 인쇄 영역에서 뺀다.
- 파일은 메모리에서 만들어 돌려주기만 한다.
"""
import datetime as dt
import io
import json
import re

import mus
import musio

FORM = musio.BOOK_FORM
FACE = "맑은 고딕"
PPS_NOTE = "금액비례(PPS) 추출: 1원마다 뽑힐 확률이 같아 금액이 큰 건일수록 뽑히기 쉽고, 간격 이상인 건은 반드시 뽑힙니다."
TOOL_NOTE = "대시보드 표본감사(MUS) 탭이 만든 조서입니다. 표본수(C15)·시드(C17)·표본 합계(C20·D20)는 값, 나머지는 엑셀과 같은 수식입니다."
CHUNK = 30000
SAMPLE_COLS = ("원본 행", "확인금액", "비고", "오류금액", "오류율(Tainting)", "구분", "순위", "상한액 기여")
SOURCES = ("직접 입력", "기본값 확인", "조서")
RULE_NAME = {"fixed": "고친 규칙(기본)", "excel": "엑셀 규칙(대조용)"}
_PLAIN = re.compile(r"^-?(?:[1-9]\d{0,2}(?:,\d{3})+|[1-9]\d*|0)(?:\.\d+)?$")


def _value(t):
    """모집단 칸 글자 → 엑셀에 적을 값. '1,234'·'15' 같은 수는 숫자로, 앞자리 0이 있는 코드·날짜·글자는 그대로."""
    if isinstance(t, str) and _PLAIN.match(t.strip()):
        v = float(t.replace(",", ""))
        return int(v) if v.is_integer() else v
    return t


def _wide(t):
    """보이는 글자 너비 — 한글·한자 같은 넓은 글자는 2칸으로 센다."""
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in str(t))


def _ident(d):
    """화면에서 넣은 표지 값(회사·보고기간말·조서번호) → 글자. 없는 칸은 빈칸 — 기본값으로 채우지 않는다."""
    d = d if isinstance(d, dict) else {}
    return {k: re.sub(r"\s+", " ", str(d.get(k) or "")).strip()[:100] for k, _, _ in musio.IDENT}


def _hf(s, n):
    """머리글 글자 — '&'는 엑셀 서식 부호라 '&&'로 적는다. 머리글은 서식 부호까지 255자가 한도라 칸마다 n자까지만."""
    return str(s or "")[:n].replace("&", "&&")


def _compute(st):
    inp = musio._inp(st)
    if st.get("resume"):
        o = mus.resume(musio.resume_rec(st["resume"]), inp, st.get("audits"), bool(st.get("completed")))
    else:
        seed = st.get("seed")
        if not isinstance(seed, int) or isinstance(seed, bool):
            raise ValueError("시드가 없습니다 — 화면에서 표본을 먼저 뽑아 주세요.")
        o = mus.plan(st.get("amounts") or [], inp, rule=st.get("rule") or "fixed", seed=seed,
                     audits=st.get("audits"), completed=bool(st.get("completed")))
    if not o.get("ok"):
        raise ValueError("계산이 멈춘 상태라 조서를 만들 수 없습니다 — " + (o.get("stop") or {}).get("msg", ""))
    return o, inp


def layout(n_rows, n_errors):
    """MUS 시트 평가표 줄 수와 그 아래 칸 위치. 오류가 10건을 넘으면 그만큼 늘리고 아래 칸을 내린다."""
    r_tab = max(mus.EXCEL_ROWS, n_errors)
    d = r_tab - mus.EXCEL_ROWS
    return {"rows": r_tab, "last": 25 + r_tab, "sum": 37 + d, "status": 38 + d, "concl": 39 + d, "concl_ko": 40 + d, "tm_text": 43 + d,
            "n": max(2, n_rows + 1)}


def xlsx(st):
    """POST /api/mus/xlsx → (파일 바이트, 파일 이름). 입력 확인이 없으면 만들지 않는다."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.worksheet.properties import PageSetupProperties

    st = st or {}
    if not st.get("confirmed"):
        raise ValueError("입력 확인을 먼저 해 주세요 — 금액 열·PM·변수를 확인해야 조서를 받을 수 있습니다.")
    o, inp = _compute(st)
    rule = o["rule"]
    header = [str(h) for h in (st.get("header") or [])]
    col = st.get("col") or {}
    j = col.get("j")
    if not isinstance(j, int) or not 0 <= j < len(header):
        raise ValueError("금액 열이 정해지지 않았습니다.")
    rows = {int(k): v for k, v in (st.get("rows") or {}).items()}
    rowno = {int(k): v for k, v in (st.get("rowno") or {}).items()}
    sel = o["sel"]
    if any(x["i"] not in rows or x["i"] not in rowno for x in sel):
        raise ValueError("표본 줄의 내용이 빠졌습니다 — 모집단(또는 조서)을 다시 넣어 주세요.")
    amt = {x["i"]: x["amount"] for x in sel}
    items, _ = mus._audits(st.get("audits"), amt)
    aud = {x["i"]: x["audit"] for x in items}
    ev = o["eval"]
    errs = sum(1 for r in ev["rows"] if r["err"] != 0)
    L = layout(len(sel), errs)
    N = L["n"]
    P = len(header)
    A_, R_, X_, E_, F_, K_, Z_, C_ = (musio.col_letter(c) for c in (j, P, P + 1, P + 3, P + 4, P + 5, P + 6, P + 7))
    log = list(st.get("log") or [])
    draw_no = 1 + sum(1 for e in log if isinstance(e, dict) and e.get("phase") == "확인 뒤")
    status = o["status"]
    now = dt.datetime.now()
    ident = _ident(st.get("ident"))

    wb = Workbook()
    f_norm, f_bold = Font(name=FACE, size=10), Font(name=FACE, size=10, bold=True)
    f_title, f_note = Font(name=FACE, size=12, bold=True), Font(name=FACE, size=9, color="737B8A")
    f_red = Font(name=FACE, size=10, bold=True, color="B83A3A")
    fill_in, fill_head = PatternFill("solid", fgColor="FFF7D6"), PatternFill("solid", fgColor="F2F2F2")
    wrap = Alignment(wrap_text=True, vertical="center")
    MONEY, PCT, PCT2, RF7, INT = '#,##0;-#,##0;"-"', "0.0000%", "0.0%", "0.0000000", "#,##0"
    MONEY0 = '#,##0;-#,##0;""'

    def fit(sh, lines):
        """모집단 열 너비 — 칸 글자 길이로 6~30. 제목은 12칸까지 그대로, 더 길면 두 줄로 접히니 절반만 센다(인쇄 배율이 너무 작아지지 않게)."""
        for c in range(P):
            hw = _wide(header[c])
            need = max([_wide(r[c]) for r in lines if c < len(r) and r[c] not in (None, "")] + [hw if hw <= 12 else (hw + 1) // 2, 4])
            sh.column_dimensions[musio.col_letter(c)].width = min(30, need + 2)

    def put(ws, ref, v, fmt=None, font=None, fill=None, text=False, al=None):
        c = ws[ref]
        c.value = v
        if text:
            c.data_type = "s"
        c.font = font or f_norm
        if fmt:
            c.number_format = fmt
        if fill:
            c.fill = fill
        if al:
            c.alignment = al
        return c

    ws = wb.active
    ws.title = "MUS"
    put(ws, "A1", "화폐단위표본감사 (MUS: Monetary Unit Sampling, 금액비례표본감사 Probability Proportional to Size: PPS)", font=f_title)
    put(ws, "E2", '=IF(crs="미의존",1,IF(crs="의존",2.5,1.5))')
    put(ws, "F2", '=IF(SAP="미수행",0,IF(SAP="수행",2,1))')
    put(ws, "A3", "0. 기초정보", font=f_bold)
    for ref, t in (("C3", "(수행중요성)"), ("D3", "(IR: 2100)"), ("E3", "(ToC결과: 3150)"), ("F3", "(RoMM대응 2302)"), ("G3", "(ST_OFE)"), ("K3", "(허용가능적발위험)")):
        put(ws, ref, t, font=f_note)
    for ref, t in (("B4", "MUS대상 계정과목"), ("C4", "PM"), ("D4", "고유위험수준"), ("E4", "통제의존여부"), ("F4", "실증적 분석적절차 \n수행여부"),
                   ("G4", "기타추가증거"), ("K4", "ADR")):
        put(ws, ref, t, font=f_bold, fill=fill_head, al=wrap)
    put(ws, "B5", str(st.get("account") or ""), fill=fill_in)
    put(ws, "C5", inp["pm"], MONEY, fill=fill_in)
    for ref, k in (("D5", "ir"), ("E5", "crs"), ("F5", "sap"), ("G5", "ofe")):
        put(ws, ref, inp[k], fill=fill_in)
    put(ws, "K5", '=IF(OFE="활용불가능",IR,IF(IR="유의적","높음",IF(IR="높음","낮음","min")))')
    put(ws, "A7", "1.표본크기의 결정", font=f_bold)
    put(ws, "B8", PPS_NOTE, font=f_note)
    for ref, t in (("B9", "입력변수"), ("C9", "금액"), ("D9", "속성표본Input"), ("E9", "TM대비율\nRatio of Expected to Tolerable Misstatement"),
                   ("F9", "기대 오류율 합계\nExpected Sum of Taints"), ("G9", "비고")):
        put(ws, ref, t, font=f_bold, fill=fill_head, al=wrap)
    put(ws, "B10", "모집단 금액(PV:Population Value)")
    put(ws, "C10", o["pop"]["pv"], MONEY)
    put(ws, "D10", o["pop"].get("total", o["pop"]["count"]), INT)
    put(ws, "G10", "*기중/잔여 각각 적용가능", font=f_note)
    put(ws, "B11", "허용가능오류액(TM: Tolerable Misstatement)")
    put(ws, "C11", '=IF(ADR="유의적",PM*0.7,IF(ADR="낮음",PM*1.3,IF(ADR="min",PM*3,PM)))', MONEY)
    put(ws, "D11", "=C11/C10", PCT)
    put(ws, "G11", "*연환산 PM 기준 자동적용", font=f_note)
    put(ws, "B12", "모집단기대오류금액(EM: Expected Population Exception Rate)")
    put(ws, "C12", "=C10*D12", MONEY)
    put(ws, "D12", "=D11*E12", PCT)
    put(ws, "E12", inp["ratio"], PCT2, fill=fill_in)
    put(ws, "F12", "=C12/Interval", "0.0000")
    put(ws, "G12", "*기대오류율 0% 적용 가능", font=f_note)
    put(ws, "B13", "부당수용위험(β)(ARIA: Acceptable Risk of Incorrect Acceptance)")
    put(ws, "D13", inp["beta"], PCT2, fill=fill_in)
    put(ws, "E13", "=베타*E2*((20/10)^0.5)^F2", PCT2)
    put(ws, "G13", "*비상장사: ARIA 10%적용가능", font=f_note)
    put(ws, "D14", "검산: n에서 충족", font=f_note)
    put(ws, "E14", "검산: n−1에서 미충족", font=f_note)
    put(ws, "B15", "속성 표본수(=RF/TR)")
    put(ws, "C15", o["n"], INT)
    put(ws, "D15", "=_xlfn.GAMMA.DIST(C15*D11,1+D12*C15,1,TRUE)>=1-E13")
    put(ws, "E15", "=_xlfn.GAMMA.DIST((C15-1)*D11,1+D12*(C15-1),1,TRUE)<1-E13")
    put(ws, "B16", "표본추출간격(SI: Sampling Interval: 쳬계적추출법)")
    put(ws, "C16", "=C10/C15", MONEY)
    put(ws, "B17", "Random Seed (SI보다 작아야 함)")
    put(ws, "C17", o["seed"], INT)
    put(ws, "A19", "2. 표본추출 및 감사수행", font=f_bold)
    put(ws, "C19", "표본합계금액", font=f_bold, fill=fill_head)
    put(ws, "D19", "MUS표본건수", font=f_bold, fill=fill_head)
    put(ws, "C20", o["sample_sum"], MONEY)
    put(ws, "D20", o["sample_count"], INT)
    put(ws, "B21", "모집단 coverage → ")
    put(ws, "C21", "=C20/C10", PCT2)
    put(ws, "D21", "=D20/D10", PCT2)
    put(ws, "A23", "3. 표본감사결과의 평가", font=f_bold)
    put(ws, "I23", "=inteval*Taint*증분RF", font=f_note, text=True)
    for ref, t in (("B24", "오류건수      "), ("C24", "장부금액"), ("D24", "확인금액"), ("E24", "오류금액"), ("F24", "항목당 오류율\n(Tainting)"),
                   ("G24", "신뢰도계수(RF)"), ("H24", "RF 증분"), ("I24", "추정오류상한액(Upper Error Limit)")):
        put(ws, ref, t, font=f_bold, fill=fill_head, al=wrap)
    put(ws, "B25", 0)
    put(ws, "G25", "=ROUND(_xlfn.GAMMA.INV(1-$E$13,1+$B25,1),7)", RF7)
    put(ws, "I25", "=G25*Interval", MONEY)
    put(ws, "J25", "Basic Precision", font=f_note)
    for k in range(1, L["rows"] + 1):
        r = 25 + k
        put(ws, f"B{r}", k if r <= 29 else f"=B{r - 1}+1")
        put(ws, f"C{r}", f"=IFERROR(INDEX(표본!${A_}$2:${A_}${N},MATCH($B{r},표본!${Z_}$2:${Z_}${N},0)),0)", MONEY0)
        put(ws, f"D{r}", f"=IFERROR(INDEX(표본!${X_}$2:${X_}${N},MATCH($B{r},표본!${Z_}$2:${Z_}${N},0)),0)", MONEY0)
        put(ws, f"E{r}", f"=C{r}-D{r}", MONEY0)
        put(ws, f"F{r}", f'=IFERROR(_xlfn.IFS(E{r}=0,-20000,C{r}>Interval,-10000,TRUE,E{r}/C{r}),"")', "0.0000")
        put(ws, f"G{r}", f"=ROUND(_xlfn.GAMMA.INV(1-$E$13,1+$B{r},1),7)", RF7)
        put(ws, f"H{r}", f"=G{r}-G{r - 1}", RF7)
        put(ws, f"I{r}", f'=IFERROR(_xlfn.IFS(C{r}>Interval,E{r},E{r}=0,0,TRUE,Interval*F{r}*H{r}),"")', MONEY)
    put(ws, "J26", "증분 Allowance+모집단투영왜곡표시", font=f_note)
    s = L["sum"]
    for c in "CDEI":
        put(ws, f"{c}{s}", f"=SUM({c}25:{c}{s - 1})", MONEY, font=f_bold)
    put(ws, f"J{s}", "표본위험허용치+모집단투영왜곡표시", font=f_note)
    aud_rng = f"표본!${X_}$2:${X_}${N}"
    put(ws, f"C{L['status']}",
        f'=IF(COUNT({aud_rng})=0,"상태: 잠정 — 확인금액을 넣기 전(오류 0건으로 본 평가)",'
        f'IF(COUNT({aud_rng})<$D$20,"상태: 입력 중 — 확인금액 "&COUNT({aud_rng})&"/"&$D$20&"건",'
        f'IF(기록!$B$5="최종","상태: 최종 — 감사 완료","상태: 확인금액 모두 입력 — 도구에서 [감사 완료]를 눌러 최종으로")))', font=f_red)
    put(ws, f"B{L['concl']}", "CONCLUSION:", font=f_bold)
    put(ws, f"C{L['concl']}", '=IF(UEL<TM,"Accept the population as fairly stated","Reject the population as materially misstated")', font=f_bold)
    put(ws, f"C{L['concl_ko']}", f'=IF(UEL<TM,CONCATENATE("모집단은 ",$C${L["tm_text"]},"원보다는 과대계상되어 있지않음."),'
                                 f'CONCATENATE("모집단은 ",$C${L["tm_text"]}," 원 이상으로 과대계상되어 있음."))')
    put(ws, f"C{L['tm_text']}", '=TEXT(C11,"#,##0")')
    for name, ref in (("ADR", "$K$5"), ("crs", "$E$5"), ("Interval", "$C$16"), ("IR", "$D$5"), ("OFE", "$G$5"), ("PM", "$C$5"),
                      ("Radseed", "$C$17"), ("RoMM", "$D$5"), ("SAP", "$F$5"), ("TM", "$C$11"), ("UEL", f"$I${s}"),
                      ("베타", "$D$13"), ("조정베타", "$E$13")):
        wb.defined_names[name] = DefinedName(name, attr_text=f"MUS!{ref}")
    for ref, opts in (("D5", mus.IR), ("E5", mus.CRS), ("F5", mus.SAP), ("G5", mus.OFE)):
        dv = DataValidation(type="list", formula1='"' + ",".join(opts) + '"', allow_blank=False)
        dv.add(ref)
        ws.add_data_validation(dv)
    dv = DataValidation(type="list", formula1='"5%,10%"')
    dv.add("D13")
    ws.add_data_validation(dv)
    dv = DataValidation(type="list", formula1='"0%,5%,10%,12.5%,15%,20%"', showInputMessage=True,
                        prompt="0%,5%,10% 중에서 선택합니다. (0%는 표본감사 오류발생시 무조건 모집단 기각 의미)")
    dv.add("E12")
    ws.add_data_validation(dv)
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 50
    for c in "CDEFGHI":
        ws.column_dimensions[c].width = 17
    ws.column_dimensions["J"].width = 30
    ws.column_dimensions["K"].width = 12
    ws.sheet_view.showGridLines = False

    sp = wb.create_sheet("표본")
    for c, t in enumerate(header + list(SAMPLE_COLS)):
        put(sp, f"{musio.col_letter(c)}1", t, font=f_bold, fill=fill_head, al=wrap)
    pos = f"ISNUMBER(${E_}$2:${E_}${N})" + (f"*(${E_}$2:${E_}${N}>0)" if rule == "fixed" else "")
    gate = f"N({{E}})>0" if rule == "fixed" else "ISNUMBER({E})"
    for k, x in enumerate(sel):
        r = k + 2
        cells = list(rows[x["i"]])[:P] + [""] * max(0, P - len(rows[x["i"]]))
        for c, t in enumerate(cells):
            put(sp, f"{musio.col_letter(c)}{r}", x["amount"] if c == j else _value(t), MONEY if c == j else None)
        put(sp, f"{R_}{r}", int(rowno[x["i"]]), "0")
        put(sp, f"{X_}{r}", aud.get(x["i"]), MONEY, fill=fill_in)
        sp[f"{musio.col_letter(P + 2)}{r}"].fill = fill_in
        put(sp, f"{E_}{r}", f'=IF({X_}{r}="","",{A_}{r}-{X_}{r})', MONEY)
        put(sp, f"{F_}{r}", f'=IF({X_}{r}="","",IFERROR(_xlfn.IFS({E_}{r}=0,-20000,{A_}{r}>Interval,-10000,TRUE,{E_}{r}/{A_}{r}),""))', "0.0000")
        put(sp, f"{K_}{r}", f'=IF({X_}{r}="","미입력",IF({E_}{r}=0,"차이없음",IF({E_}{r}<0,"과소계상",IF({A_}{r}>Interval,"간격초과","과대계상"))))')
        put(sp, f"{Z_}{r}", f'=IF({gate.format(E=f"{E_}{r}")},SUMPRODUCT({pos}*(${F_}$2:${F_}${N}>{F_}{r}))'
                            f'+SUMPRODUCT({pos}*(${F_}$2:${F_}${N}={F_}{r})*(${R_}$2:${R_}${N}<{R_}{r}))+1,"")', "0")
        put(sp, f"{C_}{r}", f'=IF({Z_}{r}="","",IF({A_}{r}>Interval,{E_}{r},IF({E_}{r}=0,0,Interval*{F_}{r}*'
                            f'(ROUND(_xlfn.GAMMA.INV(1-조정베타,1+{Z_}{r},1),7)-ROUND(_xlfn.GAMMA.INV(1-조정베타,{Z_}{r},1),7)))))', MONEY)
    sp.freeze_panes = "A2"
    fit(sp, [[f"{x['amount']:,}" if c == j else v for c, v in enumerate(rows[x["i"]])] for x in sel])
    money = max(12, sp.column_dimensions[A_].width)
    for c, w in zip((R_, X_, musio.col_letter(P + 2), E_, F_, K_, Z_, C_), (8, money, 14, money, 10, 10, 6, money)):
        sp.column_dimensions[c].width = w

    sm = wb.create_sheet("요약")
    for c, t in enumerate(("항목", "엑셀 수식 값", "도구 값", "차이", "판정", "엑셀 칸")):
        put(sm, f"{'ABCDEF'[c]}1", t, font=f_bold, fill=fill_head)
    lines = [
        ("허용가능오류액(TM)", "=MUS!C11", o["tm"], "MUS!C11", MONEY, 0.5),
        ("허용오류율", "=MUS!D11", o["pt"], "MUS!D11", "0.000000%", 1e-12),
        ("기대오류율", "=MUS!D12", o["pe"], "MUS!D12", "0.000000%", 1e-12),
        ("조정 β", "=MUS!E13", o["adj_beta"], "MUS!E13", "0.0000%", 1e-12),
        ("표본수 검산 — n에서 조건 충족", "=MUS!D15", True, "MUS!D15", None, None),
        ("표본수 검산 — n−1에서 미충족", "=MUS!E15", True, "MUS!E15", None, None),
        ("표본추출간격", "=MUS!C16", o["interval"], "MUS!C16", "#,##0.00", 1e-6),
        ("표본 합계 (표본 시트)", f"=SUM(표본!{A_}2:{A_}{N})", o["sample_sum"], f"표본!{A_}열", MONEY, 0.5),
        ("표본 건수 (표본 시트)", f"=COUNT(표본!{A_}2:{A_}{N})", o["sample_count"], f"표본!{A_}열", INT, 0),
        ("RF₀", "=MUS!G25", o["eval"]["rf"][0], "MUS!G25", RF7, 1e-12),
        ("Basic Precision", "=MUS!I25", o["eval"]["bp"], "MUS!I25", MONEY, 1e-6),
        ("추정오류상한액 UEL", "=UEL", o["uel"], f"MUS!I{s}", MONEY, 1e-6),
        ("UEL (표본 시트 건별 기여로)", f"=MUS!I25+SUM(표본!{C_}2:{C_}{N})", o["uel"], f"표본!{C_}열", MONEY, 1e-6),
        ("결론", f"=MUS!C{L['concl']}", o["conclusion_en"], f"MUS!C{L['concl']}", None, None),
    ]
    if rule == "fixed":
        lines.append(("과소계상 합계 (UEL에 넣지 않음)", f"=SUMPRODUCT(ISNUMBER(표본!${E_}$2:${E_}${N})*(표본!${E_}$2:${E_}${N}<0),표본!${E_}$2:${E_}${N})",
                      ev["under_sum"], f"표본!{E_}열", MONEY, 0.5))
    for k, (label, fml, tool, where, fmt, tol) in enumerate(lines):
        r = k + 2
        put(sm, f"A{r}", label)
        put(sm, f"B{r}", fml, fmt)
        put(sm, f"C{r}", tool, fmt)
        if tol is None:
            put(sm, f"E{r}", f'=IF(B{r}=C{r},"일치","확인 필요")', font=f_bold)
        else:
            put(sm, f"D{r}", f"=B{r}-C{r}", fmt)
            put(sm, f"E{r}", f'=IF(ABS(D{r})<={tol!r},"일치","확인 필요")', font=f_bold)
        put(sm, f"F{r}", where, font=f_note)
    r = len(lines) + 2
    put(sm, f"A{r}", "평가표 줄 수 (오류 건수 ≤ 줄 수)")
    put(sm, f"B{r}", f'=SUMPRODUCT(ISNUMBER(표본!${E_}$2:${E_}${N})*(표본!${E_}$2:${E_}${N}<>0)*(표본!${Z_}$2:${Z_}${N}<>""))')
    put(sm, f"C{r}", L["rows"])
    put(sm, f"E{r}", f'=IF(B{r}<=C{r},"일치","오류 "&B{r}&"건 가운데 "&C{r}&"건만 평가표에 있음 — 도구에 다시 넣으세요")', font=f_bold)
    put(sm, f"F{r}", f"MUS!C26:D{L['last']}", font=f_note)
    put(sm, f"A{r + 2}", "엑셀에서 확인금액을 고치면 엑셀 수식 값이 바뀌고 도구 값은 그대로라 '확인 필요'가 뜹니다 — 이 파일을 도구에 다시 넣으면 새 값으로 맞춥니다.", font=f_note)
    sm.column_dimensions["A"].width = 34
    for c in "BCD":
        sm.column_dimensions[c].width = 22
    sm.column_dimensions["E"].width = 12
    sm.column_dimensions["F"].width = 16

    rc = wb.create_sheet("기록")
    put(rc, "A1", "MUS 조서 기록", font=f_title)
    src = st.get("src") or {}
    sources = st.get("sources") or {}
    pop = o["pop"]
    meta = [
        ("형식", FORM), ("도구 판", mus.VERSION), ("만든 시각", now.strftime("%Y-%m-%d %H:%M:%S")), ("상태", status),
        ("추출 순번", draw_no), ("적용 규칙", RULE_NAME[rule]),
    ]
    r = 2
    for k, v in meta:
        put(rc, f"A{r}", k, font=f_bold)
        put(rc, f"B{r}", v)
        r += 1
    if draw_no >= 2:
        prev = [e for e in log if isinstance(e, dict) and e.get("downloaded")]
        put(rc, f"A{r}", f"이 파일은 {draw_no}번째로 뽑은 표본입니다." + (f" 앞서 받은 파일(시드 {prev[-1].get('seed')}, 받은 시각 {prev[-1].get('downloaded')})의 표본은 쓰지 않습니다." if prev else ""), font=f_red)
        r += 1
    r += 1
    put(rc, f"A{r}", "변수", font=f_bold)
    for c, t in enumerate(("항목", "값", "출처", "엑셀 칸")):
        put(rc, f"{'ABCD'[c]}{r + 1}", t, font=f_bold, fill=fill_head)
    r += 2
    shown = {"beta": f"{inp['beta']:.0%}", "ratio": f"{inp['ratio'] * 100:g}%"}
    for k in ("account", "pm", "ir", "crs", "sap", "ofe", "beta", "ratio"):
        put(rc, f"A{r}", "계정과목" if k == "account" else mus.LABEL[k])
        put(rc, f"B{r}", str(st.get("account") or "") if k == "account" else shown.get(k, inp[k]), MONEY if k == "pm" else None)
        how = sources.get(k)
        put(rc, f"C{r}", how if how in SOURCES else "")
        put(rc, f"D{r}", mus.CELL[k], font=f_note)
        r += 1
    r += 1
    put(rc, f"A{r}", "모집단", font=f_bold)
    r += 1
    totals = src.get("totals") or []
    ex_src = src.get("ex") if isinstance(src.get("ex"), dict) else {}
    if "ex_count" in pop:
        ex_text = f"{pop['ex_count']:,}건 · 합계 {pop.get('ex_sum', 0):,}원"
    elif "count" in ex_src:
        ex_text = f"{ex_src.get('count') or 0:,}건 · 합계 {ex_src.get('sum') or 0:,}원"
    else:
        ex_text = src.get("excluded") or ""
    for k, v, fmt in (("자료", src.get("name") or "", None), ("시트", src.get("sheet") or "", None),
                      ("제목 줄(행)", src.get("header_row") or "", None),
                      ("금액 열", f"{col.get('name', '')} ({musio.col_letter(j)}열)", None), ("금액 열 고른 방법", col.get("how") or "", None),
                      ("모집단 금액(PV)", pop["pv"], MONEY), ("건수 (넣은 줄 — MUS!D10)", pop.get("total", pop["count"]), INT),
                      ("표본 대상 (떼어 낸 줄을 뺀 건수)", pop["count"], INT),
                      ("떼어 낸 음수·0원 줄", ex_text, None),
                      ("빈 금액 칸(0원으로 봄)", src.get("blank", ""), None),
                      ("합계 줄로 보고 뺀 줄(행)", ", ".join(map(str, totals)) if totals else "없음", None)):
        put(rc, f"A{r}", k)
        put(rc, f"B{r}", v, fmt)
        r += 1
    r += 1
    put(rc, f"A{r}", "표본", font=f_bold)
    r += 1
    for k, v, fmt in (("표본수", o["n"], INT), ("표본추출간격", o["interval"], "#,##0.00"), ("시드", o["seed"], INT),
                      ("시드를 정한 방법", st.get("seed_how") or o.get("seed_how") or "", None), ("뽑힌 건수", o["sample_count"], INT),
                      ("표본 합계", o["sample_sum"], MONEY), ("간격 이상 건수(반드시 뽑힘)", o["big"], INT)):
        put(rc, f"A{r}", k)
        put(rc, f"B{r}", v, fmt)
        r += 1
    r += 1
    put(rc, f"A{r}", "추출 기록", font=f_bold)
    heads = ("순번", "시각", "사유", "뽑은 때", "엑셀 받은 뒤", "시드", "간격", "표본수", "뽑힌 건수", "표본 합계", "확인금액")
    keys = ("no", "at", "why", "phase", "downloaded", "seed", "interval", "n", "count", "sum", "audits")
    for c, t in enumerate(heads):
        put(rc, f"{musio.col_letter(c)}{r + 1}", t, font=f_bold, fill=fill_head)
    r += 2
    for e in log:
        if not isinstance(e, dict):
            continue
        for c, k in enumerate(keys):
            v = e.get(k)
            put(rc, f"{musio.col_letter(c)}{r}", v if isinstance(v, (int, float, str)) and not isinstance(v, bool) else ("예" if v is True else ""),
                "#,##0.00" if k == "interval" else MONEY if k == "sum" else None)
        r += 1
    r += 1
    put(rc, f"A{r}", "엑셀 원본과 다르게 계산한 곳", font=f_bold)
    for c, t in enumerate(("항목", "엑셀 원본", "이 도구")):
        put(rc, f"{'ABC'[c]}{r + 1}", t, font=f_bold, fill=fill_head)
    r += 2
    fixes = mus.FIXES if rule == "fixed" else [f for f in mus.FIXES if f[0] in ("오류 건수", "정렬", "시드")]
    for a, b, c in fixes:
        put(rc, f"A{r}", a)
        put(rc, f"B{r}", b, al=Alignment(wrap_text=True, vertical="top"))
        put(rc, f"C{r}", c, al=Alignment(wrap_text=True, vertical="top"))
        r += 1
    r += 1
    put(rc, f"A{r}", "PPS 안내", font=f_bold)
    put(rc, f"B{r}", PPS_NOTE)
    r += 1
    put(rc, f"A{r}", "이 파일", font=f_bold)
    put(rc, f"B{r}", TOOL_NOTE)
    print_end = r
    r += 2
    rec = {"form": FORM, "version": mus.VERSION, "made": now.strftime("%Y-%m-%d %H:%M:%S"), "status": status, "rule": rule,
           "inp": {k: inp[k] for k in ("pm", "ir", "crs", "sap", "ofe", "beta", "ratio")}, "account": str(st.get("account") or ""),
           "sources": {k: v for k, v in sources.items() if v in SOURCES}, "pv": pop["pv"], "count": pop["count"], "total": pop.get("total", pop["count"]),
           "n": o["n"], "interval": o["interval"], "seed": o["seed"], "seed_how": st.get("seed_how") or o.get("seed_how"), "key": o.get("key"),
           "sample_sum": o["sample_sum"], "sample_count": o["sample_count"],
           "sel": [[x["i"], x["amount"], int(rowno[x["i"]])] for x in sel], "audits": [[i, a] for i, a in aud.items()],
           "header": header, "col": {"j": j, "name": col.get("name", ""), "how": col.get("how", "")},
           "src": {k: src.get(k) for k in ("name", "sheet", "header_row", "blank", "totals", "excluded")},
           "ex": {"count": pop.get("ex_count", (src.get("ex") or {}).get("count", 0)), "sum": pop.get("ex_sum", (src.get("ex") or {}).get("sum", 0))},
           "log": [e for e in log if isinstance(e, dict)], "confirmed": True, "draw_no": draw_no, "ident": ident}
    text = json.dumps(rec, ensure_ascii=False, separators=(",", ":"))
    put(rc, f"A{r}", "다시 읽기용 값 — 고치지 마세요. 이 파일을 도구에 다시 넣으면 여기서 변수·시드·표본·기록을 되살립니다.", font=f_note)
    r += 1
    for k in range(0, len(text), CHUNK):
        put(rc, f"A{r}", "다시 읽기용 값", font=f_note)
        put(rc, f"B{r}", text[k:k + CHUNK], font=f_note, text=True)
        r += 1
    rc.column_dimensions["A"].width = 30
    rc.column_dimensions["B"].width = 44
    rc.column_dimensions["C"].width = 44
    for c in "DEFGHIJK":
        rc.column_dimensions[c].width = 13

    ex_rows = []
    if not st.get("resume"):
        for x in pop.get("excluded") or ():
            if x["i"] in rows and x["i"] in rowno:
                ex_rows.append((rows[x["i"]], int(rowno[x["i"]]), x["why"], x["amount"]))
    elif st.get("excluded_raw"):
        ex_rows = [(r_[:P], _value(r_[P]) if len(r_) > P else "", r_[P + 1] if len(r_) > P + 1 else "", None)
                   for r_ in st["excluded_raw"]]
    if ex_rows:
        xs = wb.create_sheet("제외")
        for c, t in enumerate(header + ["원본 행", "제외 까닭"]):
            put(xs, f"{musio.col_letter(c)}1", t, font=f_bold, fill=fill_head, al=wrap)
        for k, (cells, no, why, a) in enumerate(ex_rows):
            r = k + 2
            cells = list(cells)[:P] + [""] * max(0, P - len(cells))
            for c, t in enumerate(cells):
                put(xs, f"{musio.col_letter(c)}{r}", a if (c == j and a is not None) else _value(t), MONEY if c == j else None)
            put(xs, f"{R_}{r}", no, "0")
            put(xs, f"{X_}{r}", why)
        xs.freeze_panes = "A2"
        fit(xs, [[f"{a:,}" if (c == j and a is not None) else v for c, v in enumerate(cells)] for cells, _, _, a in ex_rows])
        xs.column_dimensions[R_].width = 8
        xs.column_dimensions[X_].width = min(30, max([_wide(why) for _, _, why, _ in ex_rows] + [8]) + 2)

    cv = wb.create_sheet(musio.COVER, 0)
    put(cv, "A1", "MUS 표본감사 조서", font=f_title)
    for k, label, ref in musio.IDENT:
        put(cv, f"A{ref[1:]}", label, font=f_bold)
        put(cv, ref, ident[k] or None, fill=fill_in, text=bool(ident[k]))
    for r, label, fml in ((6, "계정과목", '=MUS!B5&""'), (7, "상태", f'=SUBSTITUTE(MUS!C{L["status"]},"상태: ","")'),
                          (8, "만든 시각", '=기록!B4&""')):
        put(cv, f"A{r}", label, font=f_bold)
        put(cv, f"B{r}", fml)
    put(cv, "A9", f"계정과목·상태·만든 시각은 MUS!B5 · MUS!C{L['status']} · 기록!B4를 끌어옵니다.", font=f_note)
    put(cv, "A10", "회사·보고기간말·조서번호는 화면에서 넣은 값입니다 — 엑셀에서 고쳐도 됩니다.", font=f_note)
    put(cv, "A12", "작성·검토", font=f_bold)
    line = Side(style="thin", color="A6A6A6")
    for c, t in enumerate(("구분", "이름", "일자", "검토 범위")):
        put(cv, f"{'ABCD'[c]}13", t, font=f_bold, fill=fill_head)
    put(cv, "A14", "작성자")
    put(cv, "A15", "검토자")
    for ref in ("B14", "C14", "B15", "C15", "D15"):
        cv[ref].fill = fill_in
    for row in cv["A13:D15"]:
        for c in row:
            c.border = Border(left=line, right=line, top=line, bottom=line)
    for r in (14, 15):
        cv.row_dimensions[r].height = 22
    put(cv, "A16", "서명 칸은 엑셀에서 적습니다 — 도구에 다시 넣어 새로 받은 파일은 새 판이라 비어 있습니다.", font=f_note)
    for c, w in zip("ABCD", (13, 34, 13, 28)):
        cv.column_dimensions[c].width = w
    cv.sheet_view.showGridLines = False
    for sh in wb.worksheets:
        sh.sheet_view.tabSelected = sh is cv
    wb.active = cv

    head_left = " · ".join(x for x in (_hf(ident["company"], 40), _hf(ident["period_end"], 20)) if x)
    head_right = _hf(ident["wp_no"], 30)
    pages = [(cv, False, None, None), (ws, True, None, None), (sp, True, "1:1", None), (sm, True, None, None),
             (rc, True, None, f"A1:K{print_end}")]
    if ex_rows:
        pages.append((wb["제외"], True, "1:1", None))
    for sh, wide, titles, area in pages:
        sh.page_setup.paperSize = sh.PAPERSIZE_A4
        sh.page_setup.orientation = "landscape" if wide else "portrait"
        sh.page_setup.fitToWidth, sh.page_setup.fitToHeight = 1, 0
        sh.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        sh.page_margins = PageMargins(left=0.4, right=0.4, top=0.6, bottom=0.6, header=0.25, footer=0.25)
        if titles:
            sh.print_title_rows = titles
        if area:
            sh.print_area = area
        for part, text in ((sh.oddHeader.left, head_left), (sh.oddHeader.center, "&A"), (sh.oddHeader.right, head_right),
                           (sh.oddFooter.center, "&P / &N")):
            if text:
                part.text, part.size = text, 9
    bio = io.BytesIO()
    wb.save(bio)
    name = f"MUS조서_{status.replace(' ', '')}" + (f"_추출{draw_no}" if draw_no >= 2 else "") + f"_{now:%y%m%d_%H%M%S}.xlsx"
    return bio.getvalue(), name
