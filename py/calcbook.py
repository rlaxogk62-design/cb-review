"""계산 과정 엑셀 — Temp_v530과 같은 시트·같은 칸·같은 수식으로 이항격자를 다시 푼다 (값은 엑셀이 계산).

단위 (Temp Input C4·T17): CB·BW·EB는 1권 = 10,000원, RCPS·CPS는 1주 = 행사가. 격자는 이 단위로 그리고, 전체 금액은 × 발행권수.

시트
  요약      엑셀 수식 값(권당·주당, 전체) · 대시보드 값 · 차이 · 판정
  Input     Temp Input과 같은 칸 (C4 발행액, C14 만기상환할증금, E11·E12 전환 step, F~I Put·Call, K13~K17, P24·O29, R21~R26, Z~AP step표)
  CB · S · NO_CASE · X · Cr · CrS · HV · VB · VE · HVB · HVE     Temp 격자 시트. 21행 = step, B열 = 하락 횟수, 22행부터 노드.
            위로 가면 같은 행 다음 열, 아래로 가면 다음 행 다음 열. C22가 평가기준일 노드
  이름 끝 _N (CB_N …)   Call 미부여 격자 — Temp가 매크로로 Call존재를 N으로 바꿔 W21에 붙여 넣는 값. Call이 있을 때만 만든다
Temp와 다른 점: 매크로가 없어 Call 부여·미부여를 두 벌로 그리고, 쓰지 않는 아래쪽 삼각형(Temp에서 0 또는 빈 칸)은 비워 둔다.
금리(Z~AP표 AF·AJ·AK열), Put 상환율(G열)은 대시보드가 Temp 방식으로 계산한 값을 넣는다.

수식 칸이 수십만 개라 openpyxl 대신 엑셀 파일(OOXML)을 직접, 한 줄씩 쓴다 (웹 버전에서도 메모리를 적게)."""
import datetime as dt
import io
import math
import numbers
import re
import zipfile

import engine

MAX_N = 560

S_TEXT, S_BOLD, S_HEAD, S_MONEY, S_PCT6, S_DEC7, S_WON, S_PCT4, S_DEC9, S_PCT2, S_NOTE, S_TITLE, S_DIFF, S_DEC4, S_INT, S_MIL, S_DATE, S_DEC6, S_IN = range(19)
_NUMFMTS = {164: "#,##0.00", 165: "0.000000%", 166: "0.0000000", 167: "0.0000%", 168: "0.000000000", 169: "#,##0.000000", 170: "0.0000", 171: "#,##0.0,,", 172: "yyyy-mm-dd", 173: "#,##0.000000"}
_XFS = [
    (0, 0, 0, False), (0, 1, 0, False), (0, 1, 2, True), (164, 0, 0, False), (165, 0, 0, False), (166, 0, 0, False),
    (3, 0, 0, False), (167, 0, 0, False), (168, 0, 0, False), (10, 0, 0, False), (0, 2, 0, False), (0, 3, 0, False),
    (169, 0, 0, False), (170, 0, 0, False), (1, 0, 0, False), (171, 0, 0, False), (172, 0, 0, False), (173, 0, 0, False), (0, 4, 0, False)]


def _letters(c):
    s = ""
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def _esc(t):
    return str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


class _Text(str):
    """'='로 시작해도 수식이 아니라 글자로 넣을 값."""


def _cell(r, c, v, s, cache):
    ref = f"{_letters(c)}{r}"
    st = f' s="{s}"' if s else ""
    if isinstance(v, str) and v.startswith("=") and not isinstance(v, _Text):
        if cache is not None:
            return f'<c r="{ref}"{st} t="str"><f>{_esc(v[1:])}</f><v>{_esc(cache)}</v></c>'
        return f'<c r="{ref}"{st}><f>{_esc(v[1:])}</f></c>'
    if isinstance(v, bool):
        return f'<c r="{ref}"{st} t="b"><v>{int(v)}</v></c>'
    if isinstance(v, numbers.Integral):
        return f'<c r="{ref}"{st}><v>{int(v)}</v></c>'
    if isinstance(v, numbers.Real) and math.isfinite(v):
        return f'<c r="{ref}"{st}><v>{float(v)!r}</v></c>'
    if isinstance(v, numbers.Real):
        return f'<c r="{ref}" t="inlineStr"><is><t>—</t></is></c>'
    return f'<c r="{ref}"{st} t="inlineStr"><is><t xml:space="preserve">{_esc(v)}</t></is></c>'


class _Sheet:
    def __init__(self, name):
        self.name, self.cells, self.widths, self.freeze = name, {}, {}, None

    def set(self, r, c, v, s=S_TEXT, cache=None):
        """cache: 수식 칸에 미리 넣어 둘 글자 (엑셀이 계산하기 전 — 보호된 보기 — 에 보이는 값)."""
        if v is not None:
            self.cells[(r, c)] = (v, s, cache)

    def at(self, ref, v, s=S_TEXT):
        """'K13' 같은 주소로 값 넣기."""
        col = "".join(ch for ch in ref if ch.isalpha())
        n = 0
        for ch in col:
            n = n * 26 + ord(ch) - 64
        self.set(int(ref[len(col):]), n, v, s)

    def body(self):
        """머리 줄들 다음에 쓸 줄 (격자 시트만)."""
        return ()

    def write(self, fh, first):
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
            out.append(f'<row r="{r}">' + "".join(_cell(r, c, *v) for c, v in sorted(rows[r], key=lambda t: t[0])) + "</row>")
        fh.write("".join(out).encode("utf-8"))
        for line in self.body():
            fh.write(line.encode("utf-8"))
        fh.write(b"</sheetData></worksheet>")


TOP = 22


class _Grid(_Sheet):
    """Temp 격자 시트. 수식 본: {c} 이 열 · {p} 앞 열 · {n} 다음 열 · {r} 이 행 · {u} 윗행 · {d} 아랫행.
    root = C22, body = 그 밖, special[step] = 그 열만 다른 수식, last = 이 step 뒤는 비움 (special 열은 씀)."""

    def __init__(self, name, N, style):
        super().__init__(name)
        self.N, self.style = N, style
        self.root = self.tmpl = self.row1 = None
        self.special, self.last = {}, N
        self.freeze = (TOP, 3)
        self.widths = {1: 12, 2: 13, **{3 + i: 12 for i in range(N + 1)}}

    def head(self, row, label, f, s=S_TEXT, first=0):
        """머리 줄 한 줄: f(열 글자, 다음 열 글자, step) → 수식."""
        if label:
            self.set(row, 2, label, S_BOLD)
        for i in range(first, self.N + 1):
            self.set(row, 3 + i, f(_letters(3 + i), _letters(4 + i), i), s)

    def title(self, text, info, notes):
        """1~8행: 제목 · 평가일·최종node·최종전환node · 이 시트가 쓰는 수식 본(글자)."""
        self.set(1, 1, text, S_BOLD)
        for k, (lab, f, s) in enumerate(info):
            self.set(3 + k, 1, lab)
            self.set(3 + k, 2, f, s)
        for k, (lab, f) in enumerate(notes):
            self.set(2 + k, 3, lab, S_NOTE)
            self.set(2 + k, 4, _Text(f), S_NOTE)

    def steps(self, date0="=B3"):
        self.set(20, 2, "Date", S_BOLD)
        self.set(21, 2, "Node", S_BOLD)
        for i in range(self.N + 1):
            p = _letters(2 + i)
            self.set(20, 3 + i, date0 if i == 0 else f"={p}20+Δt*365", S_DATE)
            self.set(21, 3 + i, 0 if i == 0 else f"={p}21+1", S_HEAD)

    def body(self):
        N = self.N
        cols = []
        for i in range(N + 1):
            t = self.special.get(i)
            if t is None:
                t = None if i > self.last else self.root if i == 0 else self.tmpl
            if t is None:
                cols.append(None)
                continue
            lt = dict(c=_letters(3 + i), p=_letters(2 + i), n=_letters(4 + i), r="{r}", u="{u}", d="{d}")
            t1 = self.row1 if (self.row1 and i and i not in self.special) else t
            cols.append((f'<c r="{lt["c"]}', _esc(t1[1:]).format(**lt), _esc(t[1:]).format(**lt)))
        tail = f'" s="{self.style}"><f>'
        for k in range(N + 1):
            r = TOP + k
            out = [f'<row r="{r}">', _cell(r, 2, 0 if k == 0 else f"=B{r - 1}+1", S_HEAD, None)]
            for col in cols[k:]:
                if col is not None:
                    out.append(f"{col[0]}{r}{tail}{(col[1] if k == 0 else col[2]).format(r=r, u=r - 1, d=r + 1)}</f></c>")
            out.append("</row>")
            yield "".join(out)


class _Book:
    def __init__(self):
        self.sheets, self.names = [], []

    def sheet(self, name):
        return self.add(_Sheet(name))

    def add(self, s):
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
                  f'<fonts count="5"><font><sz val="10"/>{font}</font><font><b/><sz val="10"/>{font}</font>'
                  f'<font><sz val="9"/><color rgb="FF666666"/>{font}</font><font><b/><sz val="13"/>{font}</font><font><sz val="10"/><color rgb="FF0000FF"/>{font}</font></fonts>'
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
                with z.open(f"xl/worksheets/sheet{k + 1}.xml", "w") as fh:
                    s.write(fh, k == 0)
        return buf.getvalue()


def _q(sheet):
    return "'" + sheet.replace("'", "''") + "'"


def unit_of(kind, x0):
    """Temp Input C4·T17: 이름에 SO·Call·Put·CPS가 들어가면(RCPS·CPS) 1주 = 행사가, 아니면(CB·BW·EB) 1권 = 10,000원."""
    per_share = "CPS" in (kind or "").upper()
    return (x0 if per_share else 10000.0), ("N" if per_share else "Y")


def _excel_date(s):
    return (engine._d(s) - dt.date(1899, 12, 30)).days if s else None


IFS_VB = "=_xlfn.IFS(CB!{c}{r}=CrS!{c}{r},0,CB!{c}{r}={c}$19,{c}$19,CB!{c}{r}={c}$18,{c}$18,TRUE,HVB!{c}{r})*({c}$21>=$B{r})"
IFS_VE = "=_xlfn.IFS(CB!{c}{r}=CrS!{c}{r},CrS!{c}{r},CB!{c}{r}={c}$19,0,CB!{c}{r}={c}$18,0,TRUE,HVE!{c}{r})*({c}$21>=$B{r})"
VB2 = "({c}$15*VB!{n}{r}+(1-{c}$15)*VB!{n}{d})"
VE2 = "({c}$15*VE!{n}{r}+(1-{c}$15)*VE!{n}{d})"
CB_SENIOR = '=IF({c}$21>=$B{r},IF({c}$18>0,MIN({c}$18,MAX(CrS!{c}{r},{c}$19,HV!{c}{r})),MAX(CrS!{c}{r},{c}$19,HV!{c}{r})),"")'
CB_JUNIOR = "=MAX(CrS!{c}{r},{c}$19,IF({c}$18>0,MIN({c}$18,HV!{c}{r}),HV!{c}{r}))*({c}$21>=$B{r})"
AVG = "IFERROR(IF(ROW()=ROW($B$22),{p}{r},(NO_CASE!{p}{u}*{p}{u}+NO_CASE!{p}{r}*{p}{r})/(NO_CASE!{p}{u}+NO_CASE!{p}{r})),0)"
X_NODE = ('=IF(Refix="Y",IF({c}$21<조정초step,행사가,IF(상하향="하",MAX(IF({c}$18=1,IF(S!{c}{r}<최저행사가,최저행사가,MIN(IF({p}{r}=0,{p}{u},{p}{r}),S!{c}{r})),'
          + AVG + '),최저행사가),IF({c}$18=1,_xlfn.IFS(S!{c}{r}>=최대행사가,최대행사가,S!{c}{r}<=최저행사가,최저행사가,TRUE,S!{c}{r}),' + AVG + '))),행사가)*({c}$21>=$B{r})')

NAMES = {"명칭": "C2", "발행액": "C4", "n발행일": "C5", "n만기일": "C6", "표면r": "C7", "만기보장r": "C8", "최초T": "C10", "잔여Tstep_n": "C12",
         "만기상환원리금": "C14", "지급이자": "C15", "RedemR": "C17", "연간R지급수": "C20", "최초행사가": "C1", "전환가격조정시작일": "C30",
         "조정전환초일": "C31", "조정연회수": "C32", "조정초step": "C33", "최대행사가": "E1", "상하향": "E2", "행사가": "E7", "최저행사가": "E8",
         "발행권수": "E9", "조정전환주식수": "E10", "전환초일": "E11", "전환말일": "E12", "조정시작일": "E13", "Put_start": "G1", "p연횟수": "G4",
         "Put초일": "G5", "Put_R": "G7", "Put간격": "G8", "Put적용": "G9", "Put초step": "G11", "Put말step": "G12", "Callst": "I1", "Call순위": "I2",
         "C행사연횟수": "I4", "Call초일": "I5", "Call말일": "I6", "Call_R": "I7", "Call한도": "I8", "C적용": "I9", "C초일경과Y": "I10",
         "Call초step": "I11", "Call말step": "I12", "Call간격": "I13", "CVonCall": "K2", "n평가기준일": "K4", "연간step": "K5", "현재주가": "K9",
         "Vol": "K11", "Δt": "K13", "변동성_Δt": "K14", "u": "K16", "q": "K21", "경과step수": "K23", "Refix": "Q18", "version": "S18", "Call존재": "S19"}
KEYS = [("일반사채", 22), ("Put", 25), ("전환권", 26), ("Call", 24), ("파생상품 합계", 23), ("전체가치", 21)]

F_STEP = ('=IFERROR(ROUND(IF(ROUNDDOWN({a}초step+{a}간격*$L{r},0)>{a}말step,"",IF({a}초step+{a}간격*$L{r}>{a}말step,'
          'ROUNDDOWN({a}초step+{a}간격*$L{r},0),{a}초step+{a}간격*$L{r})),0),"")')
LABELS = {
    "B1": "최초전환가격", "B2": "명칭", "B4": "발행액(권)", "B5": "발행일", "B6": "만기일", "B7": "표면R", "B8": "만기보장R", "B9": "발행총액", "B10": "최초T",
    "B11": "잔여T", "B12": "잔여Tstep(n)", "B13": "만기상환할증R", "B14": "만기상환할증금", "B15": "지급이자", "B16": "step이자", "B17": "RedemR(상수)",
    "B18": "상환활증방식", "B20": "연간이자지급횟수", "B21": "연복리", "B22": "분복리", "B23": "단리", "B27": "전환가산금(없으면 빈 칸)",
    "B30": "전환가격조정시작일", "B31": "조정전환초일", "B32": "전환가조정 연회수", "B33": "조정초node",
    "D1": "최대전환가격", "D2": "상하향 조정", "D4": "행사자산", "D5": "전환초일", "D6": "전환말일", "D7": "현조정행사가격", "D8": "Refix최소", "D9": "발행권수",
    "D10": "전환주수", "D11": "전환초일", "D12": "전환말일", "D13": "조정시작일",
    "F1": "Put초일", "F3": "Put", "F4": "Put연회수", "F5": "조정P초일", "F6": "Put말일", "F7": "Ytp", "F8": "Put간격(step)", "F9": "Put존재",
    "F11": "행사초일", "F12": "행사말일", "F13": "Step", "G13": "Put금액",
    "H1": "Call초일", "H2": "Call순위", "H4": "Call연회수", "H5": "조정C초일", "H6": "Call말일", "H7": "YTC", "H8": "Call한도", "H9": "Call존재",
    "H10": "초일경과T", "H11": "행사초일", "H12": "행사말일", "H13": "Step",
    "J2": "전환onCall", "J4": "평가기준일", "J5": "연간Step", "J9": "주가", "J11": "변동성", "J13": "Δt=1/연간step", "J14": "변동성(Δt)",
    "J16": "u '주가상승계수", "J17": "d = 1 / u", "J21": "배당수익률", "J23": "평가기준일누적step", "J24": "최초Tstep", "L1": "Put간1", "M12": "반올림",
    "O24": "PV사채(주)", "N28": "PV(Put1)", "N29": "Put", "P18": "Refixing반영", "P19": "Call존재", "R18": "version(3=연속)", "T16": "만원기준"}


def _input_sheet(book, p, tc, tk, has_call, call_xl, h, kind, name, big, call_value):
    """Temp Input 시트. 공시·화면에서 온 값은 값으로, 나머지는 Temp와 같은 수식."""
    ws = book.sheet("Input")
    for nm, cell in NAMES.items():
        book.name(nm, "Input", cell)
    for ref, t in LABELS.items():
        ws.at(ref, t)
    val, issue = engine._d(p["val_date"]), engine._d(p["issue_date"])
    N, F, spy, x0, K23, dtt = tc["N"], tc["F"], tc["spy"], tc["x0"], tc["K23"], tc["dt"]
    U, t17 = unit_of(kind, x0)
    cpn, cf = float(p.get("coupon") or 0), float(p.get("coupon_freq") or 1)
    mat, conv_end = p["maturity"], p.get("conv_end") or p["maturity"]

    def step(d):
        return engine.xround((engine._d(d) - val).days / 365 * spy)

    def put(ref, v, s=S_TEXT):
        ws.at(ref, v, s)

    def date(ref, v):
        put(ref, _excel_date(v) if v else None, S_DATE)

    put("C1", float(p.get("first_conv_price") or x0), S_MONEY)
    put("C2", name)
    put("C4", '=IF(T17="y",10000,행사가)', S_MONEY)
    date("C5", p["issue_date"])
    date("C6", mat)
    put("C7", cpn, S_PCT4)
    put("C8", float(p.get("ytm") or 0), S_PCT4)
    put("C9", F, S_WON)
    put("C10", "=ROUND((n만기일-C5)/365,1)", S_DEC4)
    put("C11", "=ROUND((n만기일-n평가기준일)/365,$M$11)", S_DEC4)
    put("C12", "=MAX(ROUND((n만기일-n평가기준일)/365*연간step,0),0)" if N == max(step(mat), 0) else N, S_INT)
    put("C13", '=_xlfn.IFS(C18="분복리",C22,C18="단리",C23,C18="고정율",RedemR,TRUE,C21)', S_DEC9)
    put("C14", "=발행액*C13", S_DEC6)
    put("C15", "=발행액*표면r/$C$20", S_DEC6)
    put("C16", "=발행액*표면r/연간step", S_DEC6)
    put("C17", float(p.get("redem_ratio") or 1), S_DEC9)
    put("C18", p.get("ytm_comp") or "연복리")
    put("C20", cf)
    put("C21", "=(1+만기보장r)^(최초T)-표면r*(ROUNDUP(최초T*연간R지급수,0)-0)/연간R지급수", S_DEC9)
    put("C22", "=(1+만기보장r/연간R지급수)^(최초T*연간R지급수)-표면r/연간R지급수*(연간R지급수*최초T-0)", S_DEC9)
    put("C23", "=(1+만기보장r/연간R지급수*(최초T*연간R지급수))-표면r*(연간R지급수*최초T)/연간R지급수", S_DEC9)

    rf_on = bool(tc.get("refix"))
    try:
        s0, adj, first = engine.refix_schedule(p, N, spy, val)
    except (ValueError, OverflowError, KeyError, TypeError):
        s0, adj, first = 1, [False] * (N + 1), val
    freq = float(p.get("refix_freq") or 12)
    start, extra = p.get("refix_start"), int(p.get("refix_adjust") or 0)
    date("C30", start)
    c31 = ('=IF(n평가기준일>=전환가격조정시작일,EDATE(전환가격조정시작일,CEILING((DATEDIF(전환가격조정시작일,n평가기준일,"m")+1)/(12/조정연회수),1)'
           '*(12/조정연회수)),전환가격조정시작일)')
    put("C31", c31 if start and 12 / freq == int(12 / freq) else max(_excel_date(first), 0), S_DATE)
    put("C32", freq)
    put("C33", "=MAX(ROUND((조정전환초일-n평가기준일)/365*연간step,0),1)" + (f"{extra:+d}" if extra else ""), S_INT)

    put("E1", '=IF(상하향="하",행사가,최초행사가)', S_MONEY)
    put("E2", ("하" if tc["refix_down"] else "상하") if rf_on else "일반")
    put("E4", "보통주")
    date("E5", p.get("conv_start") or p["issue_date"])
    date("E6", conv_end)
    put("E7", x0, S_MONEY)
    put("E8", tc["refix_floor"] if rf_on else "없음", S_MONEY)
    put("E9", "=C9/발행액", S_DEC6)
    put("E10", "=발행액/행사가", S_DEC9)
    put("E11", "=MAX(ROUND((E5-n평가기준일)/365*연간step,0),1)", S_INT)
    e12 = "MAX(ROUND((E6-n평가기준일)/365*연간step,0),0)"
    conv_to = min(max(step(conv_end), 0), N)
    put("E12", f"={e12}" if step(conv_end) <= N else f"=MIN({e12},잔여Tstep_n)", S_INT)
    put("E13", "=ROUND((n발행일-n평가기준일)/365*연간step,0)", S_INT)

    puts = [(s, (tc["put_px"][s] - tc["coupon"][s]) / F) for s in sorted(tc["put_px"])]
    calls = [(s, tk["call_px"][s] / F) for s in sorted(tk["call_px"])] if call_xl else []
    for k in range(max(len(puts), len(calls), 1)):
        ws.set(14 + k, 12, 0 if k == 0 else f"=1+L{13 + k}", S_INT)
    put_on = bool(p.get("put_start"))
    put_f = put_on and [s for s, _ in engine.temp_put_steps(p, N, spy, val)] == [s for s, _ in puts]
    put("L2", "Y" if p.get("put_every_step") else "N")
    if puts or put_on:
        date("G1", p.get("put_start"))
        put("G4", float(p.get("put_freq") or 12))
        date("G6", p.get("put_end") or mat)
        put("G7", float(p.get("ytp") or 0), S_PCT4)
    put("G9", "=IF(Put_start>0,1,0)" if put_on else int(bool(puts)), S_INT)
    if put_f:
        put("G5", '=IF(Put_start>=n평가기준일,Put_start,EDATE(Put_start,CEILING(DATEDIF(Put_start,n평가기준일,"m")+0.1,12/p연횟수)))', S_DATE)
        put("G8", '=IFERROR(IF(L2="y",1,연간step/p연횟수),"")', S_DEC6)
        put("G11", '=IFERROR(IF(ROUND((Put초일-n평가기준일)/365*연간step,0)=0,ROUND(연간step/p연횟수,0),ROUND((Put초일-n평가기준일)/365*연간step,0)),"")', S_INT)
        put("G12", "=MAX(ROUND((G6-n평가기준일)/365*연간step,0),0)", S_INT)
    if put_f and not puts:
        ws.set(14, 6, '=IF(Put초일<=G6,G11,"")', S_INT)
    for k, (s, r) in enumerate(puts):
        ws.set(14 + k, 6, s if not put_f else '=IF(Put초일<=G6,G11,"")' if k == 0 else F_STEP.format(a="Put", r=14 + k), S_INT)
        ws.set(14 + k, 7, r, S_DEC9)

    call_on = bool(p.get("call_start") or p.get("call_schedule")) and h > 0
    put("I2", (p.get("call_rank") or "선순위") if call_on else None)
    put("I8", h if call_on else 0, S_PCT2)
    put("I9", '=IF(Call존재="Y",1,0)', S_INT)
    put("I12", 0, S_INT)
    call_f = False
    if call_on:
        date("I1", p.get("call_start"))
        put("I4", float(p.get("call_freq") or 12))
        date("I6", p.get("call_end") or p.get("call_start"))
        put("I7", float(p.get("ytc") or 0), S_PCT4)
        if p.get("call_start") and (call_xl or not has_call):
            want = engine.temp_call_schedule(p, N, spy, val, issue)
            call_f = bool(want or not calls) and [s for s, _ in want] == [s for s, _ in calls] and all(abs(a[1] - b[1]) < 1e-12 for a, b in zip(want, calls))
        put("I12", "=MAX(ROUND((Call말일-n평가기준일)/365*연간step,0),0)" if p.get("call_end") else max(tk.get("call_px") or {0: 0}), S_INT)
        put("I13", "=연간step/C행사연횟수", S_DEC6)
        if call_f:
            put("I5", '=IFERROR(IF(Callst>=n평가기준일,Callst,EDATE(n평가기준일+DAY(Callst),MOD(MONTH(Callst)-1,12/C행사연횟수))),"")', S_DATE)
            put("I10", '=IFERROR(ROUND((Call초일-n발행일)/365,2),"")', S_DEC4)
            put("I11", '=IFERROR(IF(AND(C행사연횟수>12,n평가기준일>Callst),1,IF(ROUND((Call초일-n평가기준일)/365*연간step,0)=0,ROUND(연간step/C행사연횟수,0),'
                       'ROUND((Call초일-n평가기준일)/365*연간step,0))),"")', S_INT)
    if call_f and not calls:
        ws.set(14, 8, '=IFERROR(IF(Call초일<=Call말일,Call초step,""),"")', S_INT)
    for k, (s, r) in enumerate(calls):
        R = 14 + k
        ws.set(R, 8, s if not call_f else '=IFERROR(IF(Call초일<=Call말일,Call초step,""),"")' if k == 0 else F_STEP.format(a="Call", r=R), S_INT)
        ws.set(R, 9, f'=IFERROR((1+Call_R)^((C초일경과Y*연간step+(H{R}-$H$14))/(연간step))*C적용,"")' if call_f else f"={r!r}*C적용", S_DEC9)

    put("K2", '=IF(Call순위="선순위","N","Y")')
    date("K4", p["val_date"])
    put("K5", spy)
    put("K9", tc["S0"], S_MONEY)
    put("K11", tc["sigma"], S_PCT4)
    put("K13", "=1/연간step", S_DEC9)
    put("K14", "=ROUND(Vol*Δt^(1/2),$M$14)", S_DEC9)
    put("K16", "=ROUND(EXP(변동성_Δt),$M$16)", S_DEC9)
    put("K17", "=1/u", S_DEC9)
    put("K21", float(p.get("div_yield") or 0), S_PCT4)
    put("K23", "=ROUND(YEARFRAC(n평가기준일,n발행일)*연간step,$M$23)", S_INT)
    put("K24", "=ROUND(최초T*연간step,0)", S_INT)
    put("M11", 3, S_INT)
    for r in (13, 14, 15, 16, 17):
        ws.set(r, 13, 9, S_INT)
    put("M23", 0, S_INT)

    put("P24", "=-AG4", S_DEC6)
    put("O28", "=VLOOKUP($F$14,$Z$5:$BM$800,7,FALSE)*VLOOKUP($F$14,$Z$5:$BM$800,9,FALSE)+SUM(AG5:OFFSET(AG4,F14,0))" if puts else 0, S_DEC6)
    put("O29", "=IFERROR(MAX(O28-P24,0),0)" if puts else 0, S_DEC6)
    put("Q18", '=IF(OR(상하향="일반",ISNUMBER(SEARCH("공모",상하향)),NOT(ISNUMBER(최저행사가))),"N","Y")')
    put("S18", 3, S_INT)
    put("S19", "Y" if call_xl else "N")
    auto = "N" if any(w in name.upper() for w in ("SO", "CALL", "PUT", "CPS")) else "Y"
    put("T17", '=IF(SUMPRODUCT(--ISNUMBER(SEARCH({"SO","Call","Put","CPS"},명칭)))>0,"N","Y")' if auto == t17 else t17)
    fv = '=IF($T$17="Y","FV(권당)","FV(주당)")'
    for ref, t in (("Q20", "구분"), ("R20", fv), ("V20", "Call부여"), ("W20", "Call 미부여"), ("Q30", "구분"), ("R30", fv), ("S30", "FV(백만)")):
        put(ref, t, S_BOLD)
    for k, t in enumerate(("전체가치", "일반사채", "파생상품 합계", "Call", "Put", "전환권")):
        ws.set(21 + k, 17, t)
        ws.set(31 + k, 17, t)
    put("Q27", "Call/전환권")
    if not big:
        for ref, f in (("V21", "=CB!C22" if call_xl else "=W21"), ("W21", "=CB_N!C22" if call_xl else "=CB!C22"), ("V22", "=W22"), ("W22", "=P24"),
                       ("V23", "=V21-V22"), ("W23", "=W21-W22"), ("V24", "=V21-W21"), ("V25", "=R25"), ("W25", "=R25"), ("V26", "=V23-V24-V25"),
                       ("W26", "=W23-W24-W25"), ("R22", "=P24"), ("R23", "=R21-R22"), ("R25", "=O29"), ("R26", "=R23-R24-R25")):
            put(ref, f, S_DEC6)
        if has_call and not call_xl:
            put("R24", call_value / (F / U), S_DEC6)
            put("R21", "=W21+R24", S_DEC6)
        else:
            put("R21", '=IFERROR(IF($S$19="N",W21,V21*Call한도+W21*(1-Call한도)),0)', S_DEC6)
            put("R24", "=IFERROR(V24*$I$8+W24*(1-$I$8),0)", S_DEC6)
        put("R27", "=IFERROR(R24/R26,0)", S_PCT2)
        for k in range(6):
            ws.set(31 + k, 18, f"=R{21 + k}", S_DEC6)
            ws.set(31 + k, 19, f"=R{31 + k}*발행권수", S_MIL)

    for k, t in enumerate(("Step", "Month", "Mod", "이자", "원금", "합계", "PVIF(S)", "주부채FV", "Put", "Call", "Rf_F(Δt)", "Rd_F(Δt)", "a ", "u ", "d ", "pu ", "pd ")):
        ws.set(1, 26 + k, 1 if k == 0 else f"={_letters(25 + k)}1+1", S_INT)
        ws.set(3, 26 + k, t, S_HEAD)
    rfN, rdN = tc["rf"][-1], tc["rd"][-1]
    if tc.get("temp_rate"):
        rfN, rdN = (engine.temp_rates(engine.temp_spots(t, p[c], spy, N + 1), N + 1)[N] for t, c in ((engine.RF_TENORS, "rf_curve"), (engine.RD_TENORS, "rd_curve")))
    rf, rd = tc["rf"] + [rfN], tc["rd"] + [rdN]
    pay = [z for z in range(1, N + 1) if tc["coupon"][z]]
    if cpn and pay != engine.temp_coupon_steps(N, K23, spy, cf, "v530"):
        ac = "=IF(OR(AB{r}=0,Z{r}=잔여Tstep_n),지급이자,0)"
    else:
        ac = ("=IFERROR(_xlfn.IFS(AND(OR(연간R지급수=4,연간R지급수=2,연간R지급수=1),AND(AB{r}<>0,Z{r}<>잔여Tstep_n)),0,"
              "AND(연간R지급수=12,AND(AB{r}<3.9,AB{r}>=0.5)),0,Z{r}>잔여Tstep_n,0,TRUE,지급이자),0)")
    for k in range(N + 1):
        r, z = 4 + k, ws.set
        z(r, 26, k if k < 2 else f"=Z{r - 1}+1", S_INT)
        z(r, 27, f"=Z{r}/연간step*12", S_DEC4)
        z(r, 34, f"=IFERROR(VLOOKUP($Z{r},$F$14:$G$800,2,FALSE),0)*발행액", S_MONEY)
        if k == 0:
            z(r, 31, "=AG4", S_DEC6)
            z(r, 33, "=-SUM(AG5:AG800)", S_DEC6)
            for c in range(36, 43):
                z(r, c, f"={_letters(c)}5", S_DEC9)
            continue
        z(r, 28, f"=ROUNDDOWN(MOD(Z{r}+$K$23,연간step/연간R지급수),0)", S_INT)
        z(r, 29, ac.format(r=r), S_MONEY)
        z(r, 30, f"=IF($Z{r}=잔여Tstep_n,발행액*$C$13,0)", S_MONEY)
        z(r, 31, f"=AC{r}+AD{r}", S_MONEY)
        z(r, 32, tc["DF"][k], S_DEC9)
        z(r, 33, f"=IFERROR(AF{r}*AE{r},0)", S_DEC6)
        z(r, 35, f"=IFERROR(VLOOKUP($Z{r},$H$14:$I$520,2,FALSE),0)*발행액", S_MONEY)
        z(r, 36, rf[k] * dtt, S_DEC9)
        z(r, 37, rd[k] * dtt, S_DEC9)
        z(r, 38, f"=EXP($AJ{r}-((1+q)^(1/연간step)-1))", S_DEC9)
        z(r, 39, "=u", S_DEC9)
        z(r, 40, f"=1/AM{r}", S_DEC9)
        z(r, 41, f"=(AL{r}-AN{r})/(AM{r}-AN{r})", S_DEC9)
        z(r, 42, f"=1-AO{r}", S_DEC9)
    ws.widths.update({c: 12 for c in range(1, 43)})
    ws.widths.update({1: 2, 2: 18, 3: 20, 4: 15, 6: 14, 7: 13, 8: 14, 10: 18, 15: 14, 16: 14, 17: 14, 18: 17, 19: 17, 22: 16, 23: 16, 24: 2, 25: 2})
    return dict(conv_to=conv_to, s0=s0, adj=adj, freq=freq, senior=call_on and (p.get("call_rank") or "선순위") == "선순위")


def _suffix(f, sfx):
    """수식 안의 시트 이름 CB!·CrS!·HV!·VB!·VE!·HVB!·HVE! 뒤에 sfx를 붙인다."""
    return re.sub(r"\b(CB|CrS|HV|VB|VE|HVB|HVE)!", lambda m: m.group(1) + sfx + "!", f)


def _grids(N, conv_to, sfx, senior, refix_ok, adj, s0):
    """격자 시트 한 벌 {이름: 시트}. sfx = ''(S·NO_CASE·X·Cr까지) 또는 '_N'(Call 미부여, CrS부터)."""
    note = " — Call 미부여 (Temp에서 Call존재 = N으로 돌린 격자, 결과는 Input W21)" if sfx else ""
    sheets = {}

    def T(f):
        return _suffix(f, sfx) if sfx else f

    def show(t):
        """수식 본을 D22 칸 수식 글자로."""
        return t.format(c="D", p="C", n="E", r=22, u=21, d=23)

    def grid(nm, style, title, first=False):
        g = _Grid(nm, N, style)
        g.title(title + note, [("평가일", "=n평가기준일" if first else "=S!B3", S_DATE), ("최종node", "=잔여Tstep_n" if first else "=S!B4", S_INT),
                               ("최종전환node", "=Input!E12" if first else "=S!B5", S_INT)], [])
        sheets[nm] = g
        return g

    def note_f(g, *rows):
        for k, (lab, f) in enumerate(rows):
            g.set(2 + k, 3, lab, S_NOTE)
            g.set(2 + k, 4, _Text(f), S_NOTE)

    def vl(n):
        return lambda c, nx, i: f"=VLOOKUP({c}$21,Input!$Z$4:$AP$800,{n},FALSE)"

    def flag(c, nx, i):
        return f"=IF(AND({c}$21>=전환초일,{c}$21<=전환말일),1,0)"

    def coupon(c, nx, i):
        return f"=IFERROR(VLOOKUP({c}$21,Input!$Z$5:$AP$800,4,FALSE),0)"

    def callrun(c, nx, i):
        return f'=IF({c}$18>0,{c}$18={c}$22,"")'

    def zero(c, nx, i):
        return 0

    if not sfx:
        g = grid("S", S_MONEY, "▣S", True)
        g.root, g.tmpl = "=현재주가", "=({p}{r}*{c}$17*({c}$21>$B{r})+{p}{u}*{c}$18*({c}$21=$B{r}))"
        for row, lb, n in ((14, "Pu", 16), (15, "Pd", 17), (16, "a", 13), (17, "u", 14), (18, "d", 15)):
            g.head(row, lb, vl(n), S_DEC7)
        g.head(19, "전환기간", flag, S_INT)
        g.steps()
        note_f(g, ("S00", g.root), ("최종이전", show(g.tmpl)))

        g = grid("NO_CASE", S_TEXT, "▣NUMBER OF CASES", True)
        g.root = g.row1 = "=IFERROR(COMBIN({c}$21,{c}$21-(COUNT(S!{c}{r}:{c}$22)-1)),0)"
        g.tmpl = "=IFERROR(COMBIN({c}$21,{c}$21-(COUNT(S!{c}$22:{c}{r})-1)),0)"
        g.steps("=S!$C$20")
        note_f(g, ("경로 수", show(g.root)))

        g = grid("X", S_MONEY, "▣전환가격 X", True)
        g.root, g.tmpl = "=행사가", X_NODE
        g.head(15, "Pu", vl(16), S_DEC7)
        g.head(16, "Pd", vl(17), S_DEC7)
        if refix_ok:
            g.head(17, "mod", lambda c, nx, i: f"=IF(AND({nx}17=0,$D$7=$E$6),$D$7,ROUNDDOWN(MOD({c}$21,$D$6),0))", S_INT)
            g.head(18, "조정일", lambda c, nx, i: f"=IF(AND({c}$21>=조정초step,{c}$17=$F$7),1,0)", S_INT)
            g.set(7, 6, f"=INDEX($D$17:${_letters(3 + max(N, 60))}$17,1,D8)")
        else:
            g.head(18, "조정일", lambda c, nx, i: int(i >= s0 and bool(adj[i])), S_INT)
        g.head(19, "전환권가능일", flag, S_INT)
        g.steps()
        note_f(g, ("X00", g.root), ("최종이전", "Temp 경로확률반영X — 조정일이면 주가를 하한·상한 안으로, 아니면 두 부모의 경로 수(NO_CASE) 가중평균"))
        for r_, lb, f in ((5, "조정시작일", "=조정시작일"), (6, "조정간격", "=ROUND(연간step/조정연회수,1)"), (7, "mod", "=IF(D8=D6,0,D8)"), (8, "조정초step", "=Input!C33")):
            g.set(r_, 3, lb, S_NOTE)
            g.set(r_, 4, f)
        g.set(6, 5, "=ROUNDDOWN(D6,0)")
        g.set(7, 5, "=D6-1")

        g = grid("Cr", S_DEC6, "▣전환주식수 Cr", True)
        g.root, g.tmpl = "=조정전환주식수", "=IFERROR(행사가/X!{c}{r},0)*조정전환주식수"
        for row, lb in ((17, "mod"), (18, "조정일"), (19, "전환권가능일")):
            if row != 17 or refix_ok:
                g.head(row, lb, lambda c, nx, i, row=row: f"=X!{c}{row}", S_INT)
        g.steps()
        note_f(g, ("S00", g.root), ("최종이전", show(g.tmpl)))

    g = grid("CrS" + sfx, S_MONEY, "▣전환가치 Cr × S", True)
    g.root = g.tmpl = "={c}$19*(S!{c}{r}*Cr!{c}{r}+{c}$18)*({c}$21>=$B{r})"
    g.head(16, "전환기간", flag, S_INT)
    g.head(17, "전환onCall", lambda c, nx, i: f"=IF({c}$21<=Call말step,0,1)", S_INT)
    g.head(18, "전환가산금", lambda c, nx, i: f"=IF({c}$20<Input!$B$28,발행액*Input!$C$28,발행액*Input!$C$29)", S_MONEY)
    g.head(19, "전환권가능일", (lambda c, nx, i: f"={c}16") if sfx else
           (lambda c, nx, i: f'=IF(AND(Call존재="Y",CVonCall="n"),CrS!{c}16*CrS!{c}17,CrS!{c}16)'), S_INT)
    g.steps()
    note_f(g, ("노드", show(g.tmpl)))

    g = grid("CB" + sfx, S_MONEY, "▣전환금융상품")
    g.root = g.tmpl = T(CB_SENIOR if senior else CB_JUNIOR)
    for row, lb, sh, rr in ((10, "VE 2nd", "VE", 23), (11, "VB 2nd", "VB", 23), (12, "VE", "VE", 22), (13, "VB", "VB", 22), (14, "CrS", "CrS", 22), (15, "HV", "HV", 22)):
        g.head(row, lb, lambda c, nx, i, sh=sh, rr=rr: f"={sh}{sfx}!{c}{'' if sh == 'HV' else '$'}{rr}", S_MONEY)
    g.head(16, "Call실행", callrun)
    g.head(17, "Coupon", coupon, S_MONEY)
    g.head(18, "Call", zero if sfx else (lambda c, nx, i: f"=C적용*VLOOKUP({c}$21,Input!$Z$4:$AP$800,Input!$AI$1,FALSE)"), S_MONEY)
    g.head(19, "Put+쿠폰", lambda c, nx, i: f"=VLOOKUP({c}$21,Input!$Z$4:$AP$800,Input!$AH$1,FALSE)+{c}17", S_MONEY)
    g.steps()
    note_f(g, ("전체", show(g.tmpl)))

    g = grid("HV" + sfx, S_MONEY, "▣보유가치 HV")
    g.root = g.tmpl = T("=(HVE!{c}{r}+HVB!{c}{r})*({c}$21>=$B{r})")
    callrow = zero if sfx else vl("Input!$AI$1")
    g.head(18, "Call", callrow, S_MONEY)
    g.head(19, "Put", vl("Input!$AH$1"), S_MONEY)
    g.steps()
    note_f(g, ("전체", show(g.tmpl)))

    def rates(g, hold):
        if hold:
            g.head(14, "coupon", coupon, S_MONEY)
        g.head(15, "P", vl("Input!$AO$1"), S_DEC7)
        g.head(16, "Rf", vl("Input!$AJ$1"), S_DEC9)
        g.head(17, "Rd", vl("Input!$AK$1"), S_DEC9)
        g.head(18, "Call", callrow, S_MONEY)
        g.head(19, "Put" if hold else "Put+쿠폰", vl("Input!$AH$1") if hold else (lambda c, nx, i: f"=CB{sfx}!{c}19"), S_MONEY)
        g.steps()

    g = grid("VB" + sfx, S_MONEY, "▣부채가치 Vb → Rd로 할인")
    g.root = g.tmpl = T(IFS_VB)
    mat, fin = T("=IF(CrS!{c}{r}>만기상환원리금,0,만기상환원리금)"), T("=IF(CrS!{c}{r}>HVB!{c}{r},0,HVB!{c}{r})")
    g.special = {N: mat, conv_to: fin}
    g.head(14, "Call실행", callrun)
    rates(g, False)
    note_f(g, ("만기", show(mat)), ("만기이전", show(g.tmpl)), ("node(0,0)", show(g.tmpl)), ("최종전환일", show(fin)))

    g = grid("VE" + sfx, S_MONEY, "▣지분가치 VE → Rf로 할인")
    g.root = g.tmpl = T(IFS_VE)
    fin = T("=IF(CrS!{c}{r}>HVB!{c}{r},CrS!{c}{r},0)")
    g.last = max(conv_to - 1, 0)
    g.special = {conv_to: fin} if conv_to else {}
    rates(g, False)
    note_f(g, ("만기이전", show(g.tmpl)), ("최종전환일", show(fin)))

    g = grid("HVB" + sfx, S_MONEY, "▣부채보유가치 HVb → Rd로 할인")
    g.root = T("=IF(version=1," + VB2 + "*(1+{c}$17)^-1," + VB2 + "*EXP(-{c}$17))")
    g.tmpl = T("=({c}$21>=$B{r})*IF(version=1," + VB2 + "/(1+{c}$17)+{c}$14," + VB2 + "*EXP(-{c}$17)+{c}$14)")
    fin = T("=({c}$21>=$B{r})*IF(version=1,IF(CrS!{c}{r}>(" + VB2 + "/(1+{c}$17)+{c}$14),0," + VB2 + "/(1+{c}$17)+{c}$14),"
            "IF(CrS!{c}{r}>(" + VB2 + "*EXP(-{c}$17)+{c}$14),0," + VB2 + "*EXP(-{c}$17)+{c}$14))")
    mat = T("=IF(CrS!{c}{r}>만기상환원리금,0,만기상환원리금+{c}$14)")
    g.special = {**({conv_to: fin} if conv_to else {}), N: mat}
    rates(g, True)
    note_f(g, ("만기", show(mat)), ("만기이전", show(g.tmpl)), ("node(0,0)", show(g.root)), ("최종전환일", show(fin)))

    g = grid("HVE" + sfx, S_MONEY, "▣지분보유가치 Hve → Rf로 할인")
    g.root = g.tmpl = T("=({c}$21>=$B{r})*IF(version=1," + VE2 + "/(1+{c}$16)," + VE2 + "*EXP(-{c}$16))")
    fin = T("=({c}$21>=$B{r})*IF(version=1,IF(CrS!{c}{r}>(" + VB2 + "/(1+{c}$17)),CrS!{c}{r},0),IF(CrS!{c}{r}>(" + VB2 + "*EXP(-{c}$17)),CrS!{c}{r},0))")
    mat = T("=IF(CrS!{c}{r}>만기상환원리금,CrS!{c}{r},0)")
    g.last = max(conv_to - 1, 0)
    g.special = {**({conv_to: fin} if conv_to else {}), N: mat}
    rates(g, True)
    note_f(g, ("만기", show(mat)), ("만기이전", show(g.tmpl)), ("최종전환일", show(fin)))
    return sheets


def calc_xlsx(st, params, out):
    """st: 화면 상태(회사·회차·평가기준일 표시용), params: api.engine_params(st), out: engine.value(params) (대조용)."""
    p, has_put, has_call, h, mode = engine.prepare(params)
    tc, tk = {}, {}
    _, _, ctx = engine.lattice(p, has_put, False, False)
    engine.lattice(p, has_put, True, False, trace=tc)
    if not tc.get("temp_grid"):
        raise ValueError("계산 과정 엑셀은 Temp 방식 격자에서만 만들 수 있습니다.")
    if has_call and not ctx["call_px"]:
        has_call = False
    call_xl = has_call and mode == "temp"
    if call_xl:
        engine.lattice(p, has_put, True, True, trace=tk)
    N, spy = tc["N"], tc["spy"]
    m = st.get("meta") or {}
    res = out["result"]
    kind = m.get("kind") or "CB"
    U, t17 = unit_of(kind, tc["x0"])
    unit, units = "권" if t17 == "Y" else "주", tc["F"] / U
    name = f"{m.get('company') or ''}{kind}{m.get('bd_tm') or ''}_{engine._d(p['val_date']):%y%m%d}"
    book = _Book()
    ws = book.sheet("요약")
    big = N > MAX_N
    inp = _input_sheet(book, p, tc, tk, has_call, call_xl, h, kind, name, big, res.get("Call") or 0)
    if not big:
        s0, adj = inp["s0"], inp["adj"]
        refix_ok = s0 <= N and adj == engine.refix_flags(N, s0, engine.round_half_up(spy / inp["freq"], 1))
        g = _grids(N, inp["conv_to"], "", inp["senior"], refix_ok, adj, s0)
        for nm in ("CB", "S", "NO_CASE", "X", "Cr", "CrS", "HV", "VB", "VE", "HVB", "HVE"):
            book.add(g[nm])
        if call_xl:
            g = _grids(N, inp["conv_to"], "_N", inp["senior"], refix_ok, adj, s0)
            for nm in ("CB", "CrS", "HV", "VB", "VE", "HVB", "HVE"):
                book.add(g[nm + "_N"])

    ws.set(1, 1, "계산 과정 엑셀 — Temp와 같은 이항격자를 엑셀 수식으로 다시 계산", S_TITLE)
    ws.set(2, 1, f"{m.get('company') or ''} {kind} {str(m.get('bd_tm') or '').removesuffix('회차').removesuffix('회')}회 · 평가기준일 {p['val_date']} · 격자 {N}단계 · "
                 f"1{unit} = {U:,.0f}원 (Input C4) × {units:,.2f}{unit} · 만든 날 {dt.date.today().isoformat()}", S_NOTE)
    for c, t in ((2, "구분"), (3, f"엑셀 계산 ({unit}당)"), (4, "엑셀 계산 (전체)"), (5, "대시보드 값"), (6, "차이")):
        ws.set(4, c, t, S_HEAD)
    for k, (key, ri) in enumerate(KEYS):
        r = 5 + k
        ws.set(r, 2, key, S_BOLD if key in ("전체가치", "파생상품 합계") else S_TEXT)
        ws.set(r, 5, res.get(key), S_MONEY)
        if not big:
            ws.set(r, 3, f"=Input!R{ri}", S_DEC6)
            ws.set(r, 4, f"=C{r}*발행권수", S_MONEY)
            ws.set(r, 6, f"=D{r}-E{r}", S_DIFF)
    ws.set(12, 2, "판정", S_BOLD)
    if big:
        ws.set(12, 3, f"격자가 {N}단계로 커서 수식 격자를 만들지 않았습니다 (최대 {MAX_N}단계). 연간 step을 줄여 다시 받으세요.")
    else:
        ws.set(12, 3, '=IF(MAX(ABS(F5),ABS(F6),ABS(F7),ABS(F8),ABS(F10))<1,"일치 — 대시보드 값과 엑셀 수식 계산이 같습니다",'
                      '"확인 필요 — 차이 열을 보세요")', S_BOLD,
               cache="아직 계산 전 — 위쪽 노란 줄의 '편집 사용'을 누르세요 (수동 계산 모드면 Ctrl+Alt+F9)")
    notes = [
        "읽는 법",
        f"· 단위는 Temp Input C4와 같다: CB·BW·EB는 1권 10,000원, RCPS·CPS는 1주 = 행사가. 이 파일은 1{unit} = {U:,.0f}원이고 격자 값도 모두 1{unit} 기준 원.",
        "· Input: Temp Input과 같은 칸·같은 이름. C4 발행액, E11·E12 전환 step, F~I열 Put·Call, K13~K17 변동성·u·d, Z~AP열 step별 이자·할인율·확률, R21~R26 결과.",
        "· 격자 시트(CB·S·NO_CASE·X·Cr·CrS·HV·VB·VE·HVB·HVE)도 Temp와 같은 자리·같은 수식: 21행 step, B열 하락 횟수, C22가 평가기준일.",
        "  위로 가면 같은 행 다음 열, 아래로 가면 다음 행 다음 열. 쓰지 않는 아래쪽 삼각형은 비워 두었다.",
        "· 순서: S(주가) → X(리픽싱 전환가) → Cr(전환주식수) → CrS(전환가치) → CB = MIN(Call, MAX(전환, Put+쿠폰, 보유)) → VB(Rd로 할인)·VE(Rf로 할인)로 나눔.",
        "· 결과: 일반사채 = P24(현금흐름 현가 합) · Put = O29(첫 Put일 행사 현가 − 일반사채) · Call = 한도 × (Call 부여 − 미부여) · 전환권 = 나머지.",
        ("· 이름 끝이 _N인 시트는 Call 미부여 격자(Input W21). Temp는 매크로로 Call존재를 Y·N으로 바꿔 두 번 돌리지만, 매크로가 없는 이 파일은 두 벌을 다 그린다." if call_xl else
         "· 이 Call 방식은 수식 격자를 만들지 않고 대시보드 값을 그대로 보여 준다." if has_call else "· Call이 없어 격자는 한 벌이다 (Call존재 = N)."),
        "· 값으로 넣은 것: 금리(Input AF·AJ·AK열 — Temp 방식으로 대시보드가 계산), Put 상환율(G열).",
        "· 파일을 열면 엑셀이 모든 수식을 계산한다 (격자가 크면 수십 초). 보호된 보기에서는 '편집 사용'을 누르고, 수동 계산 모드면 Ctrl+Alt+F9.",
    ]
    top = 14
    amt = ((st.get("fields") or {}).get("잔여총액") or {}).get("value")
    if m.get("issue_basis") and amt:
        ib = engine.implied_conv_at_issue(res, float(amt))
        ws.set(top, 2, "발행일 기준 — 화면에서 '발행일 기준'을 켜면 전환권을 발행금액에 맞춰 역산한다 (전체가치 = 발행금액). "
                       "화면에 보이는 값은 이 표의 대시보드 값", S_BOLD)
        a = top + 1
        for k, (lab, f, dv) in enumerate([("발행금액", float(amt), float(amt)),
                                          ("전환권(역산)", f"=D{a}-D5-D6-D8", ib["전환권"]),
                                          ("파생상품 합계", f"=D6+D{a + 1}+D8", ib["파생상품 합계"]),
                                          ("전체가치", f"=D{a}", ib["전체가치"])]):
            r = a + k
            ws.set(r, 2, lab)
            ws.set(r, 4, None if big and k else f, S_MONEY)
            ws.set(r, 5, dv, S_MONEY)
            if not big:
                ws.set(r, 6, f"=D{r}-E{r}", S_DIFF)
        top = a + 5
    for k, t in enumerate(notes):
        ws.set(top + k, 2, t, S_BOLD if k == 0 else S_NOTE)
    ws.widths.update({1: 2, 2: 16, 3: 22, 4: 22, 5: 22, 6: 16})
    return book.save()
