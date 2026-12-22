"""Backdata 엑셀 — 붙여 넣은 Temp DW 행 한 건을 Temp가 내려 주는 Backdata 파일과 같은 시트·같은 칸 자리에 값으로 적는다 (수식 없음).

시트 11장 (순서도 같다. 주식선택권은 아래 7장)
  결과값     B2:I18 가정사항·FV 표(탭 ⑧ 리뷰 표와 같은 값) · K6:N30 계약조건
  YTM        출처 세 줄
  S_vol      유사기업(pcode1~12) 일별 주가표와 변동성 — 주가는 야후 수정종가(배당 반영)를 받아 Temp S_vol 방식으로 다시 계산한다
  Bootstrap  step별 금리(Rf·Rd: YTM → 현물 → 선도) · 할인계수 · 현금흐름 · Put · a·u·d·pu·pd
  BackData   빈 시트
  CB·S·X·HV·VB·VE  격자 노드 값 (2행 날짜, 3행 step, B열 하락 횟수)
주식선택권(상품 SO)은 Temp가 내려 주는 대로 7장: 결과값 · YTM · S_vol · Bootstrap · BackData · SO(옵션 가치 격자) · S(주가 격자).
  행에 없는 칸(신용등급·Rd·Put 날짜 등)은 Temp가 0으로 적으므로 여기서도 0이고, N18 글도 Temp 식(0 ≥ 0)대로 붙는다.
  Temp에서 나누기 오류(#DIV/0!)가 나는 Bootstrap 주부채 CF의 마지막 칸만 0으로 적는다 (주식선택권에는 주부채가 없다).

값은 대시보드 엔진(engine.lattice · 주식선택권은 engine.so_lattice)이 낸 것이다. 이 화면(붙여넣기)에서 시세를 부르는 곳은 이 파일의 S_vol뿐이다.
설명 칸 (결과값 M14 · N18 · N25~N28): Temp 양식(Input 시트 GG3:GJ25)이 적는 글과 같다 — 어느 회사 행이든 같은 규칙이다.
  M14 행사자산 · N25 주가 · N27 신용등급 · N28 이자율은 양식에 적혀 있는 글(TEXTS)이고, 화면에서 고쳐 적으면 그 글을 넣는다 (비우면 빈칸).
  N18은 Put 시작일이 Put말일과 같거나 늦을 때만, N26은 행의 유사기업 이름(proxy1~12)으로 적는다.
만들지 않는 건: Call이 있는 건(Temp가 어느 격자를 내려 주는지 확인하지 못했다) · 읽지 못한 칸이 있는 줄 · 풋·콜옵션.
"""
import datetime as dt
import io
import math
import re
import time
import zipfile

import engine
import market
import pasterow
from calcbook import MAX_N, _esc, _letters

SHEETS = ("결과값", "YTM", "S_vol", "Bootstrap", "BackData", "CB", "S", "X", "HV", "VB", "VE")
GRIDS = (("CB", "▣전환상품"), ("S", "▣주가"), ("X", "▣전환가"), ("HV", "▣보유가치"), ("VB", "▣부채가치"), ("VE", "▣지분가치"))
GRIDS_SO = (("SO", "▣SO"), ("S", "▣주가"))
SHEETS_SO = SHEETS[:5] + tuple(nm for nm, _ in GRIDS_SO)
WINDOW = 180
PRICE_MONTHS = 13
_EPOCH = dt.date(1899, 12, 30)
TEXTS = {"asset": "보통주",
         "price": "시가 또는 DCF법 평가액을 기초로 산정된 주가(완전희석화)",
         "grade": "Nice Bizline 신용평가 모형등급 (B-이하는 사모부B-로 보정)",
         "rate": "잔여만기YTM 대표치 기재. Kisline YTM정보를 각 Time Step별 Bootsrapping 및 기대가설을 이용하여 Spot 및 Forward 금리를 추출하여 "
                 "각 평가방법별로 할인 적용"}
VOL_TEXT = f"대용기업의 과거 {WINDOW}일 역사적 변동성 평균값  *대용기업:"
PUT_TEXT = "배당가능이익 고려"
TEXT_MAX = 500

_FONTS = ['<sz val="11"/>', '<b/><sz val="12"/>', '<b/><sz val="10"/>', '<b/><sz val="9"/><color rgb="FF203764"/>', '<b/><sz val="9"/>',
          '<sz val="9"/>', '<sz val="10"/>', '<sz val="10"/><color rgb="FFFF0000"/>', '<b/><sz val="10"/><color rgb="FFFFFFFF"/>',
          '<sz val="9"/><color rgb="FF0563C1"/>', '<b/><sz val="10"/><color rgb="FFFF0000"/>']
F11, FB12, FB10, FB9N, FB9, F9, F10, F10R, FB10W, F9L, FB10R = range(11)
_FILLS = [None, None, "FFD9E1F2", "FFF2F2F2", "FFD9D9D9", "FF222B35", "FFE2EFDA", "FFFFF2CC", "FF1F4E78"]
_BORDERS = ["", "lrtb", "b", "B", "tb"]
_NUMFMT = {164: '#,##0,,"백만"', 165: r'0_);[Red]\(0\)', 166: r'_-* #,##0_-;[Red]_*\ \(#,##0\)_-;_-* "-"_-;_-@_-',
           167: r'_-* #,##0,,_-;[Red]_*\ \(#,##0,,\)_-;_-* "-"_-;_-@_-', 168: r'0.0%;[Red]\(0.0%\);\-', 169: "0.000%", 170: "0.0000%",
           171: "yy/mm/dd"}
N_MILW, N_INT, N_ACCR, N_MILR, N_PCT1, N_P3, N_P4, N_YMD = 164, 165, 166, 167, 168, 169, 170, 171
N_DATE, N_PCT, N_ACC, N_NUM = 14, 10, 41, 3
_XF = [(0, F11, 0, 0, None, False)]


def _xf(fmt=0, font=F10, fill=0, border=0, h=None, shrink=False):
    key = (fmt, font, fill, border, h, shrink)
    if key not in _XF:
        _XF.append(key)
    return _XF.index(key)


X_PLAIN = _xf()
X_TITLE = _xf(font=F11)
X_CO, X_NAME = _xf(font=FB12), _xf(font=FB10)
X_SEC = _xf(font=FB9N, fill=2, h="center")
X_HEAD = _xf(fill=3, border=1, h="center", shrink=True)
X_C_DATE, X_C_MILW, X_C_TEXT = _xf(N_DATE, border=1, h="center", shrink=True), _xf(N_MILW, border=1, h="center", shrink=True), _xf(border=1, h="center")
X_C_INT, X_C_NUM, X_C_PCT = _xf(N_INT, border=1, h="center"), _xf(N_ACC, border=1, h="center", shrink=True), _xf(N_PCT, border=1, h="center")
X_L_TOP, X_L = _xf(N_ACC, fill=4, border=2, h="center", shrink=True), _xf(N_ACCR, fill=3, border=2, h="center", shrink=True)
X_L_END = _xf(N_ACCR, fill=3, border=3, h="center", shrink=True)
X_V_UNIT, X_V_MIL = _xf(N_ACCR, border=2, h="right", shrink=True), _xf(N_MILR, border=2, shrink=True)
X_V_PCT, X_V_TEXT = _xf(N_PCT1, border=2, h="right", shrink=True), _xf(border=2, h="center", shrink=True)
X_E_UNIT, X_E_MIL = _xf(N_ACC, F10R, border=3, h="right", shrink=True), _xf(N_MILR, border=3, h="right", shrink=True)
X_E_PCT, X_E_TEXT = _xf(N_PCT1, border=3, h="right", shrink=True), _xf(border=3, h="center", shrink=True)
X_K_HEAD, X_K, X_K2 = _xf(font=FB9, fill=3, border=1, h="center"), _xf(font=F9, border=1, h="center"), _xf(border=1, h="center")
X_M_NUM, X_M_DATE, X_M_PCT = _xf(N_NUM, border=1, h="center"), _xf(N_DATE, border=1, h="center"), _xf(N_PCT, border=1, h="center")
X_M_P3, X_M_ACC = _xf(N_P3, border=1, h="center"), _xf(N_ACC, border=1, h="center")
X_M_HDATE, X_N = _xf(N_DATE, FB10, 3, 1, "center"), _xf(font=F9, border=1, h="left")
X_SRC = _xf(font=F9L)
X_V_BAND, X_V_BANDC = _xf(font=FB10W, fill=5), _xf(font=FB10W, fill=5, h="center")
X_V_LAB, X_V_DATE, X_V_CNT = _xf(font=FB10, border=1, h="left"), _xf(N_DATE, border=1, shrink=True), _xf(N_ACC, border=1)
X_V_VOLR, X_V_VOL, X_V_VOLB = _xf(N_PCT, FB10R, 6, 1), _xf(N_PCT, border=1), _xf(N_PCT, FB10, 6, 1)
X_V_IN, X_V_PLAIN, X_V_ROWDATE, X_V_PX = _xf(fill=7, border=1, h="center", shrink=True), _xf(border=1, h="left"), _xf(N_DATE), _xf(N_ACC)
X_B_GRP, X_B_GRPC = _xf(font=FB10, fill=2), _xf(font=FB10, fill=2, h="center", shrink=True)
X_B_HEAD, X_B_DARK = _xf(font=FB10, border=2, h="center"), _xf(font=FB10W, fill=8, border=4, h="center", shrink=True)
X_B_DATE, X_B_STEP, X_B_RATE, X_B_AMT = _xf(N_DATE, FB10), _xf(N_ACC, FB10), _xf(N_P3), _xf(N_ACC)
X_G_LAB, X_G_DATE = _xf(font=FB10, fill=4, border=1, h="center", shrink=True), _xf(N_YMD, fill=4, border=1, shrink=True)
X_G_NODE, X_G_VAL = _xf(N_INT, FB10, 4, 1, "center", True), _xf(N_ACC, F11, shrink=True)


def _attr(t):
    return _esc(t).replace('"', "&quot;")


def _styles():
    font = '<name val="맑은 고딕"/><family val="3"/><charset val="129"/>'
    side = {"l": "left", "r": "right", "t": "top", "b": "bottom"}

    def border(b):
        out = ""
        for k in ("l", "r", "t", "b"):
            tag = side[k]
            if k in b:
                out += f'<{tag} style="thin"><color auto="1"/></{tag}>'
            elif k == "b" and "B" in b:
                out += '<bottom style="medium"><color auto="1"/></bottom>'
            else:
                out += f"<{tag}/>"
        return f"<border>{out}<diagonal/></border>"

    def xf(fmt, fo, fi, bo, h, shrink):
        al = ' vertical="center"' + (f' horizontal="{h}"' if h else "") + (' shrinkToFit="1"' if shrink else "")
        return (f'<xf numFmtId="{fmt}" fontId="{fo}" fillId="{fi}" borderId="{bo}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" '
                f'applyBorder="1" applyAlignment="1"><alignment{al}/></xf>')

    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<numFmts count="{len(_NUMFMT)}">' + "".join(f'<numFmt numFmtId="{k}" formatCode="{_attr(v)}"/>' for k, v in _NUMFMT.items()) + "</numFmts>"
            f'<fonts count="{len(_FONTS)}">' + "".join(f"<font>{f}{font}</font>" for f in _FONTS) + "</fonts>"
            f'<fills count="{len(_FILLS)}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
            + "".join(f'<fill><patternFill patternType="solid"><fgColor rgb="{c}"/><bgColor indexed="64"/></patternFill></fill>' for c in _FILLS[2:])
            + f'</fills><borders count="{len(_BORDERS)}">' + "".join(border(b) for b in _BORDERS) + "</borders>"
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            f'<cellXfs count="{len(_XF)}">' + "".join(xf(*x) for x in _XF) + "</cellXfs>"
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')


def _serial(d):
    return (d - _EPOCH).days


def _c(ref, v, s):
    if v is None or v == "":
        return f'<c r="{ref}" s="{s}"/>' if s else ""
    if isinstance(v, dt.date):
        v = _serial(v)
    if isinstance(v, bool):
        v = int(v)
    if isinstance(v, (int, float)):
        if isinstance(v, float) and not math.isfinite(v):
            return f'<c r="{ref}" s="{s}"/>'
        return f'<c r="{ref}" s="{s}"><v>{v!r}</v></c>'
    return f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{_esc(v)}</t></is></c>'


class _Sheet:
    """칸 = {(행, 열): (값, 서식)}. tail = 그 뒤에 이어 쓸 줄(격자) — 줄 글자를 하나씩 내는 생성기."""

    def __init__(self, name):
        self.name, self.cells, self.widths, self.heights, self.merges, self.tail = name, {}, {}, {1: 55.05}, [], None

    def set(self, r, c, v, s=0):
        self.cells[(r, c)] = (v, s)

    def at(self, ref, v, s=0):
        m = re.match(r"([A-Z]+)(\d+)$", ref)
        self.set(int(m.group(2)), pasterow.col_no(m.group(1)), v, s)

    def write(self, fh, first):
        sel = ' tabSelected="1"' if first else ""
        out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               f'<sheetViews><sheetView workbookViewId="0"{sel}/></sheetViews><sheetFormatPr defaultRowHeight="17.4"/>']
        if self.widths:
            out.append("<cols>" + "".join(f'<col min="{c}" max="{c}" width="{w}" customWidth="1"/>' for c, w in sorted(self.widths.items())) + "</cols>")
        out.append("<sheetData>")
        rows = {}
        for (r, c), v in self.cells.items():
            rows.setdefault(r, []).append((c, v))
        for r in sorted(rows):
            ht = f' ht="{self.heights[r]}" customHeight="1"' if r in self.heights else ""
            out.append(f'<row r="{r}"{ht}>' + "".join(_c(f"{_letters(c)}{r}", *v) for c, v in sorted(rows[r], key=lambda t: t[0])) + "</row>")
        fh.write("".join(out).encode("utf-8"))
        for line in (self.tail or ()):
            fh.write(line.encode("utf-8"))
        end = "</sheetData>"
        if self.merges:
            end += f'<mergeCells count="{len(self.merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in self.merges) + "</mergeCells>"
        fh.write((end + "</worksheet>").encode("utf-8"))


def _save(sheets):
    n = len(sheets)
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
          + "".join(f'<Override PartName="/xl/worksheets/sheet{k + 1}.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for k in range(n)) + "</Types>")
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>')
    wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
          + "".join(f'<sheet name="{_attr(s.name)}" sheetId="{k + 1}" r:id="rId{k + 1}"/>' for k, s in enumerate(sheets)) + "</sheets></workbook>")
    wrels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             + "".join(f'<Relationship Id="rId{k + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                       f'Target="worksheets/sheet{k + 1}.xml"/>' for k in range(n))
             + f'<Relationship Id="rId{n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
             'Target="styles.xml"/></Relationships>')
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=5) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", wb)
        z.writestr("xl/_rels/workbook.xml.rels", wrels)
        z.writestr("xl/styles.xml", _styles())
        for k, s in enumerate(sheets):
            with z.open(f"xl/worksheets/sheet{k + 1}.xml", "w") as fh:
                s.write(fh, k == 0)
    return buf.getvalue()


def adj_rows(res, dday):
    """야후 일별 시세 원자료 → [(날짜, 수정종가)] 최신순 (dday까지). 수정종가가 없으면 종가로 바꿔 쓰지 않고 멈춘다."""
    ts = res.get("timestamp") or []
    adj = ((res.get("indicators") or {}).get("adjclose") or [{}])[0].get("adjclose")
    if not adj:
        raise RuntimeError("수정종가가 없습니다")
    kst = dt.timezone(dt.timedelta(hours=9))
    rows = [(dt.datetime.fromtimestamp(t, kst).date(), float(c)) for t, c in zip(ts, adj) if c is not None and c > 0]
    rows = [x for x in rows if x[0] <= dday]
    rows.sort(reverse=True)
    return rows


def fetch_adj(code, dday, months=PRICE_MONTHS + 2):
    """종목코드 한 개 → ([(날짜, 수정종가)] 최신순, 야후가 알려 준 종목 이름). 거래소를 몰라 코스피(KS)·코스닥(KQ) 순으로 본다."""
    why = []
    for mk in ("Y", "K"):
        try:
            res, _ = market.yahoo_chart(code, mk, dday, months=months)
            rows = adj_rows(res, dday)
            if rows:
                meta = res.get("meta") or {}
                return rows, meta.get("longName") or meta.get("shortName") or ""
            why.append("시세가 비어 있습니다")
        except RuntimeError as ex:
            why.append(str(ex))
        except Exception as ex:
            why.append(type(ex).__name__)
    raise RuntimeError(" / ".join(dict.fromkeys(why)))


def peer_code(text):
    """pcode 칸 글자 → 종목코드 6자리 (A005930 → 005930, 5930 → 005930). 코드로 볼 수 없으면 None."""
    t = re.sub(r"[\s,]+", "", str(text or "")).upper()
    if re.fullmatch(r"\d+\.0+", t):
        t = t.split(".")[0]
    if len(t) == 7 and t[0] == "A":
        t = t[1:]
    if t.isdigit() and len(t) < 6:
        t = t.zfill(6)
    return t if re.fullmatch(r"[0-9A-Z]{6}", t) else None


def svol(peers, val, fetch):
    """peers = [(자리 1~12, 종목코드, 종목명)] → 주가표와 변동성 (Temp S_vol 방식).
    종목마다 일 변동성 = 최근 180개 로그수익률의 STDEV.S, 연 변동성 = 일 변동성 × √(평가기준일 앞 1년의 그 종목 관측일 수).
    평균연 vol = 종목별 연 변동성 평균 · 평균일 vol = 종목별 일 변동성 평균 · 연변환vol = 평균일 vol × √(연관측일수)."""
    lo, first = market.edate(val, -12), market.edate(val, -PRICE_MONTHS)
    cols, notes = [], []
    for slot, code, name in peers:
        try:
            rows, got = fetch(code, val)
            if not rows:
                raise RuntimeError("시세가 비어 있습니다")
        except Exception as ex:
            why = str(ex) if isinstance(ex, RuntimeError) else type(ex).__name__
            cols.append({"slot": slot, "code": code, "name": name, "rows": None})
            notes.append(f"S_vol: pcode{slot}({code}) 수정종가를 받지 못했습니다 ({why}). 그 열은 비워 두었습니다.")
            continue
        rets = [math.log(a[1] / b[1]) for a, b in zip(rows, rows[1:])][:WINDOW]
        col = {"slot": slot, "code": code, "name": name, "got": got, "rows": rows, "n_ret": len(rets),
               "n_year": sum(1 for d, _ in rows if lo < d <= val), "daily": None}
        if len(rets) >= 2:
            mu = sum(rets) / len(rets)
            col["daily"] = math.sqrt(sum((x - mu) ** 2 for x in rets) / (len(rets) - 1))
        if len(rets) < WINDOW:
            notes.append(f"S_vol: pcode{slot}({code})는 수익률이 {len(rets)}개뿐입니다 (측정일수 {WINDOW}개에 못 미침).")
        cols.append(col)
    ok = [c for c in cols if c["rows"]]
    dates = sorted({d for c in ok for d, _ in c["rows"] if d > first}, reverse=True)
    out = {"cols": cols, "dates": dates, "n_year": sum(1 for d in dates if lo < d <= val), "avg_year": None, "avg_daily": None, "conv": None}
    if ok and len(ok) == len(cols) and all(c["daily"] is not None and c["n_ret"] >= WINDOW for c in ok):
        out["avg_daily"] = sum(c["daily"] for c in ok) / len(ok)
        out["avg_year"] = sum(c["daily"] * math.sqrt(c["n_year"]) for c in ok) / len(ok)
        out["conv"] = out["avg_daily"] * math.sqrt(out["n_year"])
    elif cols:
        notes.append("S_vol: 받지 못했거나 수익률이 모자란 종목이 있어 평균 변동성 칸(I3·K3·M3)은 비워 두었습니다.")
    return out, notes


_PX, _PX_MAX, _PX_SEC = {}, 60, 1800


def _spans(rows):
    """붙여 넣은 줄 전체 → {종목코드: (가장 이른 평가기준일, 가장 늦은 평가기준일)}. 같은 종목을 줄마다 다시 받지 않으려고 기간을 합친다."""
    out = {}
    for cells in rows:
        try:
            R = pasterow.Row(cells)
            val = R.date("G")
            codes = {peer_code(R.text(c)) for c in pasterow.COLS[pasterow.col_no("FM") - 1:pasterow.col_no("FX")]} - {None} if val else ()
        except Exception:
            continue
        for c in codes:
            a, b = out.get(c, (val, val))
            out[c] = (min(a, val), max(b, val))
    return out


def shared_fetch(rows, fetch):
    """fetch(종목코드, 평가기준일, 개월 수)를 종목마다 한 번만 부르는 받기 함수. 넓게 받은 뒤 그 줄의 평가기준일까지로 자른다."""
    spans = _spans(rows)

    def get(code, val):
        now = time.monotonic()
        lo, hi = spans.get(code, (val, val))
        lo, hi = min(lo, val), max(hi, val)
        need = market.edate(lo, -(PRICE_MONTHS + 2))
        hit = _PX.get(code)
        if not hit or hit[0] > need or hit[1] < hi or now - hit[4] > _PX_SEC:
            got, name = fetch(code, hi, (hi.year - need.year) * 12 + hi.month - need.month + 1)
            hit = (need, hi, got, name, now)
            if got:
                while len(_PX) >= _PX_MAX:
                    _PX.pop(next(iter(_PX)))
                _PX.pop(code, None)
                _PX[code] = hit
        first = market.edate(val, -(PRICE_MONTHS + 2))
        return [x for x in hit[2] if first <= x[0] <= val], hit[3]

    return get


def _num_text(v):
    return f"{int(v)}" if float(v).is_integer() else f"{v:.6f}".rstrip("0").rstrip(".")


def _wide(least, *texts):
    """가장 긴 글이 잘리지 않는 열 너비 (9pt 굵은 글자: 한글 11.5 · 나머지 7.5픽셀로 보고, 너비 1 = 8픽셀)."""
    return round(max([least] + [(sum(11.5 if ord(ch) > 0x2E7F else 7.5 for ch in t) + 12) / 8 for t in texts if t]), 1)


def _say(body):
    """화면에서 적은 설명 글 → {asset, price, grade, rate, drop}. 보내지 않은 칸은 양식의 글, 빈 글로 보낸 칸은 빈칸."""
    got = (body or {}).get("texts")
    got = got if isinstance(got, dict) else {}
    out = {}
    for k in (*TEXTS, "drop"):
        v = got.get(k, TEXTS.get(k, ""))
        v = v if isinstance(v, str) else ""
        out[k] = re.sub(r"[\x00-\x1f\x7f]+", " ", v)[:TEXT_MAX]
        if k != "drop":
            out[k] = out[k].strip()
    return out


def _result(d, p, R, x, tr, rates, name, say, names):
    """결과값 시트. name = 명칭(뺄 글자를 뺀 것), say = 설명 글, names = 유사기업 이름 12칸(빈칸 포함)."""
    ws = _Sheet("결과값")
    ws.heights = {2: 19.2, 18: 18}
    vol_text = VOL_TEXT + ",".join(names) if any(names) else ""
    ws.widths = {13: _wide(22.9, name), 14: _wide(119.1, say["price"], vol_text, say["grade"], say["rate"])}
    c, L, N, so = d["cond"], d["lines"], tr["N"], x["so"]
    grade = c["grade"] or (0 if so else "")
    val = p["val_date"]
    ws.at("B2", f"[{d['company']}]", X_CO)
    ws.at("B3", name, X_NAME)
    ws.at("B6", "가정사항", X_SEC)
    ws.at("K6", "계약조건", X_SEC)
    for k, (lab, v, s) in enumerate((("평가일", val, X_C_DATE), ("잔여발행총액", c["total"], X_C_MILW), ("신용등급", grade, X_C_TEXT),
                                     ("연Step", c["steps"], X_C_INT), ("Refix효과", c["refix"], X_C_TEXT), ("주가", c["S"], X_C_NUM),
                                     ("변동성(연)", c["sigma"], X_C_PCT), ("현조정행사가격", c["conv_price"], X_C_NUM))):
        ws.set(8, 2 + k, lab, X_HEAD)
        ws.set(9, 2 + k, v, s)
    ws.at("B11", "FV", X_SEC)
    for k, lab in enumerate(("구분", d["unit_label"], "FV(백만)", "회사(백만)", "차이(백만)", "발행가대비", "발행회사", "투자자")):
        ws.set(13, 2 + k, lab, X_HEAD)
    for k, key in enumerate(("전체가치", "일반사채", "Put", "전환권", "Call")):
        v, r, end = L[key], 14 + k, key == "Call"
        ws.set(r, 2, key, X_L_END if end else X_L_TOP if k == 0 else X_L)
        co = v["co"] or 0.0
        ws.set(r, 3, v["unit"], X_E_UNIT if end else X_V_UNIT)
        for j, q in enumerate((v["fv"], co, v["fv"] - co)):
            ws.set(r, 4 + j, q, X_E_MIL if end else X_V_MIL)
        ws.set(r, 7, (v["fv"] - co) / c["total"], X_E_PCT if end else X_V_PCT)
        ws.set(r, 8, v["issuer"], X_E_TEXT if end else X_V_TEXT)
        ws.set(r, 9, v["investor"], X_E_TEXT if end else X_V_TEXT)

    def line(r, k, l, v, s, note="", head=False):
        ws.set(r, 11, k, X_K_HEAD if head else X_K2 if (l or not k) else X_K)
        ws.set(r, 12, l, X_K_HEAD if head else X_K)
        ws.set(r, 13, v, s)
        ws.set(r, 14, note, X_K_HEAD if head else X_N)

    at, au, ao = R.text("AT"), R.text("AU"), R.num("AO")
    if so and (not au or au in pasterow._DASH):
        au = "0"
    bits = ([f"{at}향조건"] if at else []) + ([f"최저가:{au.replace(',', '')}원"] if au else []) + ([f"최초전환가: {_num_text(ao)}원"] if ao else [])
    put_on = bool(p.get("put_start"))
    line(8, "구분", "", name, X_K_HEAD, "비고", head=True)
    line(9, "발행금액", "", c["total"], X_M_NUM)
    line(10, "발행일", "", p["issue_date"], X_M_DATE)
    line(11, "만기일", "", p["maturity"], X_M_DATE)
    line(12, "표면이율", "", p["coupon"], X_M_PCT)
    line(13, "만기보장금리", "", p["ytm"], X_M_PCT)
    line(14, "전환", "행사자산", say["asset"], X_K)
    line(15, "", "행사시작일", p["conv_start"], X_M_DATE)
    line(16, "", "행사종료일", p["conv_end"] or p["maturity"], X_M_DATE)
    line(17, "", "행사가격(원)", c["conv_price"], X_M_ACC, ", ".join(bits))
    none = 0 if so else "N/A"
    line(18, "Put", "행사시작일", p["put_start"] if put_on else none, X_M_DATE, PUT_TEXT if so or put_blocked(p, R) else "")
    line(19, "", "행사종료일", (p["put_end"] or p["maturity"]) if put_on else none, X_M_DATE)
    line(20, "", "YTP", p["ytp"] if put_on else none, X_M_PCT)
    line(21, "Call", "행사시작일", "N/A", X_M_DATE)
    line(22, "", "행사종료일", "N/A", X_M_DATE)
    line(23, "", "YTC", p["ytc"], X_M_PCT, f"Call한도: {p['call_ratio'] * 100:g}%")
    line(24, "평가기준일", "", val, X_M_HDATE, "변수 산출 방법", head=True)
    line(25, "주가(원)", "", c["S"], X_M_ACC, say["price"])
    line(26, "연간 주가변동성", "", c["sigma"], X_M_PCT, vol_text)
    line(27, "신용등급", "", grade, X_K2, say["grade"])
    line(28, "위험이자율", "", rates["rd_y"][N], X_M_P3, say["rate"])
    line(29, "무위험이자율", "", rates["rf_y"][N], X_M_P3)
    line(30, "잔여Time Step(n)", "", N, X_M_ACC, f"연간Step: {c['steps']}")
    ws.merges = [f"K{r}:L{r}" for r in list(range(8, 14)) + list(range(24, 31))] + ["K14:K17", "K18:K20", "K21:K23"]
    return ws


def put_blocked(p, R):
    """배당가능초일(AW) 때문에 Put 시작일이 Put말일과 같거나 늦어져 Put을 행사할 날이 없는가.
    양식 식(Input!GJ13)은 날짜만 견주어 Put이 없는 건이나 하루짜리 Put에도 글이 붙는다 — 여기서는 배당가능초일이 시작일을 민 건만 적는다."""
    st, end, aw, ax = p.get("put_start"), p.get("put_end") or p["maturity"], R.date("AW"), R.date("AX")
    return bool(st and aw and aw == st and (ax is None or aw > ax) and st >= end)


def _ytm():
    ws = _Sheet("YTM")
    ws.at("A1", "▣YTM", X_TITLE)
    ws.at("A2", "  - YTM 출처: KIS자산평가(kis-net)", X_SRC)
    ws.at("A3", "  - 신용등급 출처 : NICE BizLINE(구 KISLINE)", X_SRC)
    return ws


def _svol_sheet(sv, val, d, city, name):
    ws = _Sheet("S_vol")
    ws.widths = {2: 16.7}
    ws.at("A1", "▣S_vol", X_TITLE)
    for c in range(2, 15):
        ws.set(2, c, "▣ 기초자산 변동성" if c == 2 else "", X_V_BAND)
    for c, lab, v, s in ((2, "평가기준일", val, X_V_DATE), (4, "연관측일수", sv["n_year"] if sv["dates"] else "", X_V_CNT), (6, "측정일수", WINDOW, X_V_CNT),
                         (8, "평균연 vol", sv["avg_year"], X_V_VOLR), (10, "평균일 vol", sv["avg_daily"], X_V_VOL), (12, "연변환vol", sv["conv"], X_V_VOLB)):
        ws.set(3, c, lab, X_V_LAB)
        ws.set(3, c + 1, v, s)
    ws.at("B4", "측정기간", X_V_LAB)
    ws.at("C4", "1년", X_V_PLAIN)
    ws.at("E4", "발행회사", X_PLAIN)
    ws.at("F4", d["company"], X_V_IN)
    ws.at("G4", "상품명", X_V_PLAIN)
    ws.at("H4", name, X_V_IN)
    ws.at("B5", "Pcode사용", X_V_LAB)
    ws.at("C5", "Y" if sv["cols"] else "", X_V_IN)
    ws.at("E5", "소재시군", X_PLAIN)
    ws.at("F5", city, X_V_IN)
    ws.at("B6", "주가", X_V_BANDC)
    for k in range(1, 13):
        ws.set(6, 2 + k, f"pcode{k}", X_V_BANDC)
    for r, lab in ((7, "종목코드"), (8, "종목명"), (9, "종목명(수집)")):
        ws.set(r, 2, lab, X_V_LAB)
    by = {}
    for col in sv["cols"]:
        c = 2 + col["slot"]
        ws.set(7, c, col["code"], X_C_TEXT)
        ws.set(8, c, col["name"], X_C_TEXT)
        ws.set(9, c, col.get("got", ""), X_C_TEXT)
        by[c] = dict(col["rows"] or ())
    for k, day in enumerate(sv["dates"]):
        ws.set(10 + k, 1, k, X_V_PX)
        ws.set(10 + k, 2, day, X_V_ROWDATE)
        for c, px in by.items():
            if day in px:
                ws.set(10 + k, c, px[day], X_V_PX)
    return ws


def step_rates(tenors, curve, spy, N):
    """Bootstrap 표의 금리 여섯 열 (k = 1..N; 0번은 None).
    YTM(y) 곡선을 step 시점에 선형 보간 · DS(y) 현물(연복리, engine.temp_spots) · F(y) = 연간step × FWD(Δt)
    YTM(Δt) = (1+YTM)^(1/연간step) − 1 · S(Δt) = (1+DS)^(1/연간step) − 1
    FWD(Δt) = [k·LN(1+DS_k) − (k−1)·LN(1+DS_k−1)] ÷ 연간step (1단계는 2단계 값)."""
    pts = [(t, float(r) / 100) for t, r in zip(tenors, curve) if r is not None and str(r).strip() != ""]
    EU = engine.temp_spots(tenors, curve, spy, N)
    EV = [0.0] + [math.log(1 + EU[k]) for k in range(1, N + 1)]
    EW = [0.0, EV[1]] + [k * EV[k] - (k - 1) * EV[k - 1] for k in range(2, N + 1)]
    y = [None] + [engine._interp(pts, k / spy) for k in range(1, N + 1)]
    ds = [None] + [EU[k] for k in range(1, N + 1)]
    fd = [None] + [EW[min(max(k, 2), N)] / spy for k in range(1, N + 1)]
    return {"y": y, "ds": ds, "fy": [None] + [spy * v for v in fd[1:]], "yd": [None] + [(1 + v) ** (1 / spy) - 1 for v in y[1:]],
            "sd": [None] + [(1 + v) ** (1 / spy) - 1 for v in ds[1:]], "fd": fd}


def _bootstrap(p, tr, rf, rd):
    ws = _Sheet("Bootstrap")
    ws.widths = {2: 10.9}
    N, u, val, mat = tr["N"], tr["u"], p["val_date"], p["maturity"]
    ws.at("A1", "▣Bootstrap", X_TITLE)
    for ref, t, s in (("D2", "Rf", X_B_GRP), ("J2", "Rd", X_B_GRP), ("Q2", "주부채", X_B_GRP), ("R2", "Put1", X_NAME), ("T2", "'무위험미래계수", X_B_GRPC),
                      ("U2", "'주가상승계수", X_B_GRPC), ("V2", "1 / u", X_B_GRPC), ("W2", "'위험중립확률", X_B_GRPC), ("X2", "1 - pu", X_B_GRPC)):
        ws.at(ref, t, s)
    heads = ["Date", "Step"] + ["YTM(y)", "DS(y)", "F(y)", "YTM(Δt)", "S(Δt)", "FWD(Δt)"] * 2 + ["PVIF(S)", "CF", "Put", "", "a ", "u ", "d ", "pu ", "pd "]
    for k, h in enumerate(heads):
        ws.set(3, 2 + k, h, X_B_HEAD if k < 2 or h in ("YTM(Δt)", "S(Δt)", "FWD(Δt)", "", "pu ", "pd ") else X_B_DARK)
    span = _serial(mat) - _serial(val)
    dn = 1 / u
    for k in range(N + 1):
        r = 4 + k
        ws.set(r, 2, _serial(val) + k * span / N, X_B_DATE)
        ws.set(r, 3, k, X_B_STEP)
        if not k:
            continue
        for o, cv in ((4, rf), (10, rd)):
            for j, key in enumerate(("y", "ds", "fy", "yd", "sd", "fd")):
                ws.set(r, o + j, cv[key][k], X_B_RATE)
        a = math.exp(rf["fd"][k] - tr["qs"])
        pu = (a - dn) / (u - dn)
        ws.set(r, 16, tr["DF"][k], X_B_RATE)
        ws.set(r, 17, tr["coupon"][k] + (tr["R"] if k == N else 0.0), X_B_AMT)
        ws.set(r, 18, tr["put_px"][k] - tr["coupon"][k] if k in tr["put_px"] else 0.0, X_B_AMT)
        for j, v in enumerate((a, u, dn, pu, 1 - pu)):
            ws.set(r, 20 + j, v, X_B_RATE)
    return ws


def _grid(name, title, N, val, spy, node, col0_blank, last=None):
    """격자 시트 한 장. node(i, k) = step i, 하락 k번 노드 값. 대각선 아래는 0 (col0_blank면 C열 아래는 비운다).
    last = 값이 적히는 마지막 step (주식선택권의 행사 종료 step). 만기보다 앞이면 그 뒤 열과 그 아래 줄은 Temp처럼 비우고 만기 열만 끝까지 적는다."""
    ws = _Sheet(name)
    ws.at("A1", title, X_TITLE)
    ws.set(2, 2, "Date", X_G_LAB)
    ws.set(3, 2, "Node", X_G_NODE)
    v0 = _serial(val)
    for i in range(N + 1):
        ws.set(2, 3 + i, v0 + i * 365 / spy, X_G_DATE)
        ws.set(3, 3 + i, i, X_G_NODE)
    pre = [f'<c r="{_letters(3 + i)}' for i in range(N + 1)]
    mid = f'" s="{X_G_VAL}"><v>'

    def lines():
        for k in range(N + 1):
            r = 4 + k
            out = [f'<row r="{r}"><c r="B{r}" s="{X_G_NODE}"><v>{k}</v></c>']
            first = 1 if (k and col0_blank) else 0
            if last is None or last >= N:
                out.extend(f"{pre[i]}{r}{mid}0</v></c>" for i in range(first, k))
                out.extend(f"{pre[i]}{r}{mid}{node(i, k)!r}</v></c>" for i in range(k, N + 1))
            else:
                cols = [*(range(first, last + 1) if k <= last else ()), N]
                out.extend(f"{pre[i]}{r}{mid}{node(i, k) if i >= k else 0!r}</v></c>" for i in cols)
            out.append("</row>")
            yield "".join(out)

    ws.tail = lines()
    return ws


def make(body, fetch=None):
    """POST /api/paste/backdata — {"rows": …, "index": i, "texts": 설명 글} → (파일 내용, 파일 이름, 알림 글 목록).
    texts = {"asset", "price", "grade", "rate": 결과값 M14·N25·N27·N28에 적을 글, "drop": 명칭에서 뺄 글자}. 없는 칸은 양식의 글(TEXTS).
    fetch(종목코드, 평가기준일) → ([(날짜, 수정종가)] 최신순, 수집한 종목 이름). 주지 않으면 야후에서 받는다 (시험은 지어낸 주가를 준다)."""
    none = "Backdata 엑셀을 만들 건이 없습니다. 먼저 행을 붙여 넣어 계산해 주세요."
    try:
        rows, _, _ = pasterow.split_rows((body or {}).get("rows"))
        i = int((body or {}).get("index") or 0)
    except (pasterow.Bad, TypeError, ValueError):
        raise ValueError(none) from None
    if not 0 <= i < min(len(rows), pasterow.MAX_DEALS):
        raise ValueError(none)
    try:
        R = pasterow.Row(rows[i])
        p, x = pasterow.build(R)
    except Exception as ex:
        raise ValueError(f"Backdata 엑셀을 만들지 못했습니다 ({type(ex).__name__}).") from None
    if R.errors:
        raise ValueError("이 줄에는 읽지 못한 칸이 있어 Backdata 엑셀을 만들 수 없습니다. 화면의 알림을 먼저 확인해 주세요.")
    so = x["so"]
    if not so and x["per_share"] != ("CPS" in x["kind"].upper()):
        raise ValueError("명칭에 SO·Call·Put 글자가 든 건은 Backdata 엑셀을 만들지 않습니다 (주당 기준은 RCPS·CPS와 상품이 SO인 주식선택권만).")
    d = pasterow.deal(rows[i])
    if not d.get("ok"):
        raise ValueError("이 줄은 계산되지 않아 Backdata 엑셀을 만들 수 없습니다. 화면의 알림을 먼저 확인해 주세요.")
    try:
        tr, nd = {}, {}
        if so:
            pp, top = p, engine.so_lattice(p, trace=tr, nodes=nd)[0]
        else:
            pp, has_put, has_call, _, _ = engine.prepare(p)
            if has_call:
                raise ValueError("Call이 있는 건은 아직 Backdata 엑셀을 만들지 않습니다 (Temp가 어느 격자를 내려 주는지 확인하지 못했습니다). "
                                 "계산 과정 엑셀을 받아 주세요.")
            top = engine.lattice(pp, has_put, True, False, trace=tr, nodes=nd)[0]
        N, spy = tr["N"], tr["spy"]
        if not tr["temp_rate"]:
            raise ValueError("이 줄은 Temp 방식 금리로 계산되지 않아 Backdata 엑셀을 만들 수 없습니다.")
        if N > MAX_N:
            raise ValueError(f"격자가 {N}단계로 커서 Backdata 엑셀을 만들지 않았습니다 (최대 {MAX_N}단계).")
        rf = step_rates(engine.RF_TENORS, pp["rf_curve"], spy, N)
        rd = step_rates(engine.RD_TENORS, pp["rd_curve"], spy, N)
    except ValueError:
        raise
    except Exception as ex:
        raise ValueError(f"Backdata 엑셀을 만들지 못했습니다 ({type(ex).__name__}).") from None

    say, name = _say(body), d["name"]
    if say["drop"]:
        name = re.sub(r"\s+", " ", name.replace(say["drop"], "")).strip() or d["name"]
    val = p["val_date"]
    peers, seen = [], set()
    c0, n0 = pasterow.col_no("FM") - 1, pasterow.col_no("FA") - 1
    names = [R.text(pasterow.COLS[n0 + k]) for k in range(12)]
    empty = [f"{ref}({lab})" for k, ref, lab in (("asset", "M14", "행사자산"), ("price", "N25", "주가"), ("grade", "N27", "신용등급"), ("rate", "N28", "이자율")) if not say[k]]
    notes = ["결과값 시트의 설명 글: M14·N25·N27·N28은 화면의 설명 글 칸, N26은 행의 유사기업 이름(FA~FL열)으로 적었습니다."]
    if empty:
        notes.append("설명 글이 비어 있는 칸은 비워 두었습니다: " + ", ".join(empty))
    if not any(names):
        notes.append("유사기업 이름(FA~FL열 proxy1~12)이 비어 있어 N26(변동성 설명)을 비워 두었습니다.")
    if put_blocked(p, R):
        notes.append(f"배당가능초일(AW열)이 Put말일보다 빠르지 않아 행사할 수 있는 날이 없으므로 N18에 '{PUT_TEXT}'라고 적었습니다.")
    for k in range(12):
        raw = R.text(pasterow.COLS[c0 + k])
        if not raw:
            continue
        code = peer_code(raw)
        if not code:
            notes.append(f"S_vol: pcode{k + 1} 칸의 값을 종목코드(6자리)로 읽지 못해 뺐습니다.")
        elif code not in seen:
            seen.add(code)
            peers.append((k + 1, code, R.text(pasterow.COLS[n0 + k])))
    if not peers:
        notes.append("S_vol: 유사기업 종목코드(FM~FX열 pcode1~12)가 비어 있어 주가표와 변동성 칸을 비워 두었습니다.")
    sv, more = svol(peers, val, fetch or shared_fetch(rows[:pasterow.MAX_DEALS], fetch_adj))
    notes += more
    if sv["avg_year"] is not None:
        sig = p["sigma"]
        notes.append(f"S_vol: 야후 수정종가로 다시 계산한 변동성 — 평균연 vol {sv['avg_year'] * 100:.2f}% · 연변환vol {sv['conv'] * 100:.2f}% / "
                     f"행의 변동성(DT열) {sig * 100:.2f}% (차이 {(sv['avg_year'] - sig) * 100:+.2f}%p). 격자는 행의 변동성으로 계산했습니다.")

    S0, u = tr["S0"], tr["u"]
    nodes = {"S": lambda i, k: S0 * u ** (i - 2 * k)}
    if so:
        V = nd["V"]
        nodes["SO"], first = lambda i, k: V[i][i - k], V[0][0]
    else:
        x0, Xl, E, D, H = tr["x0"], nd["X"], nd["E"], nd["D"], nd["H"]
        first = E[0][0] + D[0][0]
        nodes.update({"CB": lambda i, k: E[i][i - k] + D[i][i - k], "X": (lambda i, k: Xl[i][i - k]) if Xl is not None else (lambda i, k: x0),
                      "HV": lambda i, k: H[i][i - k], "VB": lambda i, k: D[i][i - k], "VE": lambda i, k: E[i][i - k]})
    if abs(top - first) > 1e-9 * max(1.0, abs(top)):
        raise ValueError("Backdata 엑셀을 만들지 못했습니다 (격자 값이 맞지 않습니다).")
    back = _Sheet("BackData")
    back.heights = {}
    sheets = [_result(d, p, R, x, tr, {"rf_y": rf["y"], "rd_y": rd["y"]}, name, say, names), _ytm(), _svol_sheet(sv, val, d, R.text("D"), name),
              _bootstrap(p, tr, rf, rd), back]
    sheets += [_grid(nm, title, N, val, spy, nodes[nm], nm not in ("CB", "HV"), tr["ex_to"] if nm == "SO" else None) for nm, title in (GRIDS_SO if so else GRIDS)]
    try:
        data = _save(sheets)
    except Exception as ex:
        raise ValueError(f"Backdata 엑셀을 만들지 못했습니다 ({type(ex).__name__}).") from None
    return data, file_name(name) + ".xlsx", notes


def file_name(name):
    """명칭 → 파일 이름 (Temp가 내려 주는 파일처럼 명칭 그대로 — 파일 이름에 쓸 수 없는 글자만 뺀다)."""
    return re.sub(r'[\\/:*?"<>|\x00-\x1f]', "", name)[:120].strip(" .") or "backdata"
