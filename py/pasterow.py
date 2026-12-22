"""Temp 행 붙여넣기 → 빠른 평가 → 리뷰 표.

Temp_v530 DW 시트의 한 행(A~FZ)을 붙여 넣으면 그 값만으로 평가하고, Temp Input 시트의 리뷰 표 두 가지를
같은 칸 수식으로 만든다.
  ① Put·전환권 따로 (Input!N49:X62)   ② Put+전환권 합침 (Input!N89:U97)
  ①에서 리뷰 보고서에 쓰지 않는 칸(전환onCall·Put간1·회제이적용)과 줄(할인코드·기타코드·전체-주부채)은 넣지 않는다.
엑셀로 받으면 리뷰 보고서 양식(제목 띠 → 회차 묶음 → 평가기준일별 표를 나란히)으로 나오고, 건마다 이항격자 계산 과정 엑셀도 받을 수 있다.

- 상품(E열)이 SO인 행은 주식선택권으로 계산한다(engine.so_lattice) — Temp에서 X유형을 '주식'으로 두고 CALL_PUT_SO 단추로 얻는 값과 같은 방식:
  행사가(AN) 고정, 행사기간(AQ~AR) 안에서만 조기행사, Rf 할인. 전체가치에만 값이 있고 일반사채·Put·전환권·Call은 0이다.
  풋·콜옵션과 행사가가 이율로 커지는 옵션(X유형 'CB')은 계산하지 않는다.
- DART·사내 서버·시세를 부르지 않는다. 주가·변동성·신용등급·Rf·Rd는 모두 붙여 넣은 행에 들어 있다. (Backdata 엑셀의 S_vol 주가표만 backdata.py가 야후에서 받는다.)
- 붙여 넣은 값과 결과를 어디에도 저장하지 않는다.
- 칸을 읽지 못하면 어느 칸(열 글자·머리글)이 왜 안 읽혔는지 돌려준다. 행 내용이 서버 기록에 남지 않도록
  예외를 밖으로 던지지 않고, 줄마다 결과 안에 오류 글을 담는다.
- 결과는 Temp와 같은 규칙(engine.value)으로 계산한 참고 추정치다. 행에 Temp가 저장해 둔 결과(U~Y열)가 있으면
  나란히 놓고 차이를 적는다.
"""
import datetime as dt
import io
import re
import time

import calcbook
import engine

MAX_DEALS = 60


def col_name(i):
    """1 → A, 27 → AA."""
    s = ""
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def col_no(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def _span(first, n):
    return [col_name(col_no(first) + k) for k in range(n)]


_RF_T = ["0.25", "0.5", "0.75", "1", "1.5", "2", "2.5", "3", "4", "5", "7", "10", "15", "20", "30", "50"]
HEADS = (
    ["명칭", "대상회사", "발행회사", "소재시군", "상품", "회차", "평가기준일", "NOTE", "평가업체", "접수일", "review일", "투입시간",
     "Time입력여부", "전체가치", "일반사채", "Put", "전환권", "Call", "@ w/ Call", "@ w/o Call", "RAS_FV", "R사채", "rPut", "rCV",
     "rCall", "할인코드", "기타코드", "잔여총액(원)", "발행주수", "발행액(권)", "발행총액(백만원)", "발행일", "만기일", "표면R",
     "액면가(주당)", "만기보장R", "연간이자지급횟수", "상환활증방식", "RedemR(상수)", "현조정행사가격", "최초전환가격",
     "전환가격조정시작일", "전환초일", "전환말일", "전환가조정 연회수", "상하향 조정", "Refix최소(일반or)", "Put초일", "배당가능초일",
     "계약Put초일", "Put말일", "YTP", "YTP복리", "Put연회수", "Call초일", "Call말일", "YTC", "YTC복리", "Call연회수", "Call한도",
     "Call순위", "Call3자배정"]
    + ["Put_Table"] + [f"p{k}" for k in range(2, 31)]
    + ["Call_Table"] + [f"c{k}" for k in range(2, 31)]
    + ["주가", "변동성", "신용등급"]
    + [f"Rf_{t}" for t in _RF_T]
    + ["R신용등급"]
    + [f"Rd_{t}" for t in _RF_T[:14]]
    + [f"proxy{k}" for k in range(1, 13)] + [f"pcode{k}" for k in range(1, 13)]
    + ["수정여부", "열1"]
)
COLS = [col_name(i) for i in range(1, len(HEADS) + 1)]
HEAD_OF = dict(zip(COLS, HEADS))
PT_COLS, CT_COLS = _span("BK", 30), _span("CO", 30)
RF_COLS, RD_COLS = _span("DV", 16), _span("EM", 14)


def _hk(s):
    """머리글 이름 비교용 — 빈칸·대소문자를 무시하고, Rf_1.0과 Rf_1을 같게 본다."""
    s = re.sub(r"\s+", "", str(s or "")).lower()
    m = re.match(r"^(rf|rd)_?(\d+(?:\.\d+)?)$", s)
    return f"{m.group(1)}_{float(m.group(2)):g}" if m else s


NAME2COL = {_hk(h): c for c, h in HEAD_OF.items()}


class Bad(Exception):
    """한 칸을 읽지 못함 (까닭은 why). 줄 결과의 오류 글로만 쓰고 밖으로 내보내지 않는다."""

    def __init__(self, why):
        super().__init__(why)
        self.why = why


_DASH = {"-", "–", "—", "－", "―"}
_NUM = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$")
_EPOCH = dt.date(1899, 12, 30)


def cell(c):
    """붙여 넣은 칸 → (보이는 글자, 엑셀 실제 값 또는 None).
    화면은 "글자" 또는 ["글자", 실제 값]으로 보낸다(엑셀이 클립보드에 같이 싣는 실제 값 — 날짜는 일련번호, %는 소수)."""
    t, n = c, None
    if isinstance(c, (list, tuple)):
        t, n = (c[0] if c else ""), (c[1] if len(c) > 1 else None)
    elif isinstance(c, dict):
        t, n = c.get("t"), c.get("n")
    elif isinstance(c, bool):
        t = "TRUE" if c else "FALSE"
    elif isinstance(c, (int, float)):
        t, n = f"{c:.12g}", float(c)
    elif isinstance(c, dt.datetime):
        t = c.date().isoformat()
    elif isinstance(c, dt.date):
        t = c.isoformat()
    t = "" if t is None else re.sub(r"\s+", " ", str(t).replace(" ", " ")).strip()
    try:
        n = None if n is None or isinstance(n, bool) else float(n)
    except (TypeError, ValueError):
        n = None
    return t, n


def num(c):
    """숫자 — 쉼표·빈칸을 떼고, '-'는 0, '8%'는 0.08, (1,234)·△1,234는 음수. 빈칸은 None."""
    t, n = c
    if n is not None:
        return n
    if t == "":
        return None
    s = re.sub(r"[,\s]", "", t)
    if s in _DASH:
        return 0.0
    if s.startswith("#"):
        raise Bad("엑셀 오류값이라 숫자로 읽지 못했습니다")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s and s[0] in "△▲−":
        neg, s = True, s[1:]
    pct = s.endswith("%")
    if pct:
        s = s[:-1]
    if not _NUM.match(s):
        raise Bad("숫자로 읽지 못했습니다")
    v = float(s) / (100.0 if pct else 1.0)
    return -v if neg else v


def date(c):
    """날짜 — 26/3/31 · 2026-03-31 · 2026.3.31 · 20260331 · 10-27-2024(월-일-연도) · 엑셀 일련번호. 빈칸은 None."""
    t, n = c
    if n is not None:
        if n == 0:
            return None
        if 1 <= n < 110000:
            return _EPOCH + dt.timedelta(days=int(n))
        raise Bad("날짜로 읽지 못했습니다")
    s = t.strip()
    if s == "" or s in _DASH:
        return None
    m = re.match(r"^(\d{2}|\d{4})\s*[-/.년]\s*(\d{1,2})\s*[-/.월]\s*(\d{1,2})\s*일?\.?$", s)
    if m:
        y, mo, d = (int(x) for x in m.groups())
    elif re.match(r"^\d{8}$", s):
        y, mo, d = int(s[:4]), int(s[4:6]), int(s[6:])
    elif re.match(r"^\d{6}$", s):
        y, mo, d = int(s[:2]), int(s[2:4]), int(s[4:])
    elif re.match(r"^\d{5}$", s):
        return _EPOCH + dt.timedelta(days=int(s))
    else:
        m = re.match(r"^(\d{1,2})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{4})$", s)
        if not m:
            raise Bad("날짜로 읽지 못했습니다 (예: 26/3/31, 2026-03-31)")
        mo, d, y = (int(x) for x in m.groups())
    if y < 100:
        y += 2000 if y < 80 else 1900
    try:
        return dt.date(y, mo, d)
    except ValueError:
        raise Bad("달력에 없는 날짜입니다") from None


class Row:
    """한 줄 = {열 글자: 칸}. 읽으면서 오류(errors)·안내(notes)·읽은 값(used)을 모은다."""

    def __init__(self, cells):
        self.c, self.errors, self.notes, self.used = cells, [], [], {}

    def raw(self, col):
        return self.c.get(col) or ("", None)

    def has(self, col):
        t, n = self.raw(col)
        return t != "" or n is not None

    def exact(self, col):
        """엑셀 실제 값으로 받았는가 (보이는 글자만 받았으면 False)."""
        return self.raw(col)[1] is not None

    def err(self, col, why):
        self.errors.append({"cell": col, "head": HEAD_OF.get(col), "text": f"{col}열 '{HEAD_OF.get(col, '')}' — {why}"})

    def note(self, level, col, text):
        self.notes.append({"level": level, "cell": col, "text": text})

    def _read(self, col, fn, kind):
        try:
            v = fn(self.raw(col))
        except Bad as ex:
            shown = self.raw(col)[0][:24]
            self.err(col, f"'{shown}' 값을 {ex.why}")
            return None
        if v is not None and v != "":
            self.used[col] = (kind, v)
        return v

    def text(self, col):
        return self._read(col, lambda c: c[0], "t")

    def num(self, col, kind="n"):
        return self._read(col, num, kind)

    def date(self, col):
        return self._read(col, date, "d")

    def freq(self, col):
        """연 횟수 칸 — 주기는 정수 개월이다. 보이는 글자만 받았으면(1.7) 반올림해 그 글자가 되는 정수 개월을 찾아 12/개월로 읽는다.
        (칸 실제 값은 12/7인데 화면에는 1.7로 보인다 — 1.7을 그대로 쓰면 주기가 7.06개월이 된다.) 맞는 개월이 하나가 아니면 그대로 둔다."""
        v = self.num(col)
        if not v or v <= 0 or self.exact(col):
            return v
        m0 = 12.0 / v
        if abs(m0 - round(m0)) < 1e-3:
            return v
        s = re.sub(r"[,\s]", "", self.raw(col)[0])
        d = len(s.split(".")[1]) if "." in s else 0
        fit = [m for m in range(1, 121) if abs(12.0 / m - v) <= 0.5 * 10 ** -d + 1e-12]
        if len(fit) == 1:
            self.note("info", col, f"{col}열 '{HEAD_OF[col]}' 값 {s}은 화면에 보이는 글자로 들어와 {fit[0]}개월 주기(12/{fit[0]})로 읽었습니다.")
            v = 12.0 / fit[0]
            self.used[col] = ("n", v)
        else:
            self.note("warn", col, f"{col}열 '{HEAD_OF[col]}' 값 {s}은 반올림된 글자로 보이는데 몇 개월 주기인지 하나로 정할 수 없어 {s} 그대로 계산했습니다.")
        return v

    def rate(self, col, cap=1.0):
        """비율(%) 칸. 8%·0.08은 0.08. % 표시 없이 cap보다 큰 숫자(예: 8)는 8%로 읽고 알린다."""
        v = self.num(col, "p")
        if v is not None and "%" not in self.raw(col)[0] and v > cap:
            self.note("info", col, f"{col}열 '{HEAD_OF[col]}' 값 {v:g}은 % 표시가 없어 {v:g}%로 읽었습니다.")
            v /= 100.0
            self.used[col] = ("p", v)
        return v

    def curve(self, col):
        """금리 곡선 칸 — 2.5처럼 % 단위 숫자. 칸이 2.5%로 표시돼 있으면(실제 값 0.025) % 단위로 바꾼다."""
        v = self.num(col, "c")
        if v is not None and "%" in self.raw(col)[0]:
            v *= 100.0
            self.used[col] = ("c", v)
        return v


_ANCHORS = (("G", date), ("AF", date), ("AG", date), ("AN", num), ("DS", num), ("DT", num))


def _fits(c, fn):
    try:
        v = fn(c)
    except Bad:
        return False
    if isinstance(v, dt.date):
        return 1990 <= v.year <= 2100 and (c[1] is None or 30000 <= c[1] <= 75000)
    return v is not None and v > 0 and fn is num


def split_rows(grid):
    """격자 → ([{열 글자: 칸}, …], 머리글 줄이 있었는가, 안내 글). 머리글 줄이 있으면 이름으로, 없으면 자리로 맞춘다."""
    return _split(grid)[:3]


def _split(grid):
    """split_rows + 줄마다 붙여 넣은 격자의 몇 번째 줄이었는가 (빈 줄을 빼기 전 자리)."""
    rows = [[cell(c) for c in (r or [])] for r in (grid or [])]
    where = [i for i, r in enumerate(rows) if any(t != "" or n is not None for t, n in r)]
    rows = [rows[i] for i in where]
    if not rows:
        raise Bad("붙여 넣은 내용이 없습니다. Temp DW 시트에서 행을 복사해 붙여 넣어 주세요.")
    notes = []
    hi, hits = None, []
    for i, r in enumerate(rows[:6]):
        hits = [NAME2COL.get(_hk(t)) for t, _ in r]
        if sum(1 for h in hits if h) >= 8:
            hi = i
            break
    if hi is not None:
        cmap = {}
        for i, h in enumerate(hits):
            if h and h not in cmap.values():
                cmap[i] = h
        out = [{cmap[i]: c for i, c in enumerate(r) if i in cmap} for r in rows[hi + 1:]]
        if not out:
            raise Bad("머리글 줄만 있고 값이 있는 줄이 없습니다. 머리글 줄 아래의 행도 같이 복사해 주세요.")
        return out, True, notes, [i - where[hi] - 1 for i in where[hi + 1:]]
    best, best_k = -1, 0
    for k in sorted(range(-3, 7), key=abs):
        sc = 0
        for r in rows:
            for col, fn in _ANCHORS:
                i = col_no(col) - 1 - k
                sc += 1 if 0 <= i < len(r) and _fits(r[i], fn) else 0
        if sc > best:
            best, best_k = sc, k
    if best == 0 or (best_k != 0 and best < 3 * len(rows)):
        raise Bad("열 위치를 맞추지 못했습니다 — G열(평가기준일)·AF열(발행일)·AG열(만기일) 자리에서 날짜를 찾지 못했습니다. "
                  "Temp DW 시트의 6행(머리글 줄)과 값이 있는 행을 같이 복사해 붙여 넣으면 머리글 이름으로 맞춥니다.")
    if best_k > 0:
        notes.append(f"A열이 아니라 {col_name(1 + best_k)}열부터 붙여 넣은 것으로 보고 읽었습니다. "
                     "머리글 줄(DW 6행)을 같이 붙이면 이름으로 맞춥니다.")
    elif best_k < 0:
        notes.append(f"앞의 {-best_k}칸을 건너뛰고 그다음 칸을 A열로 읽었습니다. 머리글 줄(DW 6행)을 같이 붙이면 이름으로 맞춥니다.")
    out = []
    for r in rows:
        d = {}
        for i, c in enumerate(r):
            j = i + best_k + 1
            if 1 <= j <= len(COLS):
                d[COLS[j - 1]] = c
        out.append(d)
    return out, False, notes, [i - where[0] for i in where]


_ITEMS = ("전체가치", "일반사채", "Put", "전환권", "Call")
_SAVED = (("전체가치", "U"), ("일반사채", "V"), ("Put", "W"), ("전환권", "X"), ("Call", "Y"))
_COMPANY = (("전체가치", "N"), ("일반사채", "O"), ("Put", "P"), ("전환권", "Q"), ("Call", "R"))
LOOK = {
    "일반사채": "Rd 곡선(EM~EZ) · 만기보장R(AJ) · 상환활증방식(AL) · 표면R(AH) · 연간이자지급횟수(AK)",
    "Put": "Put초일(AV) · Put말일(AY) · YTP(AZ) · YTP복리(BA) · Put연회수(BB) · Put_Table(BK~CN) · Rd 곡선(EM~EZ)",
    "전환권": "주가(DS) · 변동성(DT) · 현조정행사가격(AN) · 전환초일·말일(AQ·AR) · 상하향 조정·Refix최소(AT·AU) · Rf 곡선(DV~EK)",
    "Call": "Call초일·말일(BC·BD) · YTC(BE) · Call연회수(BG) · Call한도(BH) · Call순위(BI)",
    "전체가치": "위 네 항목 가운데 차이가 난 칸",
}
LOOK_SO = "주가(DS) · 변동성(DT) · 현조정행사가격(AN) · 행사기간(AQ·AR) · 만기일(AG) · Rf 곡선(DV~EK) · 발행총액(AE)"


def _mround(x):
    """백만 단위 반올림(엑셀 ROUND)."""
    return engine.round_half_up(x / 1e6, 0)


def _code(text):
    """기타코드(Input!P61 = 연Step & Refix효과 & 전환onCall & Put간1 & 회제이적용 & Call 미차감) → 값 여섯 개."""
    m = re.match(r"^(\d+(?:\.\d+)?)(N|Y(?:,.*?)?)([YN])([YN])([YN])([YN])$", re.sub(r"\s+", "", text or ""), re.I)
    if not m or float(m.group(1)) <= 0:
        return None
    return {"steps": float(m.group(1)), "refix": m.group(2)[0].upper(), "cv": m.group(3).upper(), "put1": m.group(4).upper(),
            "hoeje": m.group(5).upper(), "call_net": m.group(6).upper()}


def build(R):
    """한 줄 → (엔진 입력 p, 표에 쓸 값 x). 읽지 못한 칸은 R.errors에 쌓인다."""
    kind, company = R.text("E"), R.text("C") or R.text("B")
    val, issue, mat = R.date("G"), R.date("AF"), R.date("AG")
    name = R.text("A")
    if not name:
        name = f"{R.text('C')}{kind}{R.text('F')}" + (f"_{val:%y%m%d}" if val else "") + R.text("H")
    so = bool(re.match(r"SO(?![A-Z])", re.sub(r"\s+", "", kind), re.I))
    if so:
        if re.search(r"PUT|CALL", name, re.I):
            R.err("A", "명칭에 Put·Call 글자가 든 옵션은 이 화면에서 계산하지 않습니다. 탭 ① 회차 리뷰에서 계산해 주세요")
        for c in ("AZ", "BE"):
            if (R.rate(c, 1.0) or 0) > 0:
                R.err(c, "이율이 적혀 있어 행사가가 시간에 따라 커지는 옵션(Temp X유형 'CB')으로 보입니다. 이 화면은 행사가가 고정된 주식선택권(X유형 '주식')만 계산합니다")
    elif re.search(r"SO|CALL|PUT|주식선택권|옵션", kind, re.I):
        R.err("E", "풋·콜옵션 행은 이 화면에서 계산하지 않습니다. 탭 ① 회차 리뷰에서 계산해 주세요 (주식선택권은 Temp처럼 상품을 'SO'로 적은 행만 계산합니다)")
    for col, v in (("G", val), ("AF", issue), ("AG", mat)):
        if v is None and not any(e["cell"] == col for e in R.errors):
            R.err(col, "비어 있습니다")
    if val and mat and val >= mat:
        R.err("G", "평가기준일이 만기일(AG열)과 같거나 그보다 늦습니다")

    def need(col, v):
        if (v is None or v <= 0) and not any(e["cell"] == col for e in R.errors):
            R.err(col, "비어 있거나 0입니다")
        return v

    conv_price = need("AN", R.num("AN"))
    S = need("DS", R.num("DS"))
    sigma = need("DT", R.rate("DT", 3.0))

    tot_col = "AE" if R.has("AE") else "AB"
    tot, ac, ad = R.num(tot_col, "m"), R.num("AC"), R.num("AD")
    scale = 1.0
    if tot and not R.exact(tot_col):
        rebuilt = ac * ad if (ac and ad) else None
        if rebuilt and abs(tot - rebuilt) <= 0.5 * ad + 1:
            pass
        elif rebuilt and abs(tot * 1e6 - rebuilt) <= 0.5e6 + 0.5 * ad + 1:
            scale, tot = 1e6, rebuilt
            R.note("info", tot_col, f"금액 칸은 백만 단위로 보이는 값만 받았습니다. 발행총액은 발행주수(AC) × 발행액(AD)으로 되살렸습니다 "
                                    f"({rebuilt:,.0f}원). 회사 값·Temp 저장값은 백만 미만을 알 수 없습니다.")
        elif tot < 1e7:
            scale, tot = 1e6, tot * 1e6
            R.note("warn", tot_col, f"{tot_col}열 금액이 백만 단위로 보이는 값이라 1,000,000을 곱해 읽었습니다. 백만 미만은 알 수 없어 "
                                    "권당·주당 값과 총액이 조금 다를 수 있습니다.")
        R.used[tot_col] = ("m", tot)
    if not tot and not any(e["cell"] == tot_col for e in R.errors):
        R.err(tot_col, "비어 있거나 0입니다 (잔여총액 AB열 또는 발행총액 AE열이 있어야 합니다)")

    def amt(col):
        """금액 칸(원). 보이는 글자만 받았고 금액이 백만 단위 표시면 1,000,000을 곱한다."""
        v = R.num(col, "m")
        if v is not None and not R.exact(col) and scale != 1.0:
            v *= scale
            R.used[col] = ("m", v)
        return v

    up = name.upper()
    per_share = so or any(k in up for k in ("SO", "CALL", "PUT", "CPS"))
    if so:
        if "SO" not in up:
            R.note("warn", "A", "명칭에 SO 글자가 없습니다. Temp는 명칭을 보고 기준을 정하므로 이 건을 권당(10,000원) 기준으로 다룹니다. 이 화면은 주당 기준으로 계산했습니다.")
    elif per_share and "CPS" not in up and "CPS" not in kind.upper():
        R.note("warn", "A", "명칭에 SO·Call·Put 글자가 들어 있어 Temp는 이 건을 옵션처럼 다룹니다(주당 기준, 일반사채 0 — Input!T17·R22). "
                            "이 화면은 일반사채를 계산하므로 Temp와 다릅니다.")
    unit = conv_price if per_share else 10000.0

    code_text = R.text("AA")
    code = _code(code_text)
    if code is None:
        code = {"steps": 52.0, "refix": None, "cv": None, "put1": "N", "hoeje": "N", "call_net": "Y"}
        R.note("warn" if code_text else "info", "AA",
               ("기타코드(AA열)를 읽지 못해 " if code_text else "기타코드(AA열)가 비어 있어 ")
               + ("연Step 52로 계산했습니다." if so else "연Step 52 · Put간1 N · 회제이적용 N · Call 미차감 Y로 계산했습니다."))
    ver = R.num("Z")
    if ver is not None and ver != 3:
        R.note("warn", "Z", f"할인코드(Z열)가 {ver:g}입니다. 이 화면은 할인코드 3 방식만 계산하므로 Temp 저장값과 다를 수 있습니다.")

    at = R.text("AT")
    try:
        floor = num(R.raw("AU"))
    except Bad:
        floor = None
    au_text = R.text("AU")
    refix = "Y"
    if so:
        refix = "N"
        if at and at != "일반":
            R.note("warn", "AT", f"상하향 조정(AT열)이 '{at}'이지만 Temp의 SO 계산처럼 행사가 조정을 반영하지 않았습니다.")
    elif at == "일반" or "공모" in at or (R.has("AU") and floor is None):
        refix = "N"
    elif not floor or floor <= 0:
        refix = "N"
        if at:
            R.note("warn", "AU", f"상하향 조정(AT열)은 '{at}'인데 Refix최소(AU열)가 비어 있어 리픽싱 없이 계산했습니다. Temp 결과와 다를 수 있습니다.")
    elif not at:
        R.note("warn", "AT", "상하향 조정(AT열)이 비어 있고 Refix최소(AU열)는 숫자입니다. '하'(하향만)로 보고 리픽싱을 반영했습니다.")
    if "공모" in at and not so:
        R.note("warn", "AT", f"상하향 조정(AT열)이 '{at}'입니다. Temp와 같이 리픽싱(Refix효과)을 반영하지 않았습니다(Input!Q18). "
                             "공모가에 따라 전환가가 바뀌는 조건(AU열)은 이 계산에 들어 있지 않으니 따로 확인하세요.")

    av, aw, ax = (None, None, None) if so else (R.date("AV"), R.date("AW"), R.date("AX"))
    if av is None:
        av = max([x for x in (ax, aw) if x], default=None) if "RCPS" in kind.upper() else ax
    put_end = R.date("AY")
    if av and not put_end:
        R.note("warn", "AY", "Put말일(AY열)이 비어 있어 만기일까지로 보고 계산했습니다. Temp 결과와 다를 수 있습니다.")
    tbl = [R.num(c, "r") for c in PT_COLS]
    if av and not any(tbl):
        R.note("info", "BK", "Put_Table(BK~CN열)이 비어 있어 Temp처럼 Put 금액을 step 수 기준 (1+YTP)^(step÷연간step)으로 계산했습니다.")
    for c, v in zip(PT_COLS, tbl):
        if v is not None and v > 5:
            R.err(c, "Put_Table 값이 5를 넘습니다. 원금 대비 비율(예: 1.0824)이어야 합니다")
    if any(R.has(c) for c in CT_COLS) and not so:
        R.note("info", "CO", "Call_Table(CO~DR열)은 Temp와 같이 쓰지 않았습니다. Call 금액은 YTC로 계산합니다.")

    cst, cend = (None, None) if so else (R.date("BC"), R.date("BD"))
    h = R.rate("BH", 1.0)
    if cst and h is None:
        R.note("warn", "BH", "Call한도(BH열)가 비어 있어 100%로 계산했습니다 (Temp 입력 안내: 한도 비율이 없으면 100%).")
    cv_on_call = "N" if R.text("BI") == "선순위" else "Y"
    conv_start, conv_end = R.date("AQ"), R.date("AR")
    if so:
        for c, v in (("AQ", conv_start), ("AR", conv_end)):
            if v is None and not any(e["cell"] == c for e in R.errors):
                R.err(c, "비어 있습니다 (주식선택권의 행사기간)")
        if conv_end and val and conv_end <= val:
            R.err("AR", "행사 종료일이 평가기준일(G열)과 같거나 그보다 이릅니다")
        elif conv_end and mat and conv_end > mat:
            R.err("AR", "행사 종료일이 만기일(AG열)보다 늦습니다")
        elif conv_start and conv_end and conv_start > conv_end:
            R.err("AQ", "행사 시작일이 행사 종료일(AR열)보다 늦습니다")
        R.note("info", "AN", "주식선택권(SO)은 행사가 고정(Temp X유형 '주식'), 행사기간 안에서만 조기행사, Rf 할인, 배당수익률 0%(Temp Input!K21 기본값)로 계산했습니다.")
    elif not conv_end:
        R.note("warn", "AR", "전환말일(AR열)이 비어 있어 만기일까지 전환할 수 있다고 보고 계산했습니다. Temp 결과와 다를 수 있습니다.")

    rf, rd = [R.curve(c) for c in RF_COLS], [R.curve(c) for c in RD_COLS]
    for label, first, xs in (("Rf 곡선(DV~EK열)", "DV", rf), ("Rd 곡선(EM~EZ열)", "EM", rd)):
        got = [x for x in xs if x is not None]
        if so and first == "EM" and not got:
            xs[:] = [0.0] * len(xs)
        elif not got and not any(e["cell"] in (RF_COLS if first == "DV" else RD_COLS) for e in R.errors):
            R.err(first, f"{label}이 비어 있습니다")
        elif len(got) == 1:
            xs[:] = [got[0]] * len(xs)
            R.note("info", first, f"{label}에 값이 하나뿐이라 모든 만기에 같은 금리를 썼습니다.")
    allr = [x for x in rf + rd if x is not None]
    if allr and max(allr) <= 1.0:
        rf, rd = [x * 100 if x is not None else None for x in rf], [x * 100 if x is not None else None for x in rd]
        R.note("warn", "DV", "금리 곡선 값이 모두 1 이하라 소수(0.025 = 2.5%)로 보고 100을 곱해 읽었습니다.")

    if code["refix"] and code["refix"] != refix:
        R.note("warn", "AA", f"기타코드의 Refix효과({code['refix']})와 지금 입력(상하향 조정·Refix최소)으로 본 값({refix})이 다릅니다. 지금 입력대로 계산했습니다.")
    if code["cv"] and code["cv"] != cv_on_call and cst:
        R.note("warn", "AA", f"기타코드의 전환onCall({code['cv']})과 Call순위(BI열)로 본 값({cv_on_call})이 다릅니다. Call순위대로 계산했습니다.")

    p = dict(
        val_date=val, issue_date=issue, maturity=mat, face=unit,
        coupon=R.rate("AH", 1.0) or 0, coupon_freq=R.freq("AK") or 1,
        ytm=R.rate("AJ", 1.0) or 0, ytm_comp=R.text("AL") or "연복리", redem_ratio=R.num("AM", "r"),
        conv_price=conv_price, conv_start=conv_start or issue, conv_end=conv_end,
        put_start=av, put_end=put_end, put_freq=R.freq("BB") or 12, put_table=tbl if any(tbl) else None,
        ytp=R.rate("AZ", 1.0) or 0, ytp_comp=R.text("BA") or "연복리",
        call_start=cst, call_end=cend, call_freq=R.freq("BG") or 12,
        ytc=R.rate("BE", 1.0) or 0, ytc_comp=R.text("BF") or "연복리", call_rank=R.text("BI") or "선순위",
        call_ratio=(h if h is not None else 1.0) if cst else 0.0, cv_on_call=cv_on_call,
        first_conv_price=R.num("AO") or conv_price,
        refix_type=(at or "하") if refix == "Y" else "일반", refix_floor=floor if refix == "Y" else None,
        refix_freq=R.freq("AS") or 12, refix_start=R.date("AP"),
        S=S, sigma=sigma, steps_per_year=code["steps"], put_every_step=code["put1"] == "Y",
        rf_curve=rf, rd_curve=rd,
    )
    steps = code["steps"]
    refix_show = f"Y,{at}" if refix == "Y" else "N"
    x = {
        "name": name, "company": company, "kind": kind, "round": R.text("F"), "appraiser": R.text("I"), "so": so,
        "total": tot, "unit": unit, "per_share": per_share, "scale": scale,
        "call_net": code["call_net"], "hoeje": code["hoeje"], "put1": code["put1"], "refix": refix,
        "cond": {
            "val_date": val.isoformat() if val else None, "issue_date": issue.isoformat() if issue else None,
            "maturity": mat.isoformat() if mat else None, "total": tot, "grade": R.text("DU"),
            "steps": int(steps) if float(steps).is_integer() else steps, "refix": refix_show, "S": S, "sigma": sigma,
            "conv_price": conv_price, "cv_on_call": cv_on_call, "put1": code["put1"], "hoeje": code["hoeje"],
            "call_net": code["call_net"], "ver": 3,
            "code": f"{steps:g}{refix_show}{cv_on_call}{code['put1']}{code['hoeje']}{code['call_net']}",
        },
        "company_values": {k: amt(c) for k, c in _COMPANY},
        "saved": {k: amt(c) for k, c in _SAVED},
        "saved_exact": all(R.exact(c) or scale == 1.0 for _, c in _SAVED if R.has(c)),
        "row_code": code_text, "row_ver": ver,
        "eq": au_text == "일반" or at == "일반" or code["hoeje"] == "Y",
        "third": R.text("BJ").upper() == "Y",
    }
    return p, x


def _lines(per, x):
    """표의 줄 — 권당/주당(R열) · FV(S = R × 발행권수) · 회사(T) · 차이(U = S − T) · 발행가대비(V = U ÷ 발행총액)."""
    tot, count = x["total"], x["total"] / x["unit"]
    co = dict(x["company_values"])
    if co["전체가치"] is None and any(co[k] is not None for k in ("일반사채", "Put", "전환권")):
        co["전체가치"] = sum(co[k] or 0.0 for k in ("일반사채", "Put", "전환권"))
    has_co = any(v is not None for v in co.values())
    co["Put+전환권"] = (co["Put"] or 0.0) + (co["전환권"] or 0.0) if (co["Put"] is not None or co["전환권"] is not None) else None
    per = dict(per)
    per["Put+전환권"] = per["Put"] + per["전환권"]
    cls = {
        "전체가치": ("", "자산"), "일반사채": ("상각부채", ""), "Put": ("FV부채", ""),
        "전환권": ("자본가능" if x["eq"] else "FV부채", ""),
        "Call": ("별도FV자산", "별도부채") if x["third"] else ("FV부채", ""),
        "Put+전환권": ("FV부채", ""),
    }
    out = {}
    for k, u in per.items():
        fv = u * count
        diff = fv - (co[k] or 0.0) if has_co else None
        out[k] = {"unit": u, "fv": fv, "co": co[k] if has_co else None, "diff": diff,
                  "ratio": diff / tot if has_co else None, "issuer": cls[k][0], "investor": cls[k][1]}
    return out, has_co


def tables(d):
    """리뷰 표 두 가지를 칸 격자로 — 화면·표 복사·엑셀 받기·시험이 같은 격자를 쓴다. 칸 = [값, 종류].
    종류: h 이름표 · t 글자 · t2 두 칸을 차지하는 글자 · d 날짜 · n 정수 · mil 원 값을 백만 단위로 · milw 같은 값에 '백만'을 붙여 ·
          p1 % 소수 1자리 · p2 % 소수 2자리. 화면·복사·엑셀 모두 음수는 괄호, 0은 '-'로 보여 준다(리뷰 보고서 양식)."""
    c, L = d["cond"], d["lines"]
    head = [[h, "h"] for h in ("구분", d["unit_label"], "FV(백만)", "회사(백만)", "차이(백만)", "발행가대비", "발행회사", "투자자")]

    def row(k):
        v = L[k]
        return [[k, "h"], [v["unit"], "n"], [v["fv"], "mil"], [v["co"], "mil"], [v["diff"], "mil"], [v["ratio"], "p1"],
                [v["issuer"], "t"], [v["investor"], "t"]]

    labels = ["평가일", "잔여발행총액", "신용등급", "연Step", "Refix효과", "주가", "변동성(연)", "현조정행사가격"]
    values = [[c["val_date"], "d"], [c["total"], "milw"], [c["grade"], "t"], [c["steps"], "n"], [c["refix"], "t"], [c["S"], "n"],
              [c["sigma"], "p2"], [c["conv_price"], "n"]]
    split = [
        [[f"[{d['company']}]", "t"]],
        [[d["name"], "t"]],
        [[x, "h"] for x in labels],
        values,
        [],
        head,
        row("전체가치"), row("일반사채"), row("Put"), row("전환권"), row("Call"),
    ]
    merged = [
        [[d["name"], "t2"], ["발행일", "h"], [c["issue_date"], "d"], ["만기일", "h"], [c["maturity"], "d"],
         ["평가사", "h"], [d["appraiser"], "t"]],
        [[x, "h"] for x in labels],
        values,
        [],
        head,
        row("전체가치"), row("일반사채"), row("Put+전환권"), row("Call"),
    ]
    return {"split": split, "merged": merged}


def _show(kind, v):
    if kind == "d":
        return v.isoformat()
    if kind == "p":
        return f"{v * 100:.4f}".rstrip("0").rstrip(".") + "%"
    if kind == "m":
        return f"{v:,.0f}원"
    if kind in ("n", "c", "r"):
        return f"{v:,.6f}".rstrip("0").rstrip(".") if isinstance(v, float) else str(v)
    return str(v)


def _price(p, x):
    """행 한 건의 권당·주당 값 → (전체가치·일반사채·Put·전환권·Call, 안내 정보). 주식선택권은 전체가치 하나만 있다."""
    if not x["so"]:
        res = engine.value(p)
        return res["result"], res["info"]
    v, info = engine.so_lattice(p)
    return {"전체가치": v, "일반사채": 0.0, "Put": 0.0, "전환권": 0.0, "Call": 0.0}, info


def deal(cells, paste_notes=()):
    """한 줄을 평가해 화면에 줄 결과로. 실패해도 예외를 던지지 않는다."""
    R = Row(cells)
    out = {"ok": False, "name": "", "errors": R.errors, "notices": R.notes}
    for n in paste_notes:
        R.notes.append({"level": "info", "cell": None, "text": n})
    try:
        p, x = build(R)
        out["name"] = x["name"]
        if R.errors:
            return out
        t0 = time.perf_counter()
        try:
            r, info = _price(p, x)
        except ValueError as ex:
            R.errors.append({"cell": None, "head": None, "text": str(ex)})
            return out
        ms = (time.perf_counter() - t0) * 1000
        per = {"전체가치": r["전체가치"] - r["Call"] if x["call_net"] == "Y" else r["전체가치"],
               "일반사채": r["일반사채"], "Put": r["Put"], "전환권": r["전환권"], "Call": r["Call"]}
        lines, has_co = _lines(per, x)
        if not has_co:
            R.note("info", "N", "회사(평가사) 값(N~R열)이 비어 있어 회사·차이·발행가대비 칸은 비워 두었습니다.")
        out.update(ok=True, so=x["so"], company=x["company"], kind=x["kind"], round=x["round"], appraiser=x["appraiser"], cond=x["cond"],
                   unit_label="FV(주당)" if x["per_share"] else "FV(권당)", unit=x["unit"], count=x["total"] / x["unit"],
                   lines=lines, ms=round(ms), steps=info.get("N"), refix_on=bool(info.get("refix")),
                   put_dates=info.get("put_dates"), call_dates=info.get("call_dates"), redem_ratio=info.get("redem_ratio"))
        if x["row_code"] and re.sub(r"\s+", "", x["row_code"]).upper() != x["cond"]["code"].upper():
            R.note("info", "AA", f"행의 기타코드({x['row_code']})와 이 화면이 계산에 쓴 값({x['cond']['code']})이 다릅니다.")
        saved = x["saved"]
        cmp_rows = []
        for k in _ITEMS:
            s = saved[k]
            if s is None:
                continue
            ours = lines[k]["fv"]
            cmp_rows.append({"name": k, "ours": ours, "temp": s, "diff": ours - s, "pct": (ours - s) / s if s else None,
                             "same": _mround(ours) == _mround(s), "look": LOOK_SO if x["so"] else LOOK[k]})
        out["temp"] = {"has": bool(cmp_rows), "rows": cmp_rows, "exact": x["saved_exact"],
                       "same": bool(cmp_rows) and all(c["same"] for c in cmp_rows)}
        out["tables"] = tables(out)
        out["inputs"] = [{"cell": c, "head": HEAD_OF[c], "value": _show(*R.used[c])} for c in COLS if c in R.used]
    except Exception as ex:
        R.errors.append({"cell": None, "head": None, "text": f"계산하지 못했습니다 ({type(ex).__name__}). 입력 칸 값을 확인해 주세요."})
        out["ok"] = False
    return out


def run(body):
    """POST /api/paste — {"rows": [[칸, …], …]} → {"deals": [줄 결과, …], "header": 머리글 줄 여부, "skipped": 넘겨 버린 줄 수}"""
    t0 = time.perf_counter()
    try:
        rows, header, notes = split_rows((body or {}).get("rows"))
    except Bad as ex:
        return {"deals": [], "error": ex.why, "header": False, "skipped": 0, "ms": 0}
    deals = [deal(r, notes) for r in rows[:MAX_DEALS]]
    return {"deals": deals, "header": header, "skipped": max(0, len(rows) - MAX_DEALS), "ms": round((time.perf_counter() - t0) * 1000)}


SOLVE_TOL = 1e-11
SOLVE_EXACT = 0.5
SOLVE_MAX = 90
_NO_DS = "비어 있거나 0입니다"


class _Budget(Exception):
    """엔진을 부르는 횟수 한도를 넘었다."""


def _unit_total(p, x, S):
    """주가 S에서의 권당·주당 전체가치 — 리뷰 표의 전체가치와 같은 값(Call 미차감이 Y면 Call을 뺀 값)."""
    r = engine.value(dict(p, S=S))["result"]
    return r["전체가치"] - r["Call"] if x["call_net"] == "Y" else r["전체가치"]


def _brent(f, a, fa, b, fb, xtol, ftol):
    """부호가 다른 두 점 사이에서 f = 0인 곳 (Brent 방법). → (주가, 그때 f). 계단이 있으면 계단 바로 옆(두 쪽 가운데 f가 0에 가까운 쪽)에서 멈춘다."""
    if abs(fa) < abs(fb):
        a, fa, b, fb = b, fb, a, fa
    c, fc, d, bis = a, fa, a, True
    while abs(fb) > ftol and abs(b - a) > xtol:
        if fa != fc and fb != fc:
            s = a * fb * fc / ((fa - fb) * (fa - fc)) + b * fa * fc / ((fb - fa) * (fb - fc)) + c * fa * fb / ((fc - fa) * (fc - fb))
        else:
            s = b - fb * (b - a) / (fb - fa)
        lo, hi = sorted(((3 * a + b) / 4, b))
        if (not lo < s < hi or abs(s - b) >= abs((b - c) if bis else (c - d)) / 2
                or abs((b - c) if bis else (c - d)) < xtol):
            s, bis = (a + b) / 2, True
        else:
            bis = False
        fs = f(s)
        d, c, fc = c, b, fb
        if fa * fs < 0:
            b, fb = s, fs
        else:
            a, fa = s, fs
        if abs(fa) < abs(fb):
            a, fa, b, fb = b, fb, a, fa
    return b, fb


def _search(f, s0, K, unit):
    """f(주가) = 권당·주당 전체가치 − 발행액. s0에서 시작해 f = 0인 주가를 찾는다.
    → {"S", "f", "f0"(s0에서의 f), "why"}. why: None 찾음 · "floor" 주가를 0 가까이 낮춰도 전체가치가 더 큼 · "high" 주가를 올려도 닿지 않음"""
    ftol, xtol = SOLVE_TOL * unit, max(K * 1e-12, 1e-9)
    f0 = f(s0)
    if abs(f0) <= ftol:
        return {"S": s0, "f": f0, "f0": f0, "why": None}
    if f0 < 0:
        a, fa, b = s0, f0, s0 * 2
        for _ in range(40):
            fb = f(b)
            if fb >= 0:
                break
            a, fa, b = b, fb, b * 2
        else:
            return {"S": None, "f": fb, "f0": f0, "why": "high"}
    else:
        b, fb, a = s0, f0, s0 / 2
        for _ in range(8):
            fa = f(a)
            if fa <= 0:
                break
            b, fb, a = a, fa, a / 2
        else:
            a = min(a, K * 1e-6)
            fa = f(a)
            if fa > 0:
                return {"S": None, "f": fa, "f0": f0, "why": "floor"}
    S, fS = _brent(f, a, fa, b, fb, xtol, ftol)
    return {"S": S, "f": fS, "f0": f0, "why": None}


def solve_deal(cells, paste_notes=()):
    """한 줄의 주가 역산. 실패해도 예외를 던지지 않는다.
    → {"ok", "name", "cond", "total", "unit", "pasted"(넣은 주가), "solved"(찾은 주가), "won"(원 단위로 반올림한 주가), "flags", …}
    pasted·solved·won = {"S": 주가, "fv": 그 주가의 전체가치(원), "diff": 전체가치 − 발행총액(원)}"""
    R = Row(cells)
    out = {"ok": False, "name": "", "errors": R.errors, "notices": R.notes, "flags": []}
    for n in paste_notes:
        R.notes.append({"level": "info", "cell": None, "text": n})
    try:
        p, x = build(R)
        out["name"] = x["name"]
        if x["so"]:
            R.errors[:] = [{"cell": "E", "head": HEAD_OF["E"], "text": "주식선택권(SO) 행은 역산하지 않습니다. 발행 때 주고받은 가격이 없어 전체가치를 발행총액에 맞출 수 없습니다"}]
            return out
        had_s = bool(p.get("S") and p["S"] > 0)
        if not had_s:
            R.errors[:] = [e for e in R.errors if not (e["cell"] == "DS" and e["text"].endswith(_NO_DS))]
        if R.errors:
            return out
        unit, K, tot = x["unit"], p["conv_price"], x["total"]
        count = tot / unit
        calls = [0]

        def f(S):
            if calls[0] >= SOLVE_MAX:
                raise _Budget
            calls[0] += 1
            return _unit_total(p, x, S) - unit

        def at(S, fS):
            return {"S": S, "fv": (fS + unit) * count, "diff": fS * count}

        t0 = time.perf_counter()
        out.update(company=x["company"], kind=x["kind"], round=x["round"], cond=x["cond"], total=tot, unit=unit, count=count,
                   unit_label="주당" if x["per_share"] else "권당")
        try:
            got = _search(f, p["S"] if had_s else K, K, unit)
            out["pasted"] = at(p["S"], got["f0"]) if had_s else None
            if got["why"]:
                out["why"], out["limit"] = got["why"], at(None, got["f"])
                R.errors.append({"cell": None, "head": None, "text": (
                    "주가를 0에 가깝게 낮춰도 전체가치가 발행총액보다 큽니다. 이 행의 조건에서는 전체가치 = 발행총액이 되는 주가가 없습니다 — "
                    "일반사채와 Put만으로 발행총액을 넘으니 Rd 곡선(EM~EZ열)·신용등급(DU열)·YTP(AZ열)·Put초일(AV열)을 확인해 주세요."
                    if got["why"] == "floor" else
                    "주가를 크게 올려도 전체가치가 발행총액에 닿지 않습니다. 현조정행사가격(AN열)과 발행총액 칸을 확인해 주세요.")})
                return out
            S, fS = got["S"], got["f"]
            w = float(engine.round_half_up(S, 0))
            fw = f(w) if w > 0 else None
            par = abs(fS + unit - S * unit / K) <= 1e-9 * unit
            if par and abs(S - K) <= 0.01:
                fk = fw if w == K else f(K)
                if abs(fk) <= SOLVE_TOL * unit:
                    S, fS = K, fk
        except _Budget:
            R.errors.append({"cell": None, "head": None, "text": f"계산 {SOLVE_MAX}번 안에 주가를 찾지 못했습니다. 입력 칸 값을 확인해 주세요."})
            return out
        except ValueError as ex:
            R.errors.append({"cell": None, "head": None, "text": str(ex)})
            return out
        solved = at(S, fS)
        exact = abs(solved["diff"]) <= SOLVE_EXACT
        out.update(ok=True, solved=solved, won=at(w, fw) if fw is not None else None, parity=par, exact=exact,
                   calls=calls[0], ms=round((time.perf_counter() - t0) * 1000))
        if not had_s:
            out["flags"].append("넣은 주가 없음")
            R.note("info", "DS", "주가(DS열)가 비어 있어 현조정행사가격(AN열)에서 찾기 시작했습니다. 찾은 주가는 시작한 값과 상관없습니다.")
        if p["val_date"] != p["issue_date"]:
            out["flags"].append("평가기준일 ≠ 발행일")
            R.note("warn", "G", "평가기준일(G열)이 발행일(AF열)과 다릅니다. 역산은 이 행의 평가기준일에 전체가치 = 발행총액이 되는 주가를 찾은 것입니다. "
                                "발행일의 주가를 찾으려면 평가기준일이 발행일인 행을 붙여 넣어 주세요.")
        if par:
            out["flags"].append("전체가치 = 전환가치")
            R.note("info", "DS", "찾은 주가에서 전체가치가 전환가치(주가 ÷ 현조정행사가격 × 발행액)와 같습니다 — 바로 전환하는 것이 유리한 경우라 "
                                 "주가가 현조정행사가격과 같게 나옵니다.")
        if not exact:
            out["flags"].append("정확히 같아지는 주가 없음")
            R.note("info", "DS", "이 주가 둘레에서 전체가치가 작은 계단으로 바뀌어 발행총액과 정확히 같아지는 주가가 없습니다(이항격자 계산에서 생기는 모양). "
                                 "계단 바로 옆의 주가를 적었고, 그 주가에서 남은 차이는 비고 칸에 있습니다.")
    except Exception as ex:
        R.errors.append({"cell": None, "head": None, "text": f"역산하지 못했습니다 ({type(ex).__name__}). 입력 칸 값을 확인해 주세요."})
        out["ok"] = False
    return out


def solve(body):
    """POST /api/paste/solve — {"rows": [[칸, …], …], "index": i} → {"n": 건수, "index": i, "deal": i번째 건의 역산 결과}.
    화면은 한 건씩 불러 진행을 보여 준다(10년짜리 한 건에 계산 열 번 안팎). "index"가 없으면 {"deals": [모든 건]}."""
    try:
        rows, header, notes = split_rows((body or {}).get("rows"))
    except Bad as ex:
        return {"deals": [], "n": 0, "error": ex.why, "header": False, "skipped": 0}
    rows, skipped = rows[:MAX_DEALS], max(0, len(rows) - MAX_DEALS)
    base = {"n": len(rows), "header": header, "skipped": skipped}
    idx = (body or {}).get("index")
    if idx is None:
        return dict(base, deals=[solve_deal(r, notes) for r in rows])
    try:
        i = int(idx)
    except (TypeError, ValueError):
        i = -1
    if not 0 <= i < len(rows):
        return dict(base, index=i, deal=None, error="역산할 건이 없습니다. 먼저 행을 붙여 넣어 주세요.")
    return dict(base, index=i, deal=solve_deal(rows[i], notes))


_FMT = {"n": '#,##0_);[Red](#,##0);"-"_)', "mil": '#,##0,,_);[Red](#,##0,,);"-"_)', "milw": '#,##0,,"백만"',
        "p1": '0.0%_);[Red](0.0%);"-"_)', "p2": "0.00%", "d": "yyyy-mm-dd"}
_CAUTION = "* 하기 재계산 금액을 회사에 회람하는 것은 독립성 훼손위협이 되니 유의하시기 바랍니다."
_SPAN = {"t2": 2}


def _width(grid):
    return max(sum(_SPAN.get(k, 1) for _, k in line) for line in grid)


def _groups(done):
    """회사 → 상품·회차 → 평가기준일 순으로 묶는다(처음 나온 순서). 같은 회차의 평가기준일이 여럿이면 옆으로 나란히 놓는다."""
    comps = {}
    for d in done:
        comps.setdefault(d["company"], {}).setdefault((d["kind"], d["round"]), []).append(d)
    for groups in comps.values():
        for ds in groups.values():
            ds.sort(key=lambda d: d["cond"]["val_date"] or "")
    return comps


def group_label(kind, rnd):
    """리뷰 보고서의 묶음 제목 — 회차 + 상품 (예: 5RCPS)."""
    return "* " + re.sub(r"\s*회차?$", "", (rnd or "").strip()) + (kind or "")


def _report(ws, key, done):
    """리뷰 보고서 양식 한 장: 제목 띠 → 평가사 → 유의 문구 → 회차 묶음마다 평가기준일별 표를 왼쪽·오른쪽에 나란히."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    face = "맑은 고딕"
    thin, thick = Side(style="thin", color="7F7F7F"), Side(style="medium", color="000000")
    navy, grey, lab = PatternFill("solid", fgColor="1F3864"), PatternFill("solid", fgColor="F2F2F2"), PatternFill("solid", fgColor="D9D9D9")
    W = _width(done[0]["tables"][key])
    left, right = 2, 2 + W + 1
    last = right + W - 1

    def band(r, text, fill, font):
        for c in range(1, last + 1):
            ws.cell(r, c).fill = fill
        ws.cell(r, 2, text).font = font

    def block(r0, c0, grid):
        for ri, line in enumerate(grid):
            boxed = len(line) > 2
            first = line[0][0] if line else None
            ci = c0
            for v, kind in line:
                span = _SPAN.get(kind, 1)
                if kind == "" and (v is None or v == ""):
                    ci += span
                    continue
                if kind == "d" and v:
                    v = dt.date.fromisoformat(v)
                c = ws.cell(r0 + ri, ci, None if v == "" else v)
                c.font = Font(name=face, size=10, bold=(not boxed) or kind == "t2" or (kind == "h" and first == "전체가치" and v == first))
                if kind in _FMT:
                    c.number_format = _FMT[kind]
                if boxed:
                    for k in range(span):
                        ws.cell(r0 + ri, ci + k).border = Border(left=thin, right=thin, top=thick if first == "구분" else thin,
                                                                 bottom=thick if first == "Call" else thin)
                    c.alignment = Alignment(horizontal="right" if kind in ("n", "mil", "p1") else "center", vertical="center", shrink_to_fit=kind == "h")
                    if kind == "h" and first == "전체가치" and v == first:
                        c.fill = lab
                    if span > 1:
                        ws.merge_cells(start_row=r0 + ri, start_column=ci, end_row=r0 + ri, end_column=ci + span - 1)
                ci += span

    r = 1
    for company, groups in _groups(done).items():
        raters = list(dict.fromkeys(d["appraiser"] for ds in groups.values() for d in ds if d["appraiser"]))
        band(r, f"[{company}] 발행 복합금융상품 평가 Review", navy, Font(name=face, size=11, bold=True, color="FFFFFF"))
        band(r + 1, "-평가사 : " + ", ".join(raters), grey, Font(name=face, size=10))
        ws.cell(r + 3, 2, _CAUTION).font = Font(name=face, size=10, bold=True, color="FF0000")
        r += 5
        for (kind, rnd), ds in groups.items():
            band(r, group_label(kind, rnd), grey, Font(name=face, size=10, bold=True))
            r += 2
            for k in range(0, len(ds), 2):
                rows = 0
                for j, d in enumerate(ds[k:k + 2]):
                    c0 = left if j == 0 else right
                    ws.cell(r, c0, f"*평가기준일({d['cond']['val_date']})").font = Font(name=face, size=10, bold=True)
                    block(r + 1, c0, d["tables"][key])
                    rows = max(rows, len(d["tables"][key]))
                r += 1 + rows + 2
        r += 1
    ws.cell(r, 2, "참고 추정치입니다. 확정은 Temp에서 합니다. 금액 칸에는 원 단위 값이 들어 있고 백만 단위로 보여 줍니다.").font = Font(name=face, size=9, color="737B8A")
    ws.column_dimensions["A"].width = 2.5
    for c in range(2, last + 1):
        ws.column_dimensions[col_name(c)].width = 2.5 if c == right - 1 else 11
    ws.sheet_view.showGridLines = False


def xlsx(body):
    """POST /api/paste/xlsx — 리뷰 보고서 양식의 새 엑셀 파일. 시트 두 장(① 따로 · ② 합침), 화면에서 고른 형식의 시트가 먼저 열린다."""
    from openpyxl import Workbook

    done = [d for d in run(body)["deals"] if d.get("ok")]
    if not done:
        raise ValueError("엑셀로 받을 표가 없습니다. 먼저 행을 붙여 넣어 계산해 주세요.")
    wb = Workbook()
    for si, (key, title) in enumerate((("split", "① Put·전환권 따로"), ("merged", "② Put+전환권 합침"))):
        ws = wb.active if si == 0 else wb.create_sheet()
        ws.title = title
        _report(ws, key, done)
    if (body or {}).get("fmt") == "merged":
        wb.active = 1
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue(), f"리뷰표_{len(done)}건_{dt.datetime.now():%y%m%d_%H%M%S}.xlsx"


RAS_COLS = ("U", "V", "W", "X", "Y", "Z", "AA")
_RAS_ITEMS = ("전체가치", "일반사채", "Put", "전환권", "Call")
_KEEP = "원래 값 그대로 (이 화면에서 계산하지 못한 줄)"
_LOST = "빈칸 — 원래 값을 읽지 못했으니 이 줄은 빼고 붙이세요"


def _ras_line(cells, done):
    """한 줄 → (U~AA 값 일곱, 비고). done = 화면이 계산한 줄이면 {"fv": [다섯 값], "code": 기타코드}, 아니면 None(행에 있던 값을 그대로 돌려준다)."""
    if done:
        return [*done["fv"], 3, done["code"]], ""
    R, out, lost = Row(cells), [], False
    for c in RAS_COLS:
        t, n = cells.get(c, ("", None))
        if c in ("Z", "AA"):
            v = n if n is not None else (R.num(c) if c == "Z" and _NUM.match(t) else t or None)
            out.append(int(v) if isinstance(v, float) and v.is_integer() else v)
            continue
        v = R.num(c) if t or n is not None else None
        if v and not R.exact(c) and abs(v) < 1e6:
            v, lost = None, True
        out.append(v)
    if lost or R.errors:
        return [None] * len(RAS_COLS), _LOST
    return out, _KEEP if any(v is not None for v in out) else ""


def ras_xlsx(body):
    """POST /api/paste/ras — {"rows": …, "deals": [화면이 이미 계산한 줄 결과 {"fv", "code"} 또는 null, …]} → Temp DW U~AA열에 되붙일 엑셀.
    줄 순서·빈 줄 자리는 붙여 넣은 그대로다. deals를 주지 않으면 여기서 계산한다. 다른 칸(수식)을 덮지 않게 일곱 칸만 준다."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    none = "RAS 추정치 엑셀로 받을 건이 없습니다. 먼저 행을 붙여 넣어 계산해 주세요."
    body = body or {}
    try:
        rows, _, _, where = _split(body.get("rows"))
    except (Bad, TypeError):
        raise ValueError(none) from None
    got = body.get("deals")
    if got is None:
        got = [{"fv": [d["lines"][k]["fv"] for k in _RAS_ITEMS], "code": d["cond"]["code"]} if d.get("ok") else None for d in run(body)["deals"]]
    try:
        if len(got) != min(len(rows), MAX_DEALS):
            raise ValueError
        got = [d and {"fv": [float(v) for v in d["fv"]], "code": str(d["code"])[:20]} for d in got]
        if any(d and len(d["fv"]) != len(_RAS_ITEMS) for d in got):
            raise ValueError
    except (KeyError, TypeError, ValueError):
        raise ValueError("화면의 계산 결과와 붙여 넣은 줄이 맞지 않습니다. [계산]을 다시 누른 뒤 받아 주세요.") from None
    if not any(got):
        raise ValueError(none)

    face, thin = "맑은 고딕", Side(style="thin", color="7F7F7F")
    line = Border(left=thin, right=thin, top=thin, bottom=thin)
    head, soft = PatternFill("solid", fgColor="1F3864"), PatternFill("solid", fgColor="F2F2F2")
    wb = Workbook()
    ws = wb.active
    ws.title = "RAS추정치"
    ws["A1"] = "RAS추정치 — Temp DW 시트 U~AA열에 붙일 값"
    ws["A1"].font = Font(name=face, size=12, bold=True)
    ws["A2"] = (f"C6부터 I{5 + where[len(got) - 1] + 1}까지 복사해, Temp DW 시트에서 웹에 붙였던 첫 건의 U열에 '값 붙여넣기'를 합니다. "
                "줄 순서는 웹에 붙인 순서와 같습니다. 필터로 걸렀거나 떨어진 줄을 골라 복사했으면 명칭을 보고 줄마다 붙입니다.")
    ws["A3"] = "웹 화면이 계산한 값입니다(원 단위, 백만 단위로 보임). Temp와 백만 원 단위까지 맞춘 계산이라 원 단위는 Temp와 다를 수 있습니다."
    ws["A2"].font = Font(name=face, size=10)
    ws["A3"].font = Font(name=face, size=9, color="737B8A")
    labels = ["명칭", "평가기준일", *(HEAD_OF[c] for c in RAS_COLS), "비고"]
    for c, (col, lab) in enumerate(zip(["A", "G", *RAS_COLS, ""], labels), 1):
        a, b = ws.cell(4, c, f"{col}열" if col else None), ws.cell(5, c, lab)
        a.font = Font(name=face, size=9, color="737B8A")
        b.font, b.fill = Font(name=face, size=10, bold=True, color="FFFFFF"), head
        a.alignment = b.alignment = Alignment(horizontal="center", vertical="center")
        b.border = line
    for cells, at, done in zip(rows, where, got):
        R = Row(cells)
        vals, memo = _ras_line(cells, done)
        for c, v in enumerate([R.text("A") or None, R.date("G"), *vals, memo or None], 1):
            k = ws.cell(6 + at, c, v)
            k.font, k.border = Font(name=face, size=10), line
            if c == 2:
                k.number_format = "yyyy-mm-dd"
            if 3 <= c <= 7:
                k.number_format = _FMT["mil"]
            k.alignment = Alignment(horizontal="left" if c in (1, 10) else "right" if 3 <= c <= 7 else "center", vertical="center")
            if memo:
                k.fill = soft
    for c, w in zip("ABCDEFGHIJ", (46, 13, 13, 13, 13, 13, 13, 10, 13, 48)):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "C6"
    ws.sheet_view.showGridLines = False
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue(), f"RAS추정치_{sum(1 for d in got if d)}건_{dt.datetime.now():%y%m%d_%H%M%S}.xlsx"


def calc(body):
    """POST /api/paste/calc — {"rows": …, "index": i} → i번째 건의 이항격자 계산 과정 엑셀(calcbook).
    붙여넣기 계산은 1권·1주 기준이지만, 이 파일은 탭 ①과 같이 잔여총액 전체를 넣어 만든다(격자는 1권·1주, 전체 = × 발행권수)."""
    none = "계산 과정 엑셀을 만들 건이 없습니다. 먼저 행을 붙여 넣어 계산해 주세요."
    try:
        rows, _, _ = split_rows((body or {}).get("rows"))
        i = int((body or {}).get("index") or 0)
    except (Bad, TypeError, ValueError):
        raise ValueError(none) from None
    if not 0 <= i < min(len(rows), MAX_DEALS):
        raise ValueError(none)
    try:
        R = Row(rows[i])
        p, x = build(R)
    except Exception as ex:
        raise ValueError(f"계산 과정 엑셀을 만들지 못했습니다 ({type(ex).__name__}).") from None
    if R.errors:
        raise ValueError("이 줄에는 읽지 못한 칸이 있어 계산 과정 엑셀을 만들 수 없습니다. 화면의 알림을 먼저 확인해 주세요.")
    if x["so"]:
        raise ValueError("주식선택권(SO) 건은 계산 과정 엑셀을 만들지 않습니다. Backdata 엑셀(SO·S 격자)을 받아 주세요.")
    if x["per_share"] != ("CPS" in x["kind"].upper()):
        raise ValueError("명칭에 SO·Call·Put 글자가 든 건은 계산 과정 엑셀을 만들지 않습니다 (주당 기준은 RCPS·CPS만).")
    p = dict(p, face=x["total"])
    st = {"meta": {"company": x["company"], "kind": x["kind"], "bd_tm": x["round"]}, "fields": {"잔여총액": {"value": x["total"]}}}
    try:
        data = calcbook.calc_xlsx(st, p, engine.value(p))
    except ValueError:
        raise
    except Exception as ex:
        raise ValueError(f"계산 과정 엑셀을 만들지 못했습니다 ({type(ex).__name__}).") from None
    tag = re.sub(r"[^0-9A-Za-z가-힣]", "", x["kind"] + x["round"])[:20]
    return data, f"계산과정_{tag}_{p['val_date']:%y%m%d}_{dt.datetime.now():%y%m%d_%H%M%S}.xlsx"
