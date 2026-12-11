"""매출 3-way 대사 (⑰ 탭) — 매출 원장·보조부·송장·출하·주문 목록을 맞대어 합계 차이, 수량·단가·금액이 다른 건, 짝 없는 건을 찾는다.

넣는 것 (엑셀 .xlsx·.xlsm·CSV·TXT, 한 줄에 한 품목 — 다섯 가운데 있는 것만 넣고, 있는 것끼리만 맞댄다):
  원장   매출 계정 원장이나 분개장 — 일자·전표번호·계정·거래처·차변·대변(또는 금액)
  보조부 판매 시스템의 매출 명세(거래처별 매출 보조부) — 일자·번호·거래처·품목·수량·단가·금액
  송장   세금계산서·매출 송장 목록 — 작성일자·송장(승인)번호·거래처·품목·수량·단가·공급가액·주문번호·출하번호
  출하   출하(출고·납품) 목록 — 출하일·출하번호·주문번호·거래처·품목·수량
  주문   수주(주문) 목록 — 주문일·주문번호·거래처·품목·수량·단가·금액
하는 일:
  1 합계 대사 — 원장 ↔ 보조부(보조부가 없으면 송장), 보조부 ↔ 송장: 전체·달마다·거래처마다 합계와 차이 (ISA 500 문단 9)
  2 짝짓기 — 출하 ↔ 송장, 주문 ↔ 출하, 주문 ↔ 송장을 참조 번호로 짝짓고 수량·단가·금액·거래처·날짜 순서를 맞대 본다.
    출하 ↔ 송장은 참조 번호가 없으면 거래처·품목·수량이 같고 날짜가 N일 안인 줄끼리 짝짓는다 (N은 화면에서 고침, 0이면 하지 않음)
  3 짝 없는 건 — 출하 없는 송장, 송장 없는 출하, 출하 없는 주문, 주문 없는 송장
  4 줄 안 계산 — 수량 × 단가가 금액과 다른 줄 (보조부·송장·주문)
추정 금지: 필요한 열이 없으면 그 검사는 '못 봄'으로 두고, 빈 칸을 다른 값으로 채우지 않는다. 차이로 볼 금액·날짜 폭은 화면에 보이고 고칠 수 있다.
고객 파일은 이 PC(웹은 브라우저) 메모리에서만 읽고 저장하지 않는다 — 파일·결과는 최근 2개만 두고, 대시보드를 끄면 사라진다.
"""
import datetime as dt
import itertools
import json
import re
import time
from collections import Counter, OrderedDict, defaultdict
from urllib.parse import quote

import jet
import xlw

JSON, XLSX = jet.JSON, jet.XLSX
CHECKED = "2026-12-11"
ISA_SRC = ("ISA 240·330·500 — IAASB 2013 핸드북 원문으로 대조. 감사기준서는 ISA를 옮긴 것이라 문단 번호를 그대로 적음(국문 문단 표기는 대조하지 못함). "
           "ISA 240 개정판(2026년 12월 15일 이후 시작하는 회계연도의 감사부터 — IAASB)과 ISA 330·500 개정안(공개초안)은 반영하지 않음.")
KEEP = 2
MAX_LINES = 500_000
SHOW = 400
XLSX_ROWS = 200_000
_FILES = OrderedDict()
_LAST = OrderedDict()

SLOTS = OrderedDict([("gl", "원장"), ("sub", "보조부"), ("inv", "송장"), ("ship", "출하"), ("ord", "주문")])
SLOT_SAY = OrderedDict([
    ("gl", "매출 계정 원장이나 분개장 — 계정별 원장 내보내기"),
    ("sub", "판매 시스템의 매출 명세 · 거래처별 매출 보조부"),
    ("inv", "세금계산서 목록(홈택스 내려받기) · 매출 송장 목록"),
    ("ship", "출하 · 출고 · 납품 목록"),
    ("ord", "수주 · 주문 목록"),
])
ROLE_NAME = OrderedDict([("date", "일자"), ("no", "번호"), ("acct", "계정"), ("cust", "거래처"), ("item", "품목"), ("qty", "수량"),
                         ("price", "단가"), ("amt", "금액"), ("dr", "차변"), ("cr", "대변"), ("oref", "주문번호"), ("sref", "출하번호")])
ROLES = {
    "gl": ["date", "no", "acct", "cust", "dr", "cr", "amt"],
    "sub": ["date", "no", "cust", "item", "qty", "price", "amt"],
    "inv": ["date", "no", "cust", "item", "qty", "price", "amt", "oref", "sref"],
    "ship": ["date", "no", "cust", "item", "qty", "amt", "oref"],
    "ord": ["date", "no", "cust", "item", "qty", "price", "amt"],
}
_CUST = ["거래처", "거래처명", "거래처상호", "고객", "고객명", "고객사", "매출처", "매출처명", "상호", "상호명", "공급받는자", "공급받는자상호",
         "납품처", "출하처", "주문처", "거래선", "업체", "업체명", "customer", "customername", "buyer"]
_ITEM = ["품목", "품목명", "품명", "품목코드", "품번", "제품", "제품명", "제품코드", "상품", "상품명", "상품코드", "자재", "자재코드",
         "item", "itemcode", "itemname", "product"]
_QTY = ["수량", "품목수량", "출하수량", "출고수량", "납품수량", "주문수량", "수주수량", "판매수량", "매출수량", "qty", "quantity"]
_PRICE = ["단가", "품목단가", "판매단가", "주문단가", "수주단가", "unitprice", "price"]
_AMT = ["공급가액", "품목공급가액", "금액", "공급금액", "매출액", "매출금액", "판매금액", "주문금액", "수주금액", "출하금액", "출고금액",
        "amount", "netamount"]
_OREF = ["주문번호", "수주번호", "주문no", "수주no", "발주번호", "orderno", "salesorder", "salesorderno"]
_SREF = ["출하번호", "출고번호", "납품번호", "출하지시번호", "출하no", "출고no", "deliveryno", "shipmentno"]
_SYN = {
    "gl": {"date": ["전표일자", "회계일자", "기표일자", "전기일", "전기일자", "일자", "날짜", "거래일자", "date", "postingdate"],
           "no": ["전표번호", "전표no", "번호", "문서번호", "documentno", "voucherno"],
           "acct": ["계정과목", "계정과목명", "계정명", "계정", "과목", "account", "accountname"],
           "cust": _CUST, "dr": ["차변", "차변금액", "debit"], "cr": ["대변", "대변금액", "credit"], "amt": ["금액", "amount"]},
    "sub": {"date": ["매출일", "매출일자", "판매일", "판매일자", "일자", "날짜", "거래일", "거래일자", "전표일자", "date"],
            "no": ["매출번호", "전표번호", "송장번호", "승인번호", "번호", "문서번호", "invoiceno"],
            "cust": _CUST, "item": _ITEM, "qty": _QTY, "price": _PRICE, "amt": _AMT},
    "inv": {"date": ["작성일자", "작성일", "발행일", "발행일자", "매출일", "매출일자", "송장일", "송장일자", "일자", "날짜", "거래일자",
                     "invoicedate", "date"],
            "no": ["송장번호", "승인번호", "세금계산서번호", "계산서번호", "인보이스번호", "매출번호", "번호", "invoiceno"],
            "cust": _CUST, "item": _ITEM, "qty": _QTY, "price": _PRICE, "amt": _AMT, "oref": _OREF, "sref": _SREF},
    "ship": {"date": ["출하일", "출하일자", "출고일", "출고일자", "납품일", "납품일자", "배송일", "배송일자", "일자", "날짜", "shipdate",
                      "deliverydate", "date"],
             "no": _SREF + ["번호"], "cust": _CUST, "item": _ITEM, "qty": _QTY, "amt": _AMT, "oref": _OREF},
    "ord": {"date": ["주문일", "주문일자", "수주일", "수주일자", "일자", "날짜", "orderdate", "date"],
            "no": ["주문번호", "수주번호", "주문no", "수주no", "번호", "orderno", "salesorderno"],
            "cust": _CUST, "item": _ITEM, "qty": _QTY, "price": _PRICE, "amt": _AMT},
}
SYN = {s: OrderedDict((r, [jet._norm(w) for w in ws]) for r, ws in sorted(d.items(), key=lambda kv: ROLES[s].index(kv[0])))
       for s, d in _SYN.items()}

DEFAULTS = dict(start="", end="", tol=1.0, days=7, accts=None)
REV_YES = re.compile(r"매출|공사수익|용역수익|분양수익|영업수익|판매수익")
REV_NO = re.compile(r"매출채권|외상매출|매출원가|매출총|미수|선수|이연|부가|세액|대손|충당|계약자산|계약부채|원가")
TOTAL_HEAD = ("합계", "소계", "총계", "누계", "월계", "일계", "전월이월", "차월이월", "전기이월", "차기이월", "total", "subtotal")
CORP = re.compile(r"\(\s*주\s*\)|㈜|주식회사|\(\s*유\s*\)|유한책임회사|유한회사|\(\s*재\s*\)|재단법인|\(\s*사\s*\)|사단법인|"
                  r"\bco\b\.?|\bltd\b\.?|\binc\b\.?|\bcorp\b\.?|corporation|limited|company", re.I)

PAIRS = [("ship", "inv"), ("ord", "ship"), ("ord", "inv")]
SEV_NAME = OrderedDict([("bad", "차이"), ("warn", "살펴볼 것"), ("info", "참고"), ("ok", "일치")])
ST_NAME = {"ok": "일치", "bad": "차이", "warn": "살펴볼 것", "unseen": "못 봄"}
KIND = {
    ("ship", "inv"): dict(onlyB=("bad", "출하 없는 송장"), onlyA=("warn", "송장 없는 출하"), itemB=("bad", "출하에 없는 품목을 청구"),
                          itemA=("warn", "청구하지 않은 출하 품목"), qty_pos=("bad", "출하보다 많이 청구"), qty_neg=("warn", "출하보다 적게 청구"),
                          amt=("bad", "금액 다름"), price=("bad", "단가 다름"), cust=("bad", "거래처 다름"), early=("warn", "송장이 출하보다 먼저"),
                          nokeyB=("warn", "출하와 이을 번호가 빈 송장"), nokeyA=("info", "번호가 빈 출하")),
    ("ord", "ship"): dict(onlyB=("warn", "주문 없는 출하"), onlyA=("info", "출하 없는 주문"), itemB=("bad", "주문에 없는 품목을 출하"),
                          itemA=("info", "아직 출하하지 않은 주문 품목"), qty_pos=("bad", "주문보다 많이 출하"), qty_neg=("info", "주문보다 적게 출하"),
                          amt=("warn", "금액 다름"), price=("warn", "단가 다름"), cust=("bad", "거래처 다름"), early=("warn", "출하가 주문보다 먼저"),
                          nokeyB=("warn", "주문번호가 빈 출하"), nokeyA=("info", "번호가 빈 주문")),
    ("ord", "inv"): dict(onlyB=("warn", "주문 없는 송장"), onlyA=("info", "송장 없는 주문"), itemB=("bad", "주문에 없는 품목을 청구"),
                         itemA=("info", "아직 청구하지 않은 주문 품목"), qty_pos=("bad", "주문보다 많이 청구"), qty_neg=("info", "주문보다 적게 청구"),
                         amt=("bad", "금액 다름"), price=("bad", "주문 단가와 다름"), cust=("bad", "거래처 다름"), early=("warn", "송장이 주문보다 먼저"),
                         nokeyB=("warn", "주문번호가 빈 송장"), nokeyA=("info", "번호가 빈 주문")),
}
RANK = {"bad": 0, "warn": 1, "info": 2, "ok": 3}


def ckey(s):
    """거래처 이름 → 맞대는 열쇠: (주)·주식회사·Co., Ltd. 같은 꼬리와 띄어쓰기·문장부호를 뺀다."""
    return re.sub(r"[\s·ㆍ_\-/.,()\[\]&']", "", CORP.sub("", str(s or ""))).lower()


def ikey(s):
    return re.sub(r"\s+", "", str(s or "")).lower()


def nkey(s):
    """문서 번호 → 열쇠 (띄어쓰기만 빼고 대문자로 — 하이픈·앞 0은 그대로)."""
    return re.sub(r"\s+", "", str(s or "")).upper()


def _isrev(a):
    n = re.sub(r"\s+", "", str(a or ""))
    return bool(REV_YES.search(n)) and not REV_NO.search(n)


class Rec:
    __slots__ = ("ln", "date", "no", "cust", "ck", "item", "ik", "qty", "price", "amt", "oref", "sref", "acct", "val")


def _need(slot, m):
    if slot == "gl":
        return [] if any(k in m for k in ("amt", "dr", "cr")) else ["amt"]
    if slot == "ship":
        return [] if ("qty" in m or "amt" in m) else ["qty"]
    if slot == "sub":
        return [] if ("amt" in m or ("qty" in m and "price" in m)) else ["amt"]
    return [] if any(k in m for k in ("amt", "qty")) else ["amt"]


def _istotal(r, date):
    if date is not None:
        return False
    for v in r:
        t = jet._txt(v)
        if t:
            n = jet._norm(t)
            return n in jet.TOTALW or n.startswith(TOTAL_HEAD)
    return False


def read(slot, name, data, cmap=None, sheet=None):
    """파일 → (읽은 정보, 줄 목록). 꼭 있어야 할 열이 없으면 need만 채우고 줄은 비워 돌려준다."""
    sh, sheets, rows = jet._open(name, data, sheet or None)
    head = list(itertools.islice(rows, jet.HEAD_SCAN))
    hi, auto = jet._head(head, SYN[slot], 2)
    if hi is None:
        hi = next((i for i, r in enumerate(head) if sum(1 for v in r if jet._txt(v)) >= 2), None)
        if hi is None:
            raise ValueError(f"{SLOTS[slot]} 파일 {name}: 첫 {jet.HEAD_SCAN}줄에 글이 든 줄이 없습니다.")
        auto = {}
    heads = [jet._txt(v) for v in head[hi]]
    below = head[hi + 1:]
    if cmap:
        m = {r: int(j) for r, j in cmap.items() if r in ROLES[slot] and j not in (None, "", -1) and 0 <= int(j) < max(len(heads), 1)}
    else:
        m = dict(auto)
        j = m.get("cust")
        if j is not None:
            same = [k for k, h in enumerate(heads) if h and jet._norm(h) == jet._norm(heads[j]) and k not in m.values() or k == j]
            if len(same) > 1:
                kinds = lambda k: len({jet._txt(r[k]) for r in below if k < len(r) and jet._txt(r[k])})
                m["cust"] = max(same, key=lambda k: (kinds(k), -k))
    info = dict(slot=slot, sname=SLOTS[slot], name=name, sheet=sh, sheets=sheets, head_row=hi + 1, cols=jet._cols(heads, below), map=m,
                roles=[[r, ROLE_NAME[r]] for r in ROLES[slot]], need=_need(slot, m), n=0, total=0, noval=0, bad={}, range=None)
    if info["need"]:
        return info, []
    recs, bad = [], Counter()
    n = tot = noval = 0
    dmin = dmax = None

    def g(r, k):
        j = m.get(k)
        return r[j] if j is not None and j < len(r) else None

    for ln, r in enumerate(itertools.chain(below, rows), start=hi + 2):
        if not r or all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
            continue
        n += 1
        if n > MAX_LINES:
            raise ValueError(f"{SLOTS[slot]} 파일이 {MAX_LINES:,}줄을 넘습니다 — 기간을 나눠 넣어 주세요.")
        x = Rec()
        x.ln = ln
        x.date = jet._date(g(r, "date")) if "date" in m else None
        if _istotal(r, x.date):
            tot += 1
            continue
        if "date" in m and x.date is None and jet._txt(g(r, "date")):
            bad["date"] += 1
        x.no = nkey(jet._txt(g(r, "no"))) if "no" in m else ""
        x.cust = jet._txt(g(r, "cust")) if "cust" in m else ""
        x.ck = ckey(x.cust)
        x.item = jet._txt(g(r, "item")) if "item" in m else ""
        x.ik = ikey(x.item)
        x.oref = nkey(jet._txt(g(r, "oref"))) if "oref" in m else ""
        x.sref = nkey(jet._txt(g(r, "sref"))) if "sref" in m else ""
        x.acct = jet._txt(g(r, "acct")) if "acct" in m else ""
        nums = {}
        for k in ("qty", "price", "amt", "dr", "cr"):
            if k in m:
                v, b = jet._amt(g(r, k))
                if b:
                    bad[k] += 1
                nums[k] = v
            else:
                nums[k] = None
        x.qty, x.price, x.amt = nums["qty"], nums["price"], nums["amt"]
        if slot == "gl":
            if "dr" in m or "cr" in m:
                x.val = None if nums["dr"] is None and nums["cr"] is None else (nums["cr"] or 0.0) - (nums["dr"] or 0.0)
            else:
                x.val = x.amt
            if x.val is None:
                noval += 1
                continue
        else:
            x.val = None
            if x.qty is None and x.amt is None and x.price is None:
                noval += 1
                continue
        if x.date:
            dmin = x.date if dmin is None or x.date < dmin else dmin
            dmax = x.date if dmax is None or x.date > dmax else dmax
        recs.append(x)
    info.update(n=len(recs), total=tot, noval=noval, bad={ROLE_NAME[k]: v for k, v in bad.items()},
                range=[dmin.isoformat(), dmax.isoformat()] if dmin else None)
    return info, recs


def _valf(slot, info):
    m = info["map"]
    if slot == "gl":
        return lambda r: r.val, ("대변 − 차변" if ("dr" in m or "cr" in m) else "금액 열 (적힌 부호 그대로)")
    if "amt" in m:
        return lambda r: r.amt, ROLE_NAME["amt"] + " 열"
    if "qty" in m and "price" in m:
        return (lambda r: r.qty * r.price if r.qty is not None and r.price is not None else None), "수량 × 단가 (금액 열이 없음)"
    return None, ""


def _md(d):
    return d.strftime("%Y-%m") if d else "(날짜 없음)"


def total_pair(a, b, D, use, o):
    ia, ib = D[a][0], D[b][0]
    fa, wa = _valf(a, ia)
    fb, wb = _valf(b, ib)
    out = dict(code=f"{a}-{b}", a=a, b=b, name=f"{SLOTS[a]} ↔ {SLOTS[b]} 합계", how=[wa, wb])
    if not fa or not fb:
        miss = SLOTS[a] if not fa else SLOTS[b]
        return dict(out, seen=False, st="unseen", why=f"{miss}에 금액 열(또는 수량과 단가 열)이 없어 합계를 내지 못함")
    tol = o["tol"]
    has_m = "date" in ia["map"] and "date" in ib["map"]
    has_c = "cust" in ia["map"] and "cust" in ib["map"]
    tot, cnt, empty = [0.0, 0.0], [0, 0], [0, 0]
    months = defaultdict(lambda: [0.0, 0.0])
    custs = OrderedDict()
    rng = [[None, None], [None, None]]
    for side, slot, f in ((0, a, fa), (1, b, fb)):
        for r in use[slot]:
            v = f(r)
            if v is None:
                empty[side] += 1
                continue
            tot[side] += v
            cnt[side] += 1
            if r.date:
                lo, hi = rng[side]
                rng[side] = [r.date if lo is None or r.date < lo else lo, r.date if hi is None or r.date > hi else hi]
            if has_m:
                months[_md(r.date)][side] += v
            if has_c:
                c = custs.get(r.ck)
                if c is None:
                    c = custs[r.ck] = [r.cust or "(거래처 없음)", 0.0, 0.0]
                c[1 + side] += v
    diff = tot[1] - tot[0]
    say = []
    if empty[0] or empty[1]:
        say.append(" · ".join(f"{SLOTS[s]} {n:,}줄" for s, n in ((a, empty[0]), (b, empty[1])) if n) + " — 금액 칸이 비어 합계에서 뺌")
    r0, r1 = rng
    if r0[0] and r1[0] and (r0[0] != r1[0] or r0[1] != r1[1]) and not (o["start"] or o["end"]):
        say.append(f"두 파일의 기간이 다름 ({SLOTS[a]} {r0[0]}~{r0[1]} · {SLOTS[b]} {r1[0]}~{r1[1]}) — 위 '기간' 칸으로 맞춰 보세요")
    mrows = [dict(m=k, a=v[0], b=v[1], d=v[1] - v[0], bad=abs(v[1] - v[0]) >= tol) for k, v in sorted(months.items())] if has_m else None
    crows = None
    if has_c:
        crows = [dict(c=v[0], a=v[1], b=v[2], d=v[2] - v[1], bad=abs(v[2] - v[1]) >= tol) for v in custs.values()]
        crows.sort(key=lambda x: (not x["bad"], -abs(x["d"]), x["c"]))
    nb_m = sum(1 for x in mrows or [] if x["bad"])
    nb_c = sum(1 for x in crows or [] if x["bad"])
    st = "bad" if abs(diff) >= tol else ("warn" if nb_m or nb_c else "ok")
    return dict(out, seen=True, st=st, a_sum=tot[0], b_sum=tot[1], diff=diff, a_n=cnt[0], b_n=cnt[1], months=mrows, custs=crows,
                bad_m=nb_m, bad_c=nb_c, say=say,
                why_m=None if has_m else "한쪽에 일자 열이 없어 달마다 보지 못함", why_c=None if has_c else "한쪽에 거래처 열이 없어 거래처마다 보지 못함")


class Agg:
    __slots__ = ("n", "qty", "qn", "amt", "an", "prices", "dmin", "dmax", "cks", "custs", "lines", "nos")

    def __init__(self):
        self.n = self.qn = self.an = 0
        self.qty = self.amt = 0.0
        self.prices, self.cks, self.custs, self.lines, self.nos = set(), set(), [], [], []
        self.dmin = self.dmax = None

    def add(self, r):
        self.n += 1
        if r.qty is not None:
            self.qty += r.qty
            self.qn += 1
        if r.amt is not None:
            self.amt += r.amt
            self.an += 1
        if r.price is not None:
            self.prices.add(round(r.price, 4))
        if r.date:
            self.dmin = r.date if self.dmin is None or r.date < self.dmin else self.dmin
            self.dmax = r.date if self.dmax is None or r.date > self.dmax else self.dmax
        if r.ck:
            self.cks.add(r.ck)
            if len(self.custs) < 2 and r.cust not in self.custs:
                self.custs.append(r.cust)
        if len(self.lines) < 6:
            self.lines.append(r.ln)
        if r.no and r.no not in self.nos and len(self.nos) < 4:
            self.nos.append(r.no)
        return self

    def side(self):
        d = None
        if self.dmin:
            d = self.dmin.isoformat() if self.dmin == self.dmax else f"{self.dmin.isoformat()}~{self.dmax.isoformat()}"
        return dict(n=self.n, qty=self.qty if self.qn else None, amt=self.amt if self.an else None,
                    prices=sorted(self.prices)[:4], date=d, cust=" · ".join(self.custs), nos=self.nos, lines=self.lines)


def _keyer(a, b, D, use):
    """짝짓기 열쇠: (열쇠 이름, A 줄 → 열쇠, B 줄 → 열쇠) 또는 None."""
    ma, mb = D[a][0]["map"], D[b][0]["map"]
    if (a, b) == ("ship", "inv"):
        if "sref" in mb and "no" in ma:
            return "출하번호", (lambda r: r.no), (lambda r: r.sref)
        if "oref" in mb and "oref" in ma:
            return "주문번호", (lambda r: r.oref), (lambda r: r.oref)
        return None
    if (a, b) == ("ord", "ship"):
        return ("주문번호", (lambda r: r.no), (lambda r: r.oref)) if ("oref" in mb and "no" in ma) else None
    if (a, b) == ("ord", "inv"):
        if "oref" in mb and "no" in ma:
            return "주문번호", (lambda r: r.no), (lambda r: r.oref)
        if "sref" in mb and "no" in ma and "ship" in D and "no" in D["ship"][0]["map"] and "oref" in D["ship"][0]["map"]:
            s2o = {}
            for r in use["ship"]:
                if r.no and r.oref:
                    s2o.setdefault(r.no, r.oref)
            return "주문번호 (송장의 출하번호 → 출하 목록의 주문번호)", (lambda r: r.no), (lambda r: s2o.get(r.sref, ""))
    return None


def _cmp(K, ga, gb, tol, kinds):
    """짝지은 두 묶음 → kinds에 (종류, 값)을 더한다."""
    qd = None
    if ga.qn and gb.qn and abs(gb.qty - ga.qty) > 1e-6:
        qd = gb.qty - ga.qty
        kinds.append(("qty_pos" if qd > 0 else "qty_neg", qd))
    if ga.prices and gb.prices:
        off = sorted(p for p in gb.prices if not any(abs(p - q) < tol for q in ga.prices))
        if off:
            kinds.append(("price", off[:3]))
    if qd is None and ga.an and gb.an and abs(gb.amt - ga.amt) >= tol:
        kinds.append(("amt", gb.amt - ga.amt))
    if ga.cks and gb.cks and not (ga.cks & gb.cks):
        kinds.append(("cust", None))
    if ga.dmin and gb.dmin and gb.dmin < ga.dmin:
        kinds.append(("early", (ga.dmin - gb.dmin).days))


def _row(pc, K, rid, key, item, ga, gb, kinds):
    sev = min((K[k][0] for k, _ in kinds), key=RANK.get, default="ok")
    say = []
    for k, v in kinds:
        t = K[k][1]
        if k in ("qty_pos", "qty_neg"):
            t += f" (수량 {v:+,.6g})"
        elif k == "amt":
            t += f" ({v:+,.0f})"
        elif k == "price":
            t += " (" + " · ".join(f"{p:,.6g}" for p in v) + ")"
        elif k == "early":
            t += f" ({v}일)"
        say.append(t)
    amt = max(abs(ga.amt) if ga and ga.an else 0, abs(gb.amt) if gb and gb.an else 0)
    return dict(id=f"{pc}:{rid}", key=key, item=item, sev=sev, kinds=[k for k, _ in kinds], say=" · ".join(say) or "일치",
                a=ga.side() if ga else None, b=gb.side() if gb else None, big=amt)


def match_pair(a, b, D, use, o):
    K = KIND[(a, b)]
    pc = f"{a}-{b}"
    out = dict(code=pc, a=a, b=b, name=f"{SLOTS[a]} ↔ {SLOTS[b]}")
    A, B = use[a], use[b]
    ma, mb = D[a][0]["map"], D[b][0]["map"]
    tol = o["tol"]
    ky = _keyer(a, b, D, use)
    rows, notes = [], []
    if ky is None:
        near = (a, b) == ("ship", "inv") and o["days"] > 0 and all(k in ma and k in mb for k in ("cust", "qty", "date"))
        if not near:
            why = {("ship", "inv"): "송장에 출하번호·주문번호 열이 없고(출하에도 주문번호 열이 있어야 주문번호로 이음), "
                                    + ("날짜 폭이 0이라 참조 번호 없이 짝짓기도 하지 않음" if o["days"] <= 0 else
                                       "참조 번호 없이 짝지을 거래처·수량·일자 열도 양쪽에 다 있지 않음"),
                   ("ord", "ship"): "출하에 주문번호 열이 없거나 주문에 주문번호(번호) 열이 없음",
                   ("ord", "inv"): "송장에 주문번호 열이 없고, 송장의 출하번호를 출하 목록의 주문번호로 이을 수도 없음"}[(a, b)]
            return dict(out, seen=False, st="unseen", why=why)
        return _near(out, pc, K, A, B, ma, mb, o)
    kname, fa, fb = ky
    use_item = "item" in ma and "item" in mb
    ga_k, gb_k = defaultdict(list), defaultdict(list)
    nokA, nokB = [], []
    for r in A:
        k = fa(r)
        (ga_k[k].append(r) if k else nokA.append(r))
    for r in B:
        k = fb(r)
        (gb_k[k].append(r) if k else nokB.append(r))
    both = set(ga_k) & set(gb_k)
    if use_item and both:
        ia = {r.ik for k in both for r in ga_k[k] if r.ik}
        ib = {r.ik for k in both for r in gb_k[k] if r.ik}
        if not (ia & ib):
            use_item = False
            notes.append("짝지은 번호 안의 품목 값이 두 파일에서 하나도 겹치지 않아 품목은 맞대지 않고 번호로만 묶음 — 한쪽이 품목 코드, "
                         "다른 쪽이 품목 이름이면 열 맞추기에서 같은 종류를 골라 주세요")
    for k in sorted(set(ga_k) | set(gb_k)):
        la, lb = ga_k.get(k), gb_k.get(k)
        if la and lb and use_item:
            ia, ib = defaultdict(Agg), defaultdict(Agg)
            for r in la:
                ia[r.ik].add(r)
            for r in lb:
                ib[r.ik].add(r)
            for it in sorted(set(ia) | set(ib)):
                xa, xb = ia.get(it), ib.get(it)
                name = next((r.item for r in (la if xa else lb) if r.ik == it), "")
                kinds = []
                if xa and xb:
                    _cmp(K, xa, xb, tol, kinds)
                else:
                    kinds.append(("itemA" if xa else "itemB", None))
                rows.append(_row(pc, K, f"{k}|{it}", k, name, xa, xb, kinds))
        else:
            xa = Agg() if la else None
            xb = Agg() if lb else None
            for r in la or []:
                xa.add(r)
            for r in lb or []:
                xb.add(r)
            kinds = []
            if xa and xb:
                _cmp(K, xa, xb, tol, kinds)
            else:
                kinds.append(("onlyA" if xa else "onlyB", None))
            rows.append(_row(pc, K, k, k, "", xa, xb, kinds))
    for side, lst, code in ((0, nokA, "nokeyA"), (1, nokB, "nokeyB")):
        by = OrderedDict()
        for r in lst:
            by.setdefault(r.no or f"#{r.ln}", []).append(r)
        for no, rs in by.items():
            g = Agg()
            for r in rs:
                g.add(r)
            rows.append(_row(pc, K, f"{code}:{no}", "", "", g if side == 0 else None, g if side == 1 else None, [(code, None)]))
    return _finish(out, rows, f"{kname}" + (" + 품목" if use_item else ""), notes)


def _near(out, pc, K, A, B, ma, mb, o):
    """참조 번호 없이: 거래처·(품목)·수량이 같고 날짜 차이가 N일 안인 출하 줄과 송장 줄을 하나씩 짝짓는다 (가까운 날짜 먼저)."""
    use_item = "item" in ma and "item" in mb
    if use_item and not ({r.ik for r in A if r.ik} & {r.ik for r in B if r.ik}):
        use_item = False
    days, tol = o["days"], o["tol"]
    bucket = defaultdict(list)
    nokA, nokB = [], []
    for r in A:
        if r.ck and r.qty is not None and r.date:
            bucket[(r.ck, r.ik if use_item else "", round(r.qty, 6))].append(r)
        else:
            nokA.append(r)
    used, rows = set(), []
    for r in sorted(B, key=lambda x: (x.date or dt.date.max, x.ln)):
        if not (r.ck and r.qty is not None and r.date):
            nokB.append(r)
            continue
        best = None
        for x in bucket.get((r.ck, r.ik if use_item else "", round(r.qty, 6)), ()):
            if id(x) in used:
                continue
            gap = abs((r.date - x.date).days)
            if gap <= days and (best is None or (gap, x.date, x.ln) < best[0]):
                best = ((gap, x.date, x.ln), x)
        xb = Agg().add(r)
        if best is None:
            rows.append(_row(pc, K, f"b{r.ln}", r.no, r.item, None, xb, [("onlyB", None)]))
            continue
        x = best[1]
        used.add(id(x))
        xa = Agg().add(x)
        kinds = []
        _cmp(K, xa, xb, tol, kinds)
        rows.append(_row(pc, K, f"a{x.ln}-b{r.ln}", r.no or x.no, r.item or x.item, xa, xb, kinds))
    for lst in bucket.values():
        for x in lst:
            if id(x) not in used:
                rows.append(_row(pc, K, f"a{x.ln}", x.no, x.item, Agg().add(x), None, [("onlyA", None)]))
    for side, lst in ((0, nokA), (1, nokB)):
        for r in lst:
            g = Agg().add(r)
            code = "nokeyA" if side == 0 else "nokeyB"
            rows.append(_row(pc, K, f"{code}:{r.ln}", r.no, r.item, g if side == 0 else None, g if side == 1 else None, [(code, None)]))
    note = (f"참조 번호 열이 없어 거래처·{'품목·' if use_item else ''}수량이 같고 날짜 차이가 {days}일 안인 줄끼리 하나씩 짝지음 — "
            "같은 조건의 줄이 여럿이면 날짜가 가까운 것부터라 실제 짝과 다를 수 있음")
    return _finish(out, rows, f"참조 번호 없음 — 거래처·{'품목·' if use_item else ''}수량·날짜 {days}일 안", [note], near=True)


def _finish(out, rows, kname, notes, near=False):
    rows.sort(key=lambda x: (RANK[x["sev"]], -x["big"], str(x["key"]), str(x["item"])))
    cnt = Counter(x["sev"] for x in rows)
    kc = Counter(k for x in rows for k in x["kinds"])
    st = "bad" if cnt["bad"] else ("warn" if cnt["warn"] else "ok")
    return dict(out, seen=True, st=st, key=kname, near=near, notes=notes, rows=rows, n=len(rows),
                count={k: cnt.get(k, 0) for k in SEV_NAME}, kinds=dict(kc))


def arith(D, use, o):
    out = []
    for s in ("sub", "inv", "ord"):
        if s not in D:
            continue
        m = D[s][0]["map"]
        if not all(k in m for k in ("qty", "price", "amt")):
            out.append(dict(slot=s, name=SLOTS[s], seen=False, why="수량·단가·금액 열이 다 있지 않음"))
            continue
        bad = []
        n = 0
        for r in use[s]:
            if r.qty is None or r.price is None or r.amt is None:
                continue
            n += 1
            d = r.amt - r.qty * r.price
            if abs(d) >= o["tol"]:
                bad.append(dict(id=f"ar:{s}:{r.ln}", ln=r.ln, date=r.date.isoformat() if r.date else "", no=r.no, cust=r.cust, item=r.item,
                                qty=r.qty, price=r.price, amt=r.amt, calc=r.qty * r.price, d=d))
        bad.sort(key=lambda x: -abs(x["d"]))
        out.append(dict(slot=s, name=SLOTS[s], seen=True, n=n, bad=bad, st="bad" if bad else "ok"))
    return out


def _opts(x):
    o = dict(DEFAULTS)
    x = x or {}
    for k in ("start", "end"):
        v = str(x.get(k) or "").strip()
        if v:
            d = jet._date(v)
            if d is None:
                raise ValueError("기간은 2025-01-01처럼 넣어 주세요.")
            o[k] = d.isoformat()
    if o["start"] and o["end"] and o["start"] > o["end"]:
        raise ValueError("기간 시작이 끝보다 뒤입니다.")
    try:
        o["tol"] = float(x.get("tol", DEFAULTS["tol"]) if x.get("tol") not in (None, "") else DEFAULTS["tol"])
        o["days"] = int(float(x.get("days", DEFAULTS["days"]) if x.get("days") not in (None, "") else DEFAULTS["days"]))
    except (TypeError, ValueError):
        raise ValueError("차이로 볼 금액과 날짜 폭은 숫자로 넣어 주세요.") from None
    if not 0 <= o["tol"] <= 1e12:
        raise ValueError("차이로 볼 금액은 0 이상으로 넣어 주세요.")
    if not 0 <= o["days"] <= 90:
        raise ValueError("날짜 폭은 0~90일로 넣어 주세요.")
    if x.get("accts") is not None:
        o["accts"] = [str(a) for a in list(x.get("accts"))[:2000]]
    return o


def analyze(D, o):
    s0 = dt.date.fromisoformat(o["start"]) if o["start"] else None
    s1 = dt.date.fromisoformat(o["end"]) if o["end"] else None
    use, say = {}, []
    for s, (info, recs) in D.items():
        if s0 or s1:
            keep, nod = [], 0
            for r in recs:
                if r.date is None:
                    nod += 1
                elif not ((s0 and r.date < s0) or (s1 and r.date > s1)):
                    keep.append(r)
            if nod:
                say.append(f"{SLOTS[s]}: 날짜가 없어 기간을 가리지 못한 {nod:,}줄은 뺌")
            use[s] = keep
        else:
            use[s] = recs
    accts = None
    if "gl" in D:
        if "acct" in D["gl"][0]["map"]:
            sums = OrderedDict()
            for r in use["gl"]:
                v = sums.setdefault(r.acct or "(계정 없음)", [0.0, 0])
                v[0] += r.val
                v[1] += 1
            chosen = set(o["accts"]) if o["accts"] is not None else {a for a in sums if _isrev(a)}
            accts = [dict(name=a, net=v[0], n=v[1], on=a in chosen, auto=_isrev(a))
                     for a, v in sorted(sums.items(), key=lambda kv: (not _isrev(kv[0]), -abs(kv[1][0]), kv[0]))][:400]
            use["gl"] = [r for r in use["gl"] if (r.acct or "(계정 없음)") in chosen]
            if not chosen:
                say.append("원장: 매출로 볼 계정을 고르지 않았습니다 — 아래 '원장에서 매출로 본 계정'에서 골라 주세요")
        else:
            say.append("원장: 계정 열이 없어 모든 줄을 매출로 봄 — 매출 계정 원장만 넣어 주세요")
    for s, (info, _) in D.items():
        if info["total"]:
            say.append(f"{SLOTS[s]}: 합계·소계 줄 {info['total']:,}개를 뺌")
        for k, v in info["bad"].items():
            say.append(f"{SLOTS[s]}: {k} 칸 {v:,}곳을 읽지 못해 빈 칸으로 둠")
    totals = []
    if "gl" in D and ("sub" in D or "inv" in D):
        totals.append(total_pair("gl", "sub" if "sub" in D else "inv", D, use, o))
    if "sub" in D and "inv" in D:
        totals.append(total_pair("sub", "inv", D, use, o))
    pairs = [match_pair(a, b, D, use, o) for a, b in PAIRS if a in D and b in D]
    ar = arith(D, use, o)
    checks = []
    for t in totals:
        checks.append(dict(k=t["code"], name=t["name"], st=t["st"], say=t["why"] if not t["seen"] else
                           ("차이 0" if abs(t["diff"]) < 0.5 else f"차이 {t['diff']:+,.0f}") + (f" · 다른 달 {t['bad_m']}" if t["bad_m"] else "") + (f" · 다른 거래처 {t['bad_c']}" if t["bad_c"] else "")))
    for p in pairs:
        if not p["seen"]:
            checks.append(dict(k=p["code"], name=p["name"], st="unseen", say=p["why"]))
            continue
        c = p["count"]
        checks.append(dict(k=p["code"], name=p["name"], st=p["st"], say=" · ".join(f"{SEV_NAME[k]} {c[k]:,}" for k in SEV_NAME if c[k]) or "줄 없음"))
    for x in ar:
        checks.append(dict(k=f"ar-{x['slot']}", name=f"줄 안 계산 — {x['name']}", st=x.get("st", "unseen"),
                           say=x["why"] if not x["seen"] else (f"수량×단가와 다른 줄 {len(x['bad']):,} / {x['n']:,}" if x["bad"] else f"{x['n']:,}줄 모두 맞음")))
    if not totals and not pairs:
        say.append("맞댈 짝이 없습니다 — 원장과 보조부(또는 송장), 또는 송장·출하·주문 가운데 둘을 넣어 주세요")
    return dict(accts=accts, totals=totals, pairs=pairs, arith=ar, checks=checks, say=say,
                used={s: len(v) for s, v in use.items()})


def run(st):
    t0 = time.time()
    o = _opts(st.get("opts"))
    fid = str(st.get("id") or "")
    files = st.get("files")
    if files:
        F = OrderedDict()
        for s in SLOTS:
            f = files.get(s) if isinstance(files, dict) else None
            if f:
                F[s] = dict(name=str(f.get("name") or SLOTS[s]), data=jet._b64(f.get("b64")), cache=None)
        if not F:
            raise ValueError("파일을 하나 이상 넣어 주세요.")
        fid = f"{int(time.time() * 1000):x}"
        _FILES[fid] = F
        while len(_FILES) > KEEP:
            _FILES.popitem(last=False)
    else:
        F = _FILES.get(fid)
        if F is None:
            raise ValueError("넣은 파일이 메모리에 없습니다 — 파일을 다시 넣어 주세요 (대시보드를 다시 켜면 지워집니다).")
    maps = st.get("maps") or {}
    sheets = st.get("sheets") or {}
    D, infos = OrderedDict(), []
    for s, f in F.items():
        sig = json.dumps([maps.get(s), sheets.get(s)], sort_keys=True, default=str)
        if f["cache"] and f["cache"][0] == sig:
            info, recs = f["cache"][1]
        else:
            info, recs = read(s, f["name"], f["data"], maps.get(s) or None, sheets.get(s) or None)
            f["cache"] = (sig, (info, recs)) if not info["need"] else None
        infos.append(info)
        if not info["need"]:
            D[s] = (info, recs)
    base = dict(id=fid, files=infos, opts=o, made=dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    need = [i for i in infos if i["need"]]
    if need:
        base["need"] = [dict(slot=i["slot"], roles=[ROLE_NAME[r] for r in i["need"]]) for i in need]
        base["say"] = [f"{i['sname']} 파일에서 " + " · ".join(ROLE_NAME[r] for r in i["need"]) + " 열을 찾지 못했습니다 — 아래 열 맞추기에서 골라 주세요"
                       for i in need]
        return base
    if len(D) < 2:
        raise ValueError("맞댈 파일이 둘 이상 있어야 합니다 — 원장·보조부·송장·출하·주문 가운데 두 가지 이상을 넣어 주세요.")
    R = analyze(D, o)
    rid = f"{fid}-{int(time.time() * 1000) % 100000:x}"
    full = dict(base, **R)
    _LAST[rid] = full
    while len(_LAST) > KEEP:
        _LAST.popitem(last=False)
    show = dict(base, **R, id=fid, rid=rid, sec=round(time.time() - t0, 1))
    show["pairs"] = []
    for p in R["pairs"]:
        if p["seen"]:
            rows = [x for x in p["rows"] if x["sev"] != "ok"]
            p = dict(p, rows=rows[:SHOW], more=max(0, len(rows) - SHOW))
        show["pairs"].append(p)
    show["arith"] = [dict(x, bad=x["bad"][:SHOW], more=max(0, len(x["bad"]) - SHOW)) if x.get("seen") else x for x in R["arith"]]
    return show


def criteria():
    return dict(
        checks=[
            dict(name="원장 ↔ 보조부 합계", what="원장의 매출(고른 매출 계정의 대변 − 차변) 합계와 보조부 금액 합계 — 전체·달마다·거래처마다. 보조부가 없으면 송장과 맞댐",
                 key="달은 일자 열, 거래처는 이름에서 (주)·주식회사·Co., Ltd. 같은 꼬리와 띄어쓰기를 뺀 것",
                 diff="차이가 '차이로 볼 금액' 이상이면 차이",
                 why="ISA 500 문단 9 — 회사가 만든 정보(보조부)를 증거로 쓰려면 그 정보가 정확하고 빠짐없는지에 대한 증거를 얻어야 함"),
            dict(name="보조부 ↔ 송장 합계", what="보조부 금액 합계와 송장(세금계산서) 공급가액 합계 — 전체·달마다·거래처마다",
                 key="위와 같음", diff="위와 같음", why="ISA 500 문단 9"),
            dict(name="출하 ↔ 송장", what="송장 줄을 출하에 짝지어 수량·금액·단가·거래처·날짜 순서를 맞댐",
                 key="송장의 출하번호 → 출하의 번호. 없으면 송장·출하의 주문번호끼리. 둘 다 없으면 거래처·품목·수량이 같고 날짜가 N일 안인 줄끼리(가까운 날짜부터). "
                     "두 파일에 품목 열이 있으면 번호 안에서 품목마다",
                 diff="출하 없는 송장 · 출하보다 많이 청구 · 출하에 없는 품목을 청구 · 거래처 다름 · 단가·금액 다름 = 차이 / 송장 없는 출하 · 출하보다 적게 청구 · "
                      "송장이 출하보다 먼저 = 살펴볼 것",
                 why="ISA 240 문단 26 — 수익 인식에는 부정 위험이 있다고 보고 어떤 수익·거래·경영진 주장에 그 위험이 있는지 평가해야 함. "
                     "ISA 330 문단 18 — 중요한 거래 유형마다 실증절차를 설계·수행해야 함"),
            dict(name="주문 ↔ 출하", what="출하 줄을 주문에 짝지어 수량·거래처·날짜 순서를 맞댐", key="출하의 주문번호 → 주문의 번호 (+ 품목)",
                 diff="주문보다 많이 출하 · 주문에 없는 품목을 출하 · 거래처 다름 = 차이 / 주문 없는 출하 · 출하가 주문보다 먼저 = 살펴볼 것 / "
                      "주문보다 적게 출하 · 출하 없는 주문 = 참고(아직 남은 주문)",
                 why="ISA 330 문단 18"),
            dict(name="주문 ↔ 송장", what="송장 줄을 주문에 짝지어 수량·단가·금액·거래처를 맞댐",
                 key="송장의 주문번호 → 주문의 번호. 송장에 주문번호가 없으면 송장의 출하번호를 출하 목록의 주문번호로 이어서 (+ 품목)",
                 diff="주문보다 많이 청구 · 주문 단가와 다름 · 금액 다름 · 거래처 다름 = 차이 / 주문 없는 송장 · 송장이 주문보다 먼저 = 살펴볼 것 / "
                      "주문보다 적게 청구 · 송장 없는 주문 = 참고",
                 why="ISA 240 문단 26 · ISA 330 문단 18"),
            dict(name="줄 안 계산", what="보조부·송장·주문의 줄마다 수량 × 단가와 금액", key="같은 줄", diff="차이가 '차이로 볼 금액' 이상", why="ISA 500 문단 9"),
        ],
        roles=[dict(slot=s, name=SLOTS[s], say=SLOT_SAY[s],
                    roles=[dict(role=ROLE_NAME[r], ex=" · ".join(_SYN[s][r][:6])) for r in ROLES[s]],
                    need={"gl": "금액(차변·대변 또는 금액)", "sub": "금액(또는 수량과 단가)", "inv": "금액이나 수량", "ship": "수량이나 금액", "ord": "금액이나 수량"}[s])
               for s in SLOTS],
        opts=[dict(name="기간", say="넣으면 일자가 그 안인 줄만 맞댐 (일자가 빈 줄은 뺌). 비우면 모든 줄"),
              dict(name="차이로 볼 금액", say=f"기본 {DEFAULTS['tol']:,.0f}원 — 이보다 작은 금액·단가 차이는 같다고 봄 (단수 차이). 수량은 조금이라도 다르면 차이"),
              dict(name="날짜 폭", say=f"기본 {DEFAULTS['days']}일 — 출하·송장에 참조 번호가 없을 때만 씀. 0이면 참조 번호 없이 짝짓지 않음")],
        sev=[dict(k=k, name=v) for k, v in SEV_NAME.items()],
        how="파일마다 첫 30줄에서 제목 줄을 찾아 열을 알아봄(위 표의 제목 낱말 — 띄어쓰기·괄호 속 글은 빼고 비교). 모르는 제목이면 '열 맞추기'에서 고름. "
            "날짜가 없고 글 칸 첫머리가 합계·소계·누계·이월인 줄은 합계 줄로 보고 뺌. 금액·수량은 쉼표·괄호(음수)·원 표시를 읽음. "
            "같은 번호(+ 품목)의 여러 줄은 더해서 맞댐 — 나눠 출하·나눠 청구한 것도 번호가 같으면 한 묶음.",
        acct="원장에 계정 열이 있으면 이름에 '매출'(매출채권·외상매출금·매출원가·미수·선수 등은 빼고)·공사수익·용역수익·분양수익·영업수익·판매수익이 든 계정을 "
             "매출로 봄 — 매출할인·에누리·환입도 들어감. 화면에서 계정을 고쳐 고를 수 있음",
        skip=["매출을 인식할 때가 맞는지(인도 조건·검수·기간 귀속) — 이 화면은 서류끼리 맞는지만 봄",
              "현금 회수(입금)·매출채권 잔액과의 대사, 부가가치세 신고서와의 대사",
              "반품·할인을 원래 거래에 잇기 (음수 줄은 같은 번호면 더해짐)",
              "외화 금액 환산 — 한 파일 안의 통화가 같다고 보지 않으니 원화 금액 열을 골라 주세요",
              "품목 코드와 품목 이름을 서로 잇기, 거래처 이름이 서로 다르게 적힌 것 잇기 (예: 약칭)",
              "PDF·스캔 서류 — 엑셀·CSV 목록만 읽음 (서류 한 장씩 보는 것은 ⑱ 증빙 대사)"],
        src=ISA_SRC, checked=CHECKED,
    )


def _side_vals(s):
    if not s:
        return ["", "", "", "", "", ""]
    return [", ".join(s["nos"]), s["date"] or "", s["cust"], s["qty"], s["amt"], " · ".join(f"{p:,.6g}" for p in s["prices"])]


def xlsx(rid, marks):
    R = _LAST.get(str(rid or ""))
    if not R:
        raise ValueError("결과가 메모리에 없습니다 — [대사하기]를 다시 눌러 주세요 (대시보드를 다시 켜거나 결과를 여러 번 새로 만들면 지워집니다).")
    marks = marks or {}
    o = R["opts"]
    bk = xlw.Book()
    s = bk.sheet("요약", widths=[28, 100])
    s.row(["매출 3-way 대사 — 원장·보조부·송장·출하·주문"], ["title"])
    s.blank()
    for k, v in (("만든 시각", R["made"]), ("만든 곳", "대시보드 ⑰ 매출 3-way 대사"),
                 ("기간", f"{o['start'] or '처음'} ~ {o['end'] or '끝'}" if (o["start"] or o["end"]) else "모든 줄"),
                 ("차이로 볼 금액", f"{o['tol']:,.6g}원"), ("날짜 폭", f"{o['days']}일 (참조 번호 없을 때만)")):
        s.row([k, v], ["b", ""])
    s.blank()
    s.head(["파일", "이름 · 시트 · 제목 줄 · 읽은 줄 · 기간"])
    for f in R["files"]:
        cols = " · ".join(f"{ROLE_NAME[r]}={next((c['head'] for c in f['cols'] if c['j'] == j), j)}" for r, j in f["map"].items())
        s.row([f["sname"], f"{f['name']}{' · ' + f['sheet'] if f['sheet'] else ''} · {f['head_row']}째 줄 · {f['n']:,}줄"
               + (f" · {f['range'][0]}~{f['range'][1]}" if f["range"] else "") + f" · 열: {cols}"], ["b", ""])
    s.blank()
    s.head(["검사", "결과"])
    for c in R["checks"]:
        s.row([c["name"], f"{ST_NAME.get(c['st'], c['st'])} · {c['say']}"], ["b", ""])
    for x in R["say"]:
        s.row(["알림", x], ["b", ""])
    if R.get("accts"):
        s.blank()
        s.head(["원장 계정", "순액 (대변 − 차변) · 줄 수 · 매출로 봄"])
        for a in R["accts"]:
            s.row([a["name"], f"{a['net']:,.0f} · {a['n']:,}줄 · {'○' if a['on'] else ''}"])

    s = bk.sheet("합계 대사", widths=[24, 30, 18, 18, 18, 8], freeze=1)
    s.head(["대사", "구분", "왼쪽", "오른쪽", "차이 (오른쪽 − 왼쪽)", "차이"])
    for t in R["totals"]:
        if not t["seen"]:
            s.row([t["name"], "못 봄 — " + t["why"]])
            continue
        s.row([t["name"], f"전체 ({SLOTS[t['a']]} · {SLOTS[t['b']]})", t["a_sum"], t["b_sum"], t["diff"], "○" if abs(t["diff"]) >= o["tol"] else ""],
              ["b", "", "num", "num", "num", ""])
        for x in t["months"] or []:
            s.row([t["name"], x["m"], x["a"], x["b"], x["d"], "○" if x["bad"] else ""], ["", "", "num", "num", "num", ""])
        for x in t["custs"] or []:
            s.row([t["name"], x["c"], x["a"], x["b"], x["d"], "○" if x["bad"] else ""], ["", "", "num", "num", "num", ""])
        for x in t["say"]:
            s.row([t["name"], "알림: " + x])

    s = bk.sheet("짝짓기", widths=[14, 10, 18, 22, 44, 16, 22, 18, 12, 16, 14, 16, 22, 18, 12, 16, 14, 8, 30], freeze=1, filt=True)
    s.head(["짝", "판정", "열쇠", "품목", "차이", "왼쪽 번호", "왼쪽 일자", "왼쪽 거래처", "왼쪽 수량", "왼쪽 금액", "왼쪽 단가",
            "오른쪽 번호", "오른쪽 일자", "오른쪽 거래처", "오른쪽 수량", "오른쪽 금액", "오른쪽 단가", "확인함", "메모"])
    nrow = 0
    for p in R["pairs"]:
        if not p["seen"]:
            s.row([p["name"], "못 봄", "", "", p["why"]])
            continue
        for x in p["rows"]:
            nrow += 1
            if nrow > XLSX_ROWS:
                break
            m = marks.get(x["id"]) or {}
            s.row([p["name"], SEV_NAME[x["sev"]], x["key"], x["item"], x["say"]] + _side_vals(x["a"]) + _side_vals(x["b"])
                  + ["○" if m.get("ok") else "", m.get("memo") or ""],
                  ["", "", "", "", "", "", "", "", "num", "num", "", "", "", "", "num", "num", "", "", ""])
    if nrow > XLSX_ROWS:
        s.row([f"줄이 {XLSX_ROWS:,}개를 넘어 나머지는 싣지 않음 — 기간을 나눠 다시 대사해 주세요"])

    s = bk.sheet("줄 안 계산", widths=[10, 8, 12, 18, 22, 22, 12, 14, 16, 16, 14, 8, 30], freeze=1, filt=True)
    s.head(["파일", "줄", "일자", "번호", "거래처", "품목", "수량", "단가", "금액", "수량 × 단가", "차이", "확인함", "메모"])
    for x in R["arith"]:
        if not x["seen"]:
            s.row([x["name"], "", "", "못 봄 — " + x["why"]])
            continue
        for b in x["bad"][:XLSX_ROWS]:
            m = marks.get(b["id"]) or {}
            s.row([x["name"], b["ln"], b["date"], b["no"], b["cust"], b["item"], b["qty"], b["price"], b["amt"], b["calc"], b["d"],
                   "○" if m.get("ok") else "", m.get("memo") or ""], ["", "", "", "", "", "", "num", "num", "num", "num", "num", "", ""])

    c = criteria()
    s = bk.sheet("기준", widths=[20, 50, 50, 50, 50])
    s.head(["검사", "맞대는 것", "짝짓는 열쇠", "차이로 보는 것", "근거"])
    for x in c["checks"]:
        s.row([x["name"], x["what"], x["key"], x["diff"], x["why"]])
    s.blank()
    for x in c["opts"]:
        s.row([x["name"], x["say"]])
    s.row(["읽는 법", c["how"]])
    s.row(["원장 계정", c["acct"]])
    for x in c["skip"]:
        s.row(["보지 않는 것", x])
    s.row(["근거 대조", f"{c['src']} · {c['checked']}"])
    return bk.bytes(), f"매출3way대사_{R['made'][:10]}.xlsx"


def route(method, path, q, body):
    if path == "/api/threeway/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/threeway/run":
        return 200, run(st), JSON, None
    if path == "/api/threeway/xlsx":
        data, name = xlsx(st.get("id"), st.get("marks"))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
