"""금융거래조회서 (⑲ 탭) — 계좌 목록(금융기관 · 계좌번호 · 장부 잔액)으로 조회서 초안을 만들고, 금융기관마다 발송 · 회신 상태를 보여 주고,
회신 PDF를 읽어 계좌마다 장부 잔액과 맞대며, 회신에만 있는 계좌번호 모양의 번호와 대출 · 보증 · 담보 같은 글을 알린다.

넣는 것:
  계좌 목록 — 엑셀(.xlsx·.xlsm)·CSV·TXT, 한 줄에 한 계좌: 금융기관(꼭) · 지점 · 계좌번호(꼭) · 종류 · 통화 · 장부 잔액(꼭) ·
              발송일 · 재발송일 · 회신일 · 회신 경로 · 회신 파일. 이 탭이 만든 조서 엑셀을 다시 넣으면 '계좌 목록' 시트를 읽어 날짜가 이어진다.
  회신 PDF — 없어도 된다(그때는 진행표와 조회서 초안만). 글자가 든 쪽은 그대로 읽고, 글자가 없는 쪽(스캔)은 PC판에서만 윈도우 글자 인식으로 읽는다
             (PDF 읽기 · 쪽 보기는 ⑱ 증빙 대사 vouch.py와 같은 것을 쓴다).
하는 일:
  진행표 — 금융기관마다 발송 · 재발송 · 회신 날짜와 오늘 날짜로 초안 · 회신 기다림 · 재발송 대상 · 재발송 후 기다림 · 회신 없음(대체 절차) · 회신 받음
  계좌 대사 — 장부 계좌번호(숫자만)가 회신 쪽에 한 번호로 있는지, 그 줄에 장부 잔액과 같은 숫자가 있는지
  회신에서 더 볼 것 — 계좌 목록에 없는 계좌번호 모양의 번호, 대출 · 보증 · 담보 같은 낱말과 금액이 함께 있는 줄
  조회서 초안 — 금융기관마다 한 시트 (회신은 감사인에게 바로 보내 달라고 적음)
추정 금지: 계좌번호는 숫자가 모두 같을 때만 같은 계좌로 본다(가린 번호는 자리 수가 같고 보이는 숫자가 모두 같을 때만 — 그렇게 찾았다고 적음).
  잔액은 같은 숫자만 일치로 보고 다른 숫자를 골라 맞추거나 환산하지 않는다. 날짜가 비면 그 칸을 비워 두고 상태를 정하지 않은 채('초안') 둔다.
고객 파일은 이 PC(웹은 브라우저) 메모리에서만 읽고 저장하지 않는다 — 파일 · 결과는 최근 2개만 두고, 대시보드를 끄면 사라진다.
"""
import datetime as dt
import itertools
import json
import re
import time
from bisect import bisect_right
from collections import Counter, OrderedDict, defaultdict
from urllib.parse import quote

import jet
import vouch
import xlw

JSON, XLSX = jet.JSON, jet.XLSX
CHECKED = "2026-12-11"
ISA_SRC = ("ISA 505·500 — IAASB 2013 핸드북 원문으로 대조. 감사기준서는 ISA를 옮긴 것이라 문단 번호를 그대로 적음(국문 문단 표기는 대조하지 못함).")
KEEP = 2
MAX_ROWS = 5000
MAX_SHOW = 500
SHEET = "계좌 목록"
_FILES = OrderedDict()
_LAST = OrderedDict()

ROLES = ["bank", "branch", "acct", "kind", "cur", "amt", "sent", "resent", "recv", "via", "file"]
ROLE_NAME = OrderedDict([("bank", "금융기관"), ("branch", "지점"), ("acct", "계좌번호"), ("kind", "종류"), ("cur", "통화"), ("amt", "장부 잔액"),
                         ("sent", "발송일"), ("resent", "재발송일"), ("recv", "회신일"), ("via", "회신 경로"), ("file", "회신 파일")])
NEED = ["bank", "acct", "amt"]
_SYN = OrderedDict([
    ("bank", ["금융기관", "금융기관명", "은행", "은행명", "기관", "기관명", "거래은행", "거래기관", "bank", "bankname", "institution"]),
    ("branch", ["지점", "지점명", "영업점", "취급점", "branch"]),
    ("acct", ["계좌번호", "계좌", "계좌no", "약정번호", "계좌번호/약정번호", "account", "accountno", "accountnumber", "acctno"]),
    ("kind", ["종류", "계좌종류", "예금종류", "과목", "계정", "계정과목", "상품", "상품명", "구분", "type", "accounttype"]),
    ("cur", ["통화", "통화코드", "currency", "ccy", "cur"]),
    ("amt", ["장부잔액", "잔액", "장부금액", "기말잔액", "장부가액", "금액", "balance", "bookbalance", "amount"]),
    ("sent", ["발송일", "발송일자", "조회발송일", "1차발송일", "sent", "sentdate"]),
    ("resent", ["재발송일", "재발송일자", "재조회일", "2차발송일", "resent", "resentdate"]),
    ("recv", ["회신일", "회신일자", "회신수령일", "수령일", "received", "receiveddate", "replydate"]),
    ("via", ["회신경로", "회신방법", "경로", "회신처", "via", "route"]),
    ("file", ["회신파일", "회신파일명", "파일", "파일명", "file", "filename"]),
])
SYN = OrderedDict((r, [jet._norm(w) for w in ws]) for r, ws in _SYN.items())
ST_NAME = OrderedDict([("ok", "일치"), ("diff", "차이"), ("part", "확인할 것"), ("miss", "회신에 없음"), ("unseen", "못 봄")])
BS_NAME = OrderedDict([("draft", "초안"), ("wait", "회신 기다림"), ("remind", "재발송 대상"), ("wait2", "재발송 후 기다림"),
                       ("none", "회신 없음 — 대체 절차"), ("got", "회신 받음")])
DEFAULTS = dict(remind=14, give=14)
DRAFT_MORE = ["대출 · 차입 (당좌차월 포함)", "지급보증 (받은 것 · 해 준 것)", "담보 제공 · 질권 설정", "어음 · 수표 (당좌 · 할인 · 담보 어음)",
              "파생상품 (선물환 · 스왑 · 옵션)", "그 밖의 약정 (신용장 · 한도 약정 등)"]

_DASH = re.compile(r"[-‐‑–—−_]")
_ACCT = re.compile(r"(?<![0-9*＊])[0-9*＊](?:[0-9*＊]|[ \t\u00a0]?[-‐‑–—−_][ \t\u00a0]?(?=[0-9*＊]))+")
_NOTACCT = [re.compile(p) for p in (
    r"(?:19|20)\d{2}-\d{1,2}-\d{1,2}",
    r"0\d{1,2}-\d{3,4}-\d{4}", r"1[5-9]\d{2}-\d{4}",
    r"\d{3}-\d{2}-\d{5}",
    r"\d{6}-\d{7}",
)]
_ACCTW = re.compile(r"계좌|account|a/c", re.I)
KW = ["지급보증", "근저당", "질권", "가압류", "압류", "담보", "보증", "대출", "차입", "여신", "차월", "한도", "어음", "수표", "파생", "선물환", "스왑", "옵션",
      "신용장", "letter of credit", "overdraft", "loan", "borrowing", "guarantee", "collateral", "pledge", "mortgage", "derivative", "forward", "swap"]
_KW = re.compile("|".join(re.escape(k) for k in KW), re.I)
_VIA = re.compile(r"회사|경유|간접|대리")
_SHEETBAD = re.compile(r"[\[\]:*?/\\]")


def read_book(name, data, cmap=None, sheet=None):
    """계좌 목록 → (읽은 정보, 계좌 목록). 꼭 있어야 할 열(금융기관 · 계좌번호 · 장부 잔액)이 없으면 need만 채우고 계좌는 비워 돌려준다."""
    sh, sheets, rows = jet._open(name, data, sheet or None)
    if not sheet and sheets and SHEET in sheets and sh != SHEET:
        sh, sheets, rows = jet._open(name, data, SHEET)
    head = list(itertools.islice(rows, jet.HEAD_SCAN))
    hi, auto = jet._head(head, SYN, 2)
    if hi is None:
        hi = next((i for i, r in enumerate(head) if sum(1 for v in r if jet._txt(v)) >= 2), None)
        if hi is None:
            raise ValueError(f"계좌 목록 {name}: 첫 {jet.HEAD_SCAN}줄에 글이 든 줄이 없습니다.")
        auto = {}
    heads = [jet._txt(v) for v in head[hi]]
    below = head[hi + 1:]
    if cmap:
        m = {r: int(j) for r, j in cmap.items() if r in ROLES and j not in (None, "", -1) and 0 <= int(j) < max(len(heads), 1)}
    else:
        m = dict(auto)
    info = dict(name=name, sheet=sh, sheets=sheets, head_row=hi + 1, cols=jet._cols(heads, below), map=m,
                roles=[[r, ROLE_NAME[r]] for r in ROLES], need=[r for r in NEED if r not in m], n=0, total=0, blank=0, bad={})
    if info["need"]:
        return info, []

    def g(r, k):
        j = m.get(k)
        return r[j] if j is not None and j < len(r) else None

    def t(r, k):
        return jet._txt(g(r, k)) if k in m else ""

    recs, bad, tot, blank = [], Counter(), 0, 0
    for ln, r in enumerate(itertools.chain(below, rows), start=hi + 2):
        if not r or all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
            continue
        bank, acct = t(r, "bank"), t(r, "acct")
        nf = jet._norm(next((jet._txt(v) for v in r if jet._txt(v)), ""))
        if not acct and (nf in jet.TOTALW or nf.startswith(("합계", "소계", "총계", "total"))):
            tot += 1
            continue
        if not bank and not acct:
            blank += 1
            continue
        amt, b = jet._amt(g(r, "amt"))
        if b:
            bad["장부 잔액"] += 1
        ds = {}
        for k in ("sent", "resent", "recv"):
            v = g(r, k) if k in m else None
            d = jet._date(v) if k in m else None
            if k in m and d is None and jet._txt(v):
                bad[ROLE_NAME[k]] += 1
            ds[k] = d
        recs.append(dict(ln=ln, bank=bank, branch=t(r, "branch"), acct=acct, kind=t(r, "kind"), cur=t(r, "cur"), amt=amt,
                         via=t(r, "via"), file=t(r, "file"), **ds))
        if len(recs) > MAX_ROWS:
            raise ValueError(f"계좌 목록이 {MAX_ROWS:,}줄을 넘습니다 — 나눠 넣어 주세요.")
    info.update(n=len(recs), total=tot, blank=blank, bad=dict(bad))
    return info, recs


def bkey(bank, branch):
    """금융기관 열쇠 — (주)·주식회사 · 띄어쓰기를 뺀 이름 + 지점."""
    return vouch.ckey(bank) + "|" + vouch._sq(branch)


def _dkey(s):
    return re.sub(r"\D", "", str(s or ""))


def _cfix(pg):
    """회신 쪽 → 계좌번호 모양 번호 · 줄 시작 자리 · 금액으로 볼 숫자 (한 번만 만든다)."""
    c = pg.get("_cf")
    if c:
        return c
    ix = vouch._index(pg)
    t = ix["text"]
    ls = [0] + [i + 1 for i, ch in enumerate(t) if ch == "\n"]
    toks = []
    dsp = [(a, b) for _, a, b, _, weak in ix["dates"] if not weak]
    for mm in _ACCT.finditer(t):
        if any(mm.start() < y and x < mm.end() for x, y in dsp):
            continue
        raw = mm.group(0)
        d = re.sub(r"[^0-9*＊]", "", raw).replace("＊", "*")
        nd = sum(ch.isdigit() for ch in d)
        if len(d) < 6 or nd < 4:
            continue
        toks.append(dict(raw=raw.strip(), d=d, nd=nd, a=mm.start(), b=mm.end(), hy=bool(_DASH.search(raw)), mask="*" in d))
    skip = [(x["a"], x["b"]) for x in toks if x["hy"] or x["mask"]] + [(a, b) for _, a, b, _, _ in ix["dates"]]
    loose = pg.get("src") == "ocr"
    nums = []
    for mm in vouch._NUMTOK.finditer(t):
        a, b = mm.start(), mm.end()
        if any(a < y and x < b for x, y in skip):
            continue
        if a > 0 and b < len(t) and t[a - 1] in vouch._IDCH and t[b] in vouch._IDCH:
            continue
        if b < len(t) and t[b] == "%":
            continue
        ks = vouch._numkeys(mm.group(0), loose)
        if ks:
            nums.append((ks, a, b, mm.group(0)))
    ws, row = ix["words"], {}
    good = [i for i, w in enumerate(ws) if len(w) >= 5 and isinstance(w[2], (int, float)) and isinstance(w[4], (int, float))]
    rid, anchor = -1, None
    for i in sorted(good, key=lambda i: ws[i][2] + ws[i][4] / 2):
        cy, hh = ws[i][2] + ws[i][4] / 2, max(ws[i][4], 0.1)
        if anchor is None or abs(cy - anchor[0]) > 0.5 * max(hh, anchor[1]):
            rid, anchor = rid + 1, (cy, hh)
        row[i] = rid
    c = pg["_cf"] = dict(ix=ix, ls=ls, toks=toks, nums=nums, row=row)
    return c


def _rowof(c, a):
    """글 자리 a가 든 낱말의 행 번호 (낱말 자리가 없으면 None — 그때는 글 줄로 본다)."""
    own = c["ix"]["owner"]
    wi = own[a] if 0 <= a < len(own) else -1
    return c["row"].get(wi) if wi >= 0 else None


def _rowtext(c, rid):
    ws = c["ix"]["words"]
    return " ".join(str(ws[i][0]) for i in sorted((i for i, r in c["row"].items() if r == rid), key=lambda i: ws[i][1]))


def _names(xs):
    return ", ".join(xs[:3]) + (f" 외 {len(xs) - 3}개" if len(xs) > 3 else "")


def _line(c, a):
    k = bisect_right(c["ls"], a) - 1
    lo = c["ls"][k]
    hi = c["ls"][k + 1] - 1 if k + 1 < len(c["ls"]) else len(c["ix"]["text"])
    return lo, hi


def _money(t):
    """회신 줄의 금액으로 보여 줄 숫자 — 세 자리 쉼표가 있거나, 정수 부분이 네 자리 이상이거나, 소수점 아래 두 자리."""
    ip = t.split(".")[0].replace(",", "")
    return "," in t or len(ip) >= 4 or bool(re.fullmatch(r"\d+\.\d{2}", t))


def _bigmoney(t):
    """약정 · 담보 글과 함께 볼 금액 — 쉼표가 있는 네 자리 이상이거나 다섯 자리 이상."""
    ip = t.split(".")[0].replace(",", "")
    return ("," in t and len(ip) >= 4) or len(ip) >= 5


def _mask_ok(tk, d):
    return tk["mask"] and len(tk["d"]) == len(d) and tk["nd"] >= 4 and all(x == "*" or x == y for x, y in zip(tk["d"], d))


def _fmt(v):
    if v is None:
        return ""
    return f"{v:,.0f}" if abs(v - round(v)) < 1e-9 else f"{v:,.4f}".rstrip("0").rstrip(".")


def match(recs, pages, files, o):
    """계좌마다 회신에서 계좌번호 · 잔액을 찾고, 회신 파일을 금융기관에 잇고, 계좌 목록에 없는 번호 · 약정 글을 모은다."""
    byfile = defaultdict(list)
    for pg in pages:
        byfile[pg["f"]].append(pg)
    seen = [pg for pg in pages if pg["src"] != "none"]
    exact, masks = defaultdict(list), []
    for pg in seen:
        for tk in _cfix(pg)["toks"]:
            if tk["mask"]:
                masks.append((pg, tk))
            else:
                exact[tk["d"]].append((pg, tk))
    fkeys = [(i, vouch._fkey(f["name"])) for i, f in enumerate(files)]

    work = []
    for s in recs:
        d = _dkey(s["acct"])
        r = dict(id=f"a{s['ln']}", ln=s["ln"], bank=s["bank"], branch=s["branch"], bk=bkey(s["bank"], s["branch"]), acct=s["acct"], kind=s["kind"],
                 cur=s["cur"], amt=s["amt"], via=s["via"], file=s["file"],
                 sent=s["sent"].isoformat() if s["sent"] else "", resent=s["resent"].isoformat() if s["resent"] else "",
                 recv=s["recv"].isoformat() if s["recv"] else "", st="unseen", say=[], best=None, found=0)
        hits = (list(exact.get(d, [])) + [(pg, tk) for pg, tk in masks if _mask_ok(tk, d)]) if len(d) >= 6 else []
        named = None
        if s["file"]:
            k = vouch._fkey(s["file"])
            named = [i for i, fk in fkeys if fk and k and (fk == k or (len(k) >= 3 and (k in fk or fk in k)))]
            if named:
                hits = [h for h in hits if h[0]["f"] in named]
        work.append((r, s, d, hits, named))

    fbank = defaultdict(OrderedDict)
    for r, s, d, hits, named in work:
        for i in named or []:
            fbank[i].setdefault(r["bk"], "회신 파일 열")
    names = OrderedDict()
    for r, s, d, hits, named in work:
        nk = vouch.ckey(s["bank"])
        names.setdefault(r["bk"], (nk, re.sub("은행$", "", nk)))
    for i, fk in fkeys:
        if fbank.get(i) or not fk:
            continue
        got = [(max((x for x in (nk, nk2) if len(x) >= 2 and x in fk), key=len), bk) for bk, (nk, nk2) in names.items()
               if any(len(x) >= 2 and x in fk for x in (nk, nk2))]
        for x, bk in got:
            if not any(x != y and x in y for y, _ in got):
                fbank[i].setdefault(bk, "파일 이름")
    sure = {i for i in fbank if fbank[i]}
    for r, s, d, hits, named in work:
        for pg, _ in hits:
            if pg["f"] not in sure:
                fbank[pg["f"]].setdefault(r["bk"], "계좌번호가 나옴")
            elif fbank[pg["f"]].get(r["bk"]) == "파일 이름":
                fbank[pg["f"]][r["bk"]] = "계좌번호가 나옴"
    for k, (r, s, d, hits, named) in enumerate(work):
        mine = [h for h in hits if r["bk"] in fbank.get(h[0]["f"], {})]
        r["_else"] = sorted({files[h[0]["f"]]["name"] for h in hits if h not in mine})
        work[k] = (r, s, d, mine, named)
    bfiles = defaultdict(list)
    for i in range(len(files)):
        for bk in fbank.get(i, {}):
            bfiles[bk].append(i)

    for r, s, d, hits, named in work:
        akey = vouch._akey(s["amt"]) if s["amt"] is not None else None
        if s["file"] and not named:
            r["say"].append(f"넣지 않은 회신 파일: {s['file']}")
            continue
        if len(d) < 6:
            r["say"].append("계좌번호가 비었거나 숫자가 6자리보다 적어 찾지 않음")
            continue
        if not hits:
            fs = named or bfiles.get(r["bk"], [])
            if not fs:
                r["say"].append("회신 파일이 없음 — 회신 전이거나 넣지 않음")
            elif not any(pg["src"] != "none" for i in fs for pg in byfile[i]):
                r["say"].append("회신 쪽에 읽을 글자가 없음 (스캔이거나 풀 수 없는 글꼴 — 글자 인식을 하지 못함)")
            else:
                r["st"] = "miss"
                r["say"].append("이 금융기관 회신에 계좌번호가 없음 — 해지 · 이관 · 번호를 잘못 적었는지 확인")
            if r["_else"]:
                r["say"].append(f"다른 기관의 회신({_names(r['_else'])})에 이 계좌번호가 나옴 — 그 기관이 연계 · 담보 계좌로 적은 것이라 "
                                "이 금융기관의 회신으로 보지 않음")
            continue
        best = None
        for pg, tk in hits:
            c = _cfix(pg)
            lo, hi = _line(c, tk["a"])
            rw = _rowof(c, tk["a"])
            same = (lambda n, c=c, rw=rw: _rowof(c, n[1]) == rw) if rw is not None else (lambda n, lo=lo, hi=hi: lo <= n[1] < hi)
            line = [n for n in c["nums"] if same(n) and not (n[1] < tk["b"] and tk["a"] < n[2])]
            on_line = [n for n in line if akey and akey in n[0]]
            on_page = [n for n in c["nums"] if akey and akey in n[0] and not same(n)] if not on_line else []
            money = [n for n in line if _money(n[3])]
            score = 3 if on_line else 2 if on_page else 1 if not money else 0
            key = (score, not tk["mask"])
            if best is None or key > best[0]:
                best = (key, pg, tk, on_line, on_page, money, lo, hi, rw)
        (score, _), pg, tk, on_line, on_page, money, lo, hi, rw = best
        c = _cfix(pg)
        ix = c["ix"]
        bh = dict(f=pg["f"], fname=files[pg["f"]]["name"], n=pg["n"], src=pg["src"],
                  line=(_rowtext(c, rw) if rw is not None else ix["text"][lo:hi]).strip()[:300],
                  acct=vouch._hit(ix, pg, tk["a"], tk["b"], "mask" if tk["mask"] else "exact"),
                  amt=vouch._hit(ix, pg, *(on_line or on_page)[0][1:3]) if (on_line or on_page) else None,
                  nums=[vouch._hit(ix, pg, n[1], n[2]) for n in money[:6]] if score < 3 else [])
        r["best"], r["found"] = bh, len(hits)
        if akey is None:
            r["say"].append("장부 잔액 칸이 비었거나 읽지 못해 맞대지 않음 — 회신에서 계좌번호는 찾음")
        elif score == 3:
            r["st"] = "ok"
        elif score == 2:
            r["st"] = "part"
            r["say"].append("잔액이 같은 쪽 다른 줄에 있음 — 이 계좌의 잔액인지 확인")
        elif score == 1:
            r["st"] = "part"
            r["say"].append("계좌번호 줄에 금액이 없음 — 잔액 칸을 쪽에서 확인")
        else:
            r["st"] = "diff"
            r["say"].append(f"회신 줄의 금액 {' · '.join(n[3] for n in money[:4])}{' …' if len(money) > 4 else ''} — 장부 잔액({_fmt(s['amt'])})과 다름")
        if tk["mask"]:
            if r["st"] == "ok":
                r["st"] = "part"
            r["say"].append(f"가린 번호({tk['raw']})로 찾음 — 자리 수와 보이는 숫자만 같음")
        if len(hits) > 1:
            r["say"].append(f"같은 계좌번호가 회신 {len(hits)}곳에 있음")
        if r["_else"]:
            r["say"].append(f"다른 기관의 회신({_names(r['_else'])})에도 이 계좌번호가 나옴")

    for w in work:
        w[0].pop("_else", None)
    rows = [w[0] for w in work]
    book = {w[2] for w in work if len(w[2]) >= 6}
    unrec, more = OrderedDict(), 0
    for pg in seen:
        c = _cfix(pg)
        for tk in c["toks"]:
            if tk["d"] in book or (tk["mask"] and any(_mask_ok(tk, d) for d in book)):
                continue
            if not 10 <= tk["nd"] <= 16:
                continue
            norm = re.sub(r"\s", "", _DASH.sub("-", tk["raw"]))
            if any(p.fullmatch(norm) for p in _NOTACCT):
                continue
            lo, hi = _line(c, tk["a"])
            line = c["ix"]["text"][lo:hi]
            if not (tk["hy"] or tk["mask"]) and not _ACCTW.search(line):
                continue
            key = (pg["f"], tk["d"])
            if key in unrec:
                unrec[key]["times"] += 1
                continue
            if len(unrec) >= MAX_SHOW:
                more += 1
                continue
            unrec[key] = dict(id=f"u{len(unrec)}", f=pg["f"], fname=files[pg["f"]]["name"], n=pg["n"], src=pg["src"], txt=tk["raw"], times=1,
                              line=line.strip()[:300], hit=vouch._hit(c["ix"], pg, tk["a"], tk["b"]))
    kws, kmore = [], 0
    for pg in seen:
        c = _cfix(pg)
        t = c["ix"]["text"]
        rows_done = set()
        for k, lo in enumerate(c["ls"]):
            hi = c["ls"][k + 1] - 1 if k + 1 < len(c["ls"]) else len(t)
            mm = _KW.search(t, lo, hi)
            if not mm:
                continue
            big = [n for n in c["nums"] if lo <= n[1] < hi and _bigmoney(n[3])]
            line = t[lo:hi].strip()
            if not big:
                rid = _rowof(c, mm.start())
                if rid is not None and rid not in rows_done:
                    big = [n for n in c["nums"] if _rowof(c, n[1]) == rid and _bigmoney(n[3])]
                    if big:
                        rows_done.add(rid)
                        line = _rowtext(c, rid)
            if not big:
                continue
            if len(kws) >= MAX_SHOW:
                kmore += 1
                continue
            kws.append(dict(id=f"k{len(kws)}", f=pg["f"], fname=files[pg["f"]]["name"], n=pg["n"], src=pg["src"], kw=mm.group(0),
                            line=line[:300], hit=vouch._hit(c["ix"], pg, mm.start(), mm.end()),
                            nums=[vouch._hit(c["ix"], pg, n[1], n[2]) for n in big[:4]]))
    return rows, fbank, bfiles, list(unrec.values()), more, kws, kmore


def _ed(e, k, d):
    if k not in e:
        return d
    return dt.date.fromisoformat(e[k]) if e[k] else None


def banks_of(rows, recs, fbank, bfiles, finfo, pages, unrec, kws, o, edits):
    byfile = defaultdict(list)
    for pg in pages:
        byfile[pg["f"]].append(pg)
    asof_in = {}
    for f in finfo:
        txt = [pg for pg in byfile[f["i"]] if pg["src"] != "none"]
        asof_in[f["i"]] = (any(d == o["asof"] for pg in txt for d, *_ in vouch._index(pg)["dates"]) if txt else None) if o["asof"] else None
    B = OrderedDict()
    for r, s in zip(rows, recs):
        b = B.get(r["bk"])
        if b is None:
            b = B[r["bk"]] = dict(k=r["bk"], bank=s["bank"] or "(금융기관 없음)", branch=s["branch"], n=0, sum=0.0, nosum=0, sents=set(), resents=set(),
                                  recvs=set(), vias=[], cnt=Counter())
        b["n"] += 1
        if s["amt"] is None:
            b["nosum"] += 1
        else:
            b["sum"] += s["amt"]
        for k in ("sent", "resent", "recv"):
            if s[k]:
                b[k + "s"].add(s[k])
        if s["via"] and s["via"] not in b["vias"]:
            b["vias"].append(s["via"])
        b["cnt"][r["st"]] += 1
    fu, fk = Counter(), Counter()
    for u in unrec:
        for bk in fbank.get(u["f"], {}):
            fu[bk] += u["times"]
    for x in kws:
        for bk in fbank.get(x["f"], {}):
            fk[bk] += 1
    out = []
    today = o["today"]
    for b in B.values():
        e = edits.get(b["k"]) or {}
        sent = _ed(e, "sent", min(b["sents"]) if b["sents"] else None)
        resent = _ed(e, "resent", max(b["resents"]) if b["resents"] else None)
        recv = _ed(e, "recv", max(b["recvs"]) if b["recvs"] else None)
        fs = bfiles.get(b["k"], [])
        flags, el, how = [], None, ""
        if any(len(b[k]) > 1 for k in ("sents", "resents", "recvs")) and not e:
            flags.append("줄마다 날짜가 다름 — 가장 이른 발송일 · 가장 늦은 재발송일 · 가장 늦은 회신일을 씀")
        if recv or fs:
            st = "got"
            if sent and recv:
                how = f"발송 후 {(recv - sent).days}일에 회신"
            if not recv:
                how = "회신일 없음 — 회신 파일로 앎"
        elif not sent:
            st = "draft"
            how = "발송일 없음"
        elif not resent:
            el = (today - sent).days
            st = "remind" if el >= o["remind"] else "wait"
            how = f"발송 후 {el}일"
        else:
            el = (today - resent).days
            st = "none" if el >= o["give"] else "wait2"
            how = f"재발송 후 {el}일"
        if sent and sent > today:
            flags.append("발송일이 오늘보다 뒤 — 날짜 확인")
        if sent and recv and recv < sent:
            flags.append("회신일이 발송일보다 앞섬 — 날짜 확인")
        if sent and resent and resent < sent:
            flags.append("재발송일이 발송일보다 앞섬 — 날짜 확인")
        if any(_VIA.search(v) for v in b["vias"]):
            flags.append("회사를 거쳐 받은 회신 — 감사인에게 바로 오지 않음 (ISA 505 문단 10 · A11)")
        if fs and all(not any(pg["src"] != "none" for pg in byfile[i]) for i in fs):
            flags.append("회신 쪽에 글자가 없음 — 글자 인식을 하지 못함")
        if o["asof"] and fs and all(asof_in.get(i) is False for i in fs):
            flags.append(f"회신에서 기준일 날짜({o['asof'].isoformat()})를 찾지 못함 — 다른 날 기준 잔액인지 확인")
        if fu[b["k"]]:
            flags.append(f"계좌 목록에 없는 번호 {fu[b['k']]}개")
        if fk[b["k"]]:
            flags.append(f"대출 · 보증 · 담보 같은 글 {fk[b['k']]}줄")
        out.append(dict(k=b["k"], bank=b["bank"], branch=b["branch"], n=b["n"], sum=b["sum"], nosum=b["nosum"],
                        sent=sent.isoformat() if sent else "", resent=resent.isoformat() if resent else "", recv=recv.isoformat() if recv else "",
                        via=" · ".join(b["vias"]), files=fs, fhow={str(i): fbank[i][b["k"]] for i in fs}, st=st, el=el, how=how, flags=flags,
                        cnt={k: b["cnt"].get(k, 0) for k in ST_NAME}, edited=bool(e)))
    return out, asof_in


def _opts(x):
    x = x or {}
    o = dict(DEFAULTS)
    for k, nm in (("asof", "기준일"), ("today", "오늘")):
        v = str(x.get(k) or "").strip()
        try:
            o[k] = dt.date.fromisoformat(v) if v else None
        except ValueError:
            raise ValueError(f"{nm} 날짜를 YYYY-MM-DD 모양으로 넣어 주세요.") from None
    if o["today"] is None:
        o["today"] = dt.date.today()
    for k, nm in (("remind", "재발송 기준"), ("give", "회신 없음 기준")):
        v = x.get(k)
        try:
            o[k] = int(float(v)) if v not in (None, "") else DEFAULTS[k]
        except (TypeError, ValueError):
            raise ValueError(f"{nm}은 날수(숫자)로 넣어 주세요.") from None
        if not 1 <= o[k] <= 180:
            raise ValueError(f"{nm}은 1~180일로 넣어 주세요.")
    return o


def _edits(x):
    out = {}
    for k, e in (x or {}).items():
        if not isinstance(e, dict):
            continue
        ee = {}
        for f in ("sent", "resent", "recv"):
            if f in e:
                v = str(e[f] or "").strip()
                if v:
                    try:
                        dt.date.fromisoformat(v)
                    except ValueError:
                        raise ValueError("진행표 날짜는 YYYY-MM-DD 모양으로 넣어 주세요.") from None
                ee[f] = v
        if ee:
            out[str(k)] = ee
    return out


def _store(files):
    b = files.get("book") if isinstance(files, dict) else None
    pdfs = (files.get("pdfs") or []) if isinstance(files, dict) else []
    if not b:
        raise ValueError("계좌 목록 파일을 넣어 주세요.")
    if len(pdfs) > vouch.MAX_PDFS:
        raise ValueError(f"회신 PDF는 한 번에 {vouch.MAX_PDFS}개까지 넣어 주세요.")
    F = dict(book=dict(name=str(b.get("name") or "계좌 목록"), data=jet._b64(b.get("b64")), cache=None), pdfs=[], pages=None, finfo=None)
    total = 0
    for p in pdfs:
        data = jet._b64(p.get("b64"))
        total += len(data)
        if total > vouch.MAX_BYTES:
            raise ValueError(f"회신 PDF 크기 합계가 {vouch.MAX_BYTES // 1024 // 1024}MB를 넘습니다 — 나눠 넣어 주세요.")
        F["pdfs"].append(dict(name=str(p.get("name") or "회신.pdf"), data=data, size=len(data)))
    return F


def run(st):
    t0 = time.time()
    o = _opts(st.get("opts"))
    edits = _edits(st.get("edits"))
    fid = str(st.get("id") or "")
    if st.get("files"):
        F = _store(st["files"])
        fid = f"{int(time.time() * 1000):x}"
        _FILES[fid] = F
        while len(_FILES) > KEEP:
            _FILES.popitem(last=False)
    else:
        F = _FILES.get(fid)
        if F is None:
            raise ValueError("넣은 파일이 메모리에 없습니다 — 파일을 다시 넣어 주세요 (대시보드를 다시 켜면 지워집니다).")
    K = F["book"]
    sig = json.dumps([st.get("map"), st.get("sheet")], sort_keys=True, default=str)
    if K["cache"] and K["cache"][0] == sig:
        info, recs = K["cache"][1]
    else:
        info, recs = read_book(K["name"], K["data"], st.get("map") or None, st.get("sheet") or None)
        K["cache"] = (sig, (info, recs)) if not info["need"] else None
    oj = dict(o, asof=o["asof"].isoformat() if o["asof"] else "", today=o["today"].isoformat())
    base = dict(id=fid, book=info, opts=oj, made=dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    if info["need"]:
        base["need"] = [ROLE_NAME[r] for r in info["need"]]
        base["say"] = [f"계좌 목록에서 {' · '.join(base['need'])} 열을 찾지 못했습니다 — 아래 열 맞추기에서 골라 주세요"]
        return base
    if not recs:
        raise ValueError("계좌 목록에 읽을 줄이 없습니다.")
    pages, finfo = vouch._pages(F)
    rows, fbank, bfiles, unrec, more, kws, kmore = match(recs, pages, finfo, o)
    banks, asof_in = banks_of(rows, recs, fbank, bfiles, finfo, pages, unrec, kws, o, edits)
    names = {b["k"]: (b["bank"] + (" " + b["branch"] if b["branch"] else "")) for b in banks}
    files = [dict(f, banks=[[names.get(bk, bk), how] for bk, how in fbank.get(f["i"], {}).items()], asof=asof_in.get(f["i"])) for f in finfo]
    say = []
    if info["total"]:
        say.append(f"계좌 목록의 합계 줄 {info['total']:,}개를 뺌")
    if info["blank"]:
        say.append(f"금융기관 · 계좌번호가 모두 빈 줄 {info['blank']:,}개를 뺌")
    for k, v in info["bad"].items():
        say.append(f"계좌 목록의 {k} 칸 {v:,}곳을 읽지 못해 빈 칸으로 둠")
    dup = Counter(_dkey(s["acct"]) for s in recs if len(_dkey(s["acct"])) >= 6)
    for d, n in dup.items():
        if n > 1:
            say.append(f"계좌 목록에 같은 계좌번호가 {n}줄: " + next(s["acct"] for s in recs if _dkey(s["acct"]) == d))
    if not finfo:
        say.append("회신 PDF를 넣지 않아 진행표와 조회서 초안만 만듦 — 계좌는 모두 '못 봄'")
    for f in files:
        if f["note"]:
            say.append(f"{f['name']}: {f['note']}")
        if not f["banks"] and not f["err"]:
            say.append(f"{f['name']}: 어느 금융기관 회신인지 모름 — 파일 이름에 금융기관 이름을 넣거나 계좌 목록 '회신 파일' 열에 적어 주세요")
    if not o["asof"]:
        say.append("기준일을 넣지 않아 회신에 기준일 날짜가 있는지 보지 않음 (조회서 초안의 기준일도 빈칸)")
    if more:
        say.append(f"계좌 목록에 없는 번호가 {MAX_SHOW}개를 넘어 {more:,}개는 싣지 않음")
    if kmore:
        say.append(f"대출 · 보증 · 담보 같은 글이 {MAX_SHOW}줄을 넘어 {kmore:,}줄은 싣지 않음")
    cnt = Counter(r["st"] for r in rows)
    bcnt = Counter(b["st"] for b in banks)
    rid = f"{fid}-{int(time.time() * 1000) % 100000:x}"
    R = dict(base, rid=rid, files=files, banks=banks, rows=rows, unrec=unrec, kws=kws, say=say, count={k: cnt.get(k, 0) for k in ST_NAME},
             bcount={k: bcnt.get(k, 0) for k in BS_NAME}, pages_n=len(pages), edits=edits, sec=round(time.time() - t0, 1))
    _LAST[rid] = R
    while len(_LAST) > KEEP:
        _LAST.popitem(last=False)
    return R


def criteria():
    return dict(
        checks=[
            dict(name="계좌번호", how="장부 계좌번호의 숫자(하이픈 · 띄어쓰기를 뺌)가 회신 쪽에 한 번호로 그대로 있는지 — 숫자 6자리 이상일 때만. "
                                   "회신이 일부를 *로 가렸으면 자리 수가 같고 보이는 숫자(네 자리 이상)가 모두 같을 때만 같은 번호로 봄",
                 diff="그 금융기관 회신이 있는데 번호가 없으면 '회신에 없음', 회신이 없거나 글자가 없으면 '못 봄'. 가린 번호로 찾으면 '확인할 것'"),
            dict(name="잔액", how="계좌번호가 있는 줄(표 모양 회신은 같은 높이에 있는 칸을 한 줄로 봄)에 장부 잔액과 같은 숫자가 있는지 — 세 자리 쉼표 · 원 표시 · 소수점 아래 0은 상관없이, 음수는 절댓값. "
                                 "날짜 · 이율(%) · 다른 번호 안의 숫자는 금액으로 보지 않음",
                 diff="같은 줄에 다른 금액만 있으면 '차이'(그 줄의 금액을 적음). 같은 쪽 다른 줄에 있거나 그 줄에 금액이 없으면 '확인할 것'"),
            dict(name="회신 파일 잇기", how="회신 파일을 어느 금융기관 것으로 볼지 — 계좌 목록 '회신 파일' 열 → 파일 이름에 금융기관 이름(은행 · (주)를 뺀 "
                                         "두 글자 이상. 다른 이름 안에 든 짧은 이름은 뺌 — 누리 ⊂ 누리카드)이 든 파일 → 열 · 이름으로 정해지지 않은 파일만 "
                                         "그 금융기관 계좌번호가 나온 파일",
                 diff="어느 금융기관 것인지 모르는 파일은 알림 — 그 파일에서도 '계좌 목록에 없는 번호'와 약정 글은 찾음. 다른 금융기관의 회신에 나온 "
                      "계좌번호(증권사 회신의 연계 은행 계좌 등)는 그 계좌의 회신으로 보지 않고 계좌 대사에 따로 알림 — 그 금융기관은 '회신 받음'이 되지 않음"),
            dict(name="기준일", how="기준일을 넣으면 회신 파일마다 그 날짜가 여러 모양(2025-12-31 · 2025.12.31 · 2025년 12월 31일 등) 가운데 하나로 있는지",
                 diff="금융기관의 회신 파일 어디에도 없으면 진행표에 '다른 날 기준 잔액인지 확인'"),
            dict(name="계좌 목록에 없는 번호", how="회신 쪽에서 계좌번호 모양(숫자 10~16자리 — 하이픈으로 나뉘었거나 같은 줄에 '계좌')인데 계좌 목록에 없는 번호. "
                                                "날짜 · 전화번호 · 사업자등록번호(3-2-5) · 법인등록번호(6-7) 모양은 뺌",
                 diff="'살펴볼 것' — 파일 · 쪽 · 그 줄 글을 보여 줌. 계좌인지, 장부에 빠진 계좌인지는 눈으로 확인"),
            dict(name="약정 · 담보 글", how="회신 쪽에서 대출 · 차입 · 차월 · 한도 · 보증 · 담보 · 질권 · 압류 · 어음 · 수표 · 파생 · 선물환 · 스왑 · 신용장 같은 낱말과 "
                                         "금액(쉼표가 있는 네 자리 이상이거나 다섯 자리 이상)이 한 줄에 같이 있는 것",
                 diff="'살펴볼 것' — 장부 · 주석(담보 · 지급보증 · 약정 사항)과 맞는지 확인"),
            dict(name="진행 상태", how="금융기관마다 발송일 · 재발송일 · 회신일과 오늘 날짜로 정함. 같은 금융기관 줄의 날짜가 다르면 가장 이른 발송일 · "
                                     "가장 늦은 재발송일 · 가장 늦은 회신일. 진행표에서 고친 날짜는 그 금융기관 모든 줄에 씀",
                 diff="회신 파일이 있으면 회신일이 없어도 '회신 받음'(회신일 없음을 적음). 회신 경로에 회사 · 경유 · 간접 · 대리가 있으면 알림"),
        ],
        verdicts=[dict(k="ok", name="일치", say="회신 쪽의 계좌번호 줄에서 장부 잔액과 같은 숫자를 찾음"),
                  dict(k="diff", name="차이", say="계좌번호 줄에 장부 잔액과 다른 금액만 있음 — 왜곡표시인지 조사할 것"),
                  dict(k="part", name="확인할 것", say="잔액이 같은 쪽 다른 줄에 있음 · 계좌번호 줄에 금액이 없음 · 가린 번호로 찾음"),
                  dict(k="miss", name="회신에 없음", say="그 금융기관 회신(글자가 있는 쪽)에 계좌번호가 없음"),
                  dict(k="unseen", name="못 봄", say="회신 파일이 없음 · 회신 쪽에 글자가 없음 · 장부 잔액이나 계좌번호가 비었음")],
        statuses=[dict(k="draft", name=BS_NAME["draft"], say="발송일이 없음 — 조회서 초안을 만들어 보낼 차례"),
                  dict(k="wait", name=BS_NAME["wait"], say="발송 후 '재발송 기준' 날수가 지나지 않음"),
                  dict(k="remind", name=BS_NAME["remind"], say="발송 후 '재발송 기준' 날수가 지났는데 회신 · 재발송이 없음"),
                  dict(k="wait2", name=BS_NAME["wait2"], say="재발송 후 '회신 없음 기준' 날수가 지나지 않음"),
                  dict(k="none", name=BS_NAME["none"], say="재발송 후 '회신 없음 기준' 날수가 지났는데 회신이 없음 — 대체 절차"),
                  dict(k="got", name=BS_NAME["got"], say="회신일이 있거나 그 금융기관 회신 파일을 넣음")],
        why=[dict(p="ISA 505 문단 7", say="조회 요청은 감사인이 통제 — 확인할 정보와 상대를 정하고, 주소가 맞고 회신이 감사인에게 바로 오도록 요청서를 만들고, 재발송까지 감사인이 함"),
             dict(p="ISA 505 문단 8", say="경영진이 발송을 막으면 까닭과 그 타당성의 증거를 구하고, 위험 평가에 미치는 영향을 보고, 대체 절차를 수행"),
             dict(p="ISA 505 문단 10 · A11", say="회신을 믿을 수 있는지 의심스러우면(예: 감사인이 간접으로 받음) 의심을 풀 증거를 더 구함"),
             dict(p="ISA 505 문단 12", say="회신이 없는 건마다 대체 절차로 관련성 있고 믿을 수 있는 증거를 구함"),
             dict(p="ISA 505 문단 14", say="차이(회신이 장부와 다름)는 왜곡표시를 뜻하는지 조사"),
             dict(p="ISA 500 문단 11", say="한 출처의 증거가 다른 출처와 맞지 않으면(회신에만 있는 계좌 · 약정) 절차를 어떻게 바꾸거나 더할지 정함")],
        roles=[dict(role=ROLE_NAME[r], ex=" · ".join(_SYN[r][:6]), need=r in NEED) for r in ROLES],
        opts=[dict(name="기준일", say="조회서 초안에 적고, 회신에 그 날짜가 있는지 볼 때 씀 — 비우면 둘 다 하지 않음"),
              dict(name="오늘", say="경과일을 세는 날 — 기본은 이 컴퓨터의 오늘"),
              dict(name="재발송 기준", say=f"기본 {DEFAULTS['remind']}일 — 발송 후 이 날수가 지나도 회신이 없으면 '재발송 대상'"),
              dict(name="회신 없음 기준", say=f"기본 {DEFAULTS['give']}일 — 재발송 후 이 날수가 지나도 회신이 없으면 '회신 없음 — 대체 절차'"),
              dict(name="조회서에 장부 잔액 적기", say="기본 끔 — 끄면 금융기관이 잔액을 직접 적는 빈칸 조회서, 켜면 장부 잔액을 적어 보내는 조회서. 어느 쪽을 쓸지는 감사인이 정함")],
        read=["글자가 들어 있는 회신 PDF(전자 회신 · 워드에서 만든 것)는 글자를 그대로 읽어 숫자를 틀리지 않음",
              "글자가 없는 쪽(스캔)과 풀 수 없는 글꼴로 된 쪽(글자의 2할 넘게 �로 읽힘)은 PC판에서만 윈도우 한국어 글자 인식으로 읽음 — 숫자를 틀리게 읽을 수 있으니 칠한 자리를 그림으로 확인. 웹판은 그 쪽을 '글자 없음'으로 둠",
              f"글자 인식은 한 번에 {vouch.MAX_OCR_PAGES}쪽까지 · 회신 PDF는 {vouch.MAX_PDFS}개 · 합계 {vouch.MAX_BYTES // 1024 // 1024}MB까지",
              "엑셀에 숫자로 저장된 계좌번호는 앞자리 0이 빠졌을 수 있음 — 계좌번호 칸은 글(텍스트)로 넣기",
              "이 탭이 만든 조서 엑셀을 다시 넣으면 '계좌 목록' 시트(진행표에서 고친 날짜가 들어감)를 읽음. 제목 줄은 첫 30줄에서 찾고, 모르는 제목이면 '열 맞추기'에서 고름"],
        skip=["조회서를 보내거나 받는 일 — 초안만 만들고, 발송 · 회신 날짜는 사람이 적음",
              "회신서가 진짜인지(위조 · 변조), 금융기관 날인 · 서명이 있는지 — 눈으로 확인",
              "외화 계좌의 원화 환산 — 장부 잔액 열의 숫자를 그대로 맞댐",
              "이율 · 만기 · 한도 같은 다른 칸이 장부와 맞는지, 금액이 여러 줄에 나뉘어 적힌 것을 더해 맞추기",
              "칠한 PDF 파일을 따로 만들지 않음 — 화면에서 칠한 자리를 보여 주고 조서 엑셀에 파일 · 쪽 · 찾은 글을 적음",
              "그림 파일(JPG · PNG) 회신 — PDF만 읽음"],
        src=ISA_SRC, checked=CHECKED,
    )


def _get(rid):
    R = _LAST.get(str(rid or ""))
    if not R:
        raise ValueError("결과가 메모리에 없습니다 — [대사하기]를 다시 눌러 주세요 (대시보드를 다시 켜거나 결과를 여러 번 새로 만들면 지워집니다).")
    return R


def _bname(b):
    return b["bank"] + (f" {b['branch']}" if b["branch"] else "")


def xlsx(rid, marks):
    R = _get(rid)
    marks = marks or {}
    o = R["opts"]
    bk = xlw.Book()
    s = bk.sheet("요약", widths=[26, 100])
    s.row(["금융거래조회서 — 진행표 · 회신 대사"], ["title"])
    s.blank()
    K = R["book"]
    cols = " · ".join(f"{ROLE_NAME[r]}={next((c['head'] for c in K['cols'] if c['j'] == j), j)}" for r, j in K["map"].items())
    for k, v in (("만든 시각", R["made"]), ("만든 곳", "대시보드 ⑲ 금융거래조회서"),
                 ("계좌 목록", f"{K['name']}{' · ' + K['sheet'] if K['sheet'] else ''} · {K['head_row']}째 줄 제목 · {K['n']:,}줄 · 열: {cols}"),
                 ("회신 PDF", f"{len(R['files'])}개 · {R['pages_n']:,}쪽"),
                 ("기준일", o["asof"] or "(넣지 않음)"), ("오늘", o["today"]), ("재발송 기준", f"{o['remind']}일"), ("회신 없음 기준", f"{o['give']}일")):
        s.row([k, v], ["b", ""])
    s.blank()
    s.head(["진행 상태", "금융기관 수"])
    for k, nm in BS_NAME.items():
        s.row([nm, R["bcount"][k]], ["b", "num"])
    s.blank()
    s.head(["계좌 판정", "계좌 수"])
    for k, nm in ST_NAME.items():
        s.row([nm, R["count"][k]], ["b", "num"])
    s.row(["확인함 표시", sum(1 for r in R["rows"] if (marks.get(r["id"]) or {}).get("ok"))], ["b", "num"])
    s.row(["계좌 목록에 없는 번호", len(R["unrec"])], ["b", "num"])
    s.row(["약정 · 담보 글", len(R["kws"])], ["b", "num"])
    for x in R["say"]:
        s.row(["알림", x], ["b", ""])

    s = bk.sheet("진행표", widths=[24, 14, 8, 18, 12, 12, 12, 14, 30, 20, 22, 60], freeze=1, filt=True)
    s.head(["금융기관", "지점", "계좌 수", "장부 잔액 합계", "발송일", "재발송일", "회신일", "회신 경로", "회신 파일", "상태", "경과", "살펴볼 것"])
    for b in R["banks"]:
        s.row([b["bank"], b["branch"], b["n"], b["sum"], b["sent"], b["resent"], b["recv"], b["via"],
               " · ".join(R["files"][i]["name"] for i in b["files"]), BS_NAME[b["st"]], b["how"],
               " · ".join(b["flags"] + [f"{ST_NAME[k]} {v}" for k, v in b["cnt"].items() if v and k != "ok"])],
              ["", "", "num", "num", "", "", "", "", "", "", "", ""])

    s = bk.sheet("계좌 대사", widths=[6, 20, 12, 22, 14, 8, 16, 10, 44, 28, 6, 10, 22, 18, 40, 8, 30], freeze=1, filt=True)
    s.head(["줄", "금융기관", "지점", "계좌번호", "종류", "통화", "장부 잔액", "판정", "까닭", "회신 파일", "쪽", "읽은 방법", "찾은 계좌번호", "찾은 잔액",
            "회신 줄 글", "확인함", "메모"])
    for r in R["rows"]:
        b = r["best"] or {}
        m = marks.get(r["id"]) or {}
        s.row([r["ln"], r["bank"], r["branch"], r["acct"], r["kind"], r["cur"], r["amt"], ST_NAME[r["st"]], " · ".join(r["say"]), b.get("fname", ""),
               b.get("n", ""), vouch.SRC_NAME.get(b.get("src"), ""), (b.get("acct") or {}).get("txt", ""),
               (b.get("amt") or {}).get("txt", "") or " · ".join(h["txt"] for h in b.get("nums") or []), b.get("line", ""),
               "○" if m.get("ok") else "", m.get("memo") or ""],
              ["num", "", "", "", "", "", "num", "", "", "", "num", "", "", "", "", "", ""])

    s = bk.sheet("살펴볼 것", widths=[22, 30, 6, 24, 8, 70, 8, 30], freeze=1, filt=True)
    s.head(["종류", "회신 파일", "쪽", "번호 · 낱말", "같은 번호 수", "그 줄 글", "확인함", "메모"])
    for u in R["unrec"]:
        m = marks.get(u["id"]) or {}
        s.row(["계좌 목록에 없는 번호", u["fname"], u["n"], u["txt"], u["times"], u["line"], "○" if m.get("ok") else "", m.get("memo") or ""],
              ["", "", "num", "", "num", "", "", ""])
    for x in R["kws"]:
        m = marks.get(x["id"]) or {}
        s.row(["약정 · 담보 글", x["fname"], x["n"], x["kw"], "", x["line"], "○" if m.get("ok") else "", m.get("memo") or ""],
              ["", "", "num", "", "", "", "", ""])

    s = bk.sheet("회신 파일", widths=[40, 12, 8, 10, 10, 10, 40, 12, 50], freeze=1)
    s.head(["파일", "크기(KB)", "쪽", "글자층", "글자 인식", "글자 없음", "이은 금융기관 (어떻게)", "기준일 날짜", "알림"])
    for f in R["files"]:
        s.row([f["name"], round(f["size"] / 1024), f["pages"], f["text"], f["ocr"], f["none"], " · ".join(f"{n} ({h})" for n, h in f["banks"]),
               "" if f["asof"] is None else ("있음" if f["asof"] else "없음"), f["note"]], ["", "num", "num", "num", "num", "num", "", "", ""])

    s = bk.sheet(SHEET, widths=[22, 14, 22, 14, 8, 16, 12, 12, 12, 14, 26], freeze=1, filt=True)
    s.head(list(ROLE_NAME.values()))
    ed = R.get("edits") or {}
    for r in R["rows"]:
        e = ed.get(r["bk"]) or {}
        s.row([r["bank"], r["branch"], r["acct"], r["kind"], r["cur"], r["amt"], e.get("sent", r["sent"]), e.get("resent", r["resent"]),
               e.get("recv", r["recv"]), r["via"], r["file"]], ["", "", "", "", "", "num", "", "", "", "", ""])

    c = criteria()
    s = bk.sheet("기준", widths=[24, 80, 70])
    s.head(["보는 것", "어떻게", "차이로 보는 것"])
    for x in c["checks"]:
        s.row([x["name"], x["how"], x["diff"]])
    s.blank()
    s.head(["계좌 판정", "뜻", ""])
    for x in c["verdicts"]:
        s.row([x["name"], x["say"]])
    s.blank()
    s.head(["진행 상태", "뜻", ""])
    for x in c["statuses"]:
        s.row([x["name"], x["say"]])
    s.blank()
    for x in c["why"]:
        s.row([x["p"], x["say"]], ["b", ""])
    for x in c["opts"]:
        s.row([x["name"], x["say"]], ["b", ""])
    for x in c["read"]:
        s.row(["읽는 법", x])
    for x in c["skip"]:
        s.row(["보지 않는 것", x])
    s.row(["근거 대조", f"{c['src']} · {c['checked']}"])
    return bk.bytes(), f"금융거래조회_{R['made'][:10]}.xlsx"


def _sname(s, used):
    base = _SHEETBAD.sub(" ", s).strip().strip("'")[:28] or "금융기관"
    nm, k = base, 2
    while nm.lower() in used:
        nm = f"{base[:24]} ({k})"
        k += 1
    used.add(nm.lower())
    return nm


def draft(rid, d):
    R = _get(rid)
    d = d or {}
    show = bool(d.get("show_amt"))
    co, aud, addr, who, tel = (str(d.get(k) or "").strip() for k in ("co", "aud", "addr", "who", "tel"))
    asof = R["opts"]["asof"]
    bk = xlw.Book()
    s0 = bk.sheet("목록", widths=[8, 26, 16, 10, 30])
    s0.row(["금융거래 조회서 초안 — 금융기관마다 한 시트"], ["title"])
    s0.blank()
    s0.row(["기준일", asof or "(넣지 않음 — 시트마다 빈칸)"], ["b", ""])
    s0.row(["잔액", "장부 잔액을 적음" if show else "빈칸 — 금융기관이 잔액을 적음"], ["b", ""])
    if not (aud and addr):
        s0.row(["알림", "감사인 이름 · 주소를 넣지 않아 '회신 받을 곳'이 빈칸입니다 — 회신이 감사인에게 바로 오도록 채워서 보내세요 (ISA 505 문단 7)"], ["b", ""])
    s0.blank()
    s0.head(["번호", "금융기관", "지점", "계좌 수", "시트"])
    used = {"목록"}
    byb = defaultdict(list)
    for r in R["rows"]:
        byb[r["bk"]].append(r)
    for i, b in enumerate(R["banks"], 1):
        nm = _sname(_bname(b), used)
        s0.row([i, b["bank"], b["branch"], b["n"], nm], ["num", "", "", "num", ""])
        s = bk.sheet(nm, widths=[22, 20, 26, 10, 18, 18, 30])
        s.row(["금융거래 조회서 (초안)"], ["title"])
        s.blank()
        s.row(["수신", f"{_bname(b)} 귀중"], ["b", ""])
        s.row(["발신", co or "(회사명)"], ["b", ""])
        s.row(["기준일", asof or "(기준일)"], ["b", ""])
        s.blank()
        s.row(["당사는 외부감사를 받고 있습니다. 기준일 현재 당사와 귀 기관 사이의 거래 내용을 확인하시어, 회신서를 아래 '회신 받을 곳'의 감사인에게 직접 보내 주시기 바랍니다."])
        s.row(["아래 표에 없는 거래(예금 · 대출 · 지급보증 · 담보 · 어음 · 수표 · 파생상품 · 그 밖의 약정)가 있으면 '더 적어 주실 거래'에 함께 적어 주십시오."])
        s.blank()
        s.head(["번호", "종류", "계좌번호", "통화"] + (["당사 장부 잔액"] if show else []) + ["귀 기관 확인 잔액", "다른 점 · 사용 제한"])
        for j, r in enumerate(byb[b["k"]], 1):
            s.row([j, r["kind"], r["acct"], r["cur"]] + ([r["amt"]] if show else []), ["num", "", "", ""] + (["num"] if show else []))
        s.blank()
        s.row(["더 적어 주실 거래"], ["b"])
        s.head(["구분", "내용 (계좌 · 약정 번호, 금액, 기간, 이율, 담보 · 보증 내용)"])
        for k in DRAFT_MORE:
            s.row([k])
        s.blank()
        s.row(["회신 받을 곳 (감사인)"], ["b"])
        for k, v in (("감사인", aud), ("주소", addr), ("담당자", who), ("연락처", tel)):
            s.row([k, v], ["b", ""])
        s.blank()
        s.row(["회사 확인", "위와 같이 조회를 요청합니다.            대표이사                    (인)"], ["b", ""])
        s.row(["귀 기관 확인", "위 내용이 기준일 현재 거래 내용과 같음을 확인합니다.      확인자 · 직위 · 날짜                    (인)"], ["b", ""])
        s.blank()
        s.row(["알림", "이 초안은 계좌 목록에서 계좌를 옮겨 적은 것입니다 — 법인 · 금융기관에 정해진 양식이 있으면 그 양식에 옮겨 쓰십시오."], ["b", ""])
    return bk.bytes(), f"조회서초안_{asof or R['made'][:10]}.xlsx"


def route(method, path, q, body):
    if path == "/api/confirm/rules":
        return 200, criteria(), JSON, None
    if method == "GET" and path == "/api/confirm/page":
        return 200, vouch.page_view(_FILES.get(str(q.get("id") or "")), q.get("f", 0), q.get("n", 1)), JSON, None
    if method == "GET" and path == "/api/confirm/img":
        return 200, vouch.page_image(_FILES.get(str(q.get("id") or "")), q.get("f", 0), q.get("n", 1)), "image/jpeg", {"Cache-Control": "no-store"}
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/confirm/run":
        return 200, run(st), JSON, None
    if path in ("/api/confirm/xlsx", "/api/confirm/draft"):
        data, name = xlsx(st.get("id"), st.get("marks")) if path.endswith("xlsx") else draft(st.get("id"), st.get("draft"))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
