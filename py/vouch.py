"""증빙 대사 (⑱ 탭) — 표본 목록의 건마다 증빙 PDF에서 금액·날짜·거래처(·증빙 번호)를 찾아 파일·쪽·자리를 알려 주고 그 자리를 칠한다.

넣는 것:
  표본 목록 — 엑셀(.xlsx·.xlsm)·CSV·TXT, 한 줄에 한 건: 번호 · 일자 · 거래처 · 금액(꼭) · 증빙 파일 이름 · 증빙 번호
              (⑩ 표본감사 조서 엑셀을 넣으면 '표본' 시트를 읽는다)
  증빙 PDF — 여러 개 (세금계산서 · 거래명세서 · 계약서 · 입금표 등). 글자가 들어 있는 쪽은 그 글자를 그대로 읽고,
             글자가 없는 쪽(스캔)은 PC판에서만 윈도우 글자 인식으로 읽는다 (웹판은 그 쪽을 '글자 없음'으로 둔다)
하는 일: 건마다 (증빙 파일 이름이 적혀 있으면 그 파일에서, 없으면 넣은 모든 파일에서) 쪽마다 금액·날짜·거래처·증빙 번호를 찾고
  가장 많이 맞는 쪽을 고른다. 금액은 같은 숫자(쉼표·원 표시·소수점 아래 0과 상관없이), 날짜는 여러 모양(2025-03-05 · 2025.3.5 ·
  2025년 3월 5일 · 20250305 · 25.03.05 · 3/5/2025 · Mar 5, 2025), 거래처는 (주)·주식회사·띄어쓰기를 뺀 이름이 쪽 글 안에 있는지.
  같은 증빙 자리를 두 건 이상이 쓰면 알린다.
추정 금지: 찾지 못한 것은 '못 찾음'으로 두고 비슷한 숫자·이름으로 바꿔 맞추지 않는다. 부가세를 더하거나 뺀 금액은 그 칸을 고른 때만 찾고,
  그렇게 찾았다고 적는다. 기준(날짜 폭 · 부가세)은 화면에 보이고 고칠 수 있다.
고객 파일은 이 PC(웹은 브라우저) 메모리에서만 읽고 저장하지 않는다 — 파일·결과는 최근 2개만 두고, 대시보드를 끄면 사라진다.
"""
import datetime as dt
import itertools
import json
import os
import re
import time
from collections import Counter, OrderedDict, defaultdict
from urllib.parse import quote

import jet
import pdftext
import xlw

try:
    import contract
except ImportError:
    contract = None

JSON, XLSX = jet.JSON, jet.XLSX
CHECKED = "2026-12-11"
ISA_SRC = ("ISA 530·500 — IAASB 2013 핸드북 원문으로 대조. 감사기준서는 ISA를 옮긴 것이라 문단 번호를 그대로 적음(국문 문단 표기는 대조하지 못함). "
           "ISA 500 개정안(공개초안)은 반영하지 않음.")
KEEP = 2
MAX_PDFS = 300
MAX_BYTES = 200 * 1024 * 1024
MAX_OCR_PAGES = 300
MIN_CHARS = 10
MAX_BAD = 0.2
MAX_SAMPLES = 5000
SHOW_WORDS = 3000
_FILES = OrderedDict()
_LAST = OrderedDict()

ROLES = ["no", "date", "cust", "amt", "file", "doc"]
ROLE_NAME = OrderedDict([("no", "번호"), ("date", "일자"), ("cust", "거래처"), ("amt", "금액"), ("file", "증빙 파일"), ("doc", "증빙 번호")])
_SYN = OrderedDict([
    ("no", ["표본번호", "샘플번호", "번호", "순번", "no", "전표번호", "전표no", "문서번호", "sampleno", "documentno", "voucherno"]),
    ("date", ["일자", "전표일자", "회계일자", "기표일자", "전기일", "거래일", "거래일자", "날짜", "매출일자", "매입일자", "작성일자", "발행일자",
              "date", "postingdate", "documentdate"]),
    ("cust", ["거래처", "거래처명", "거래처상호", "고객", "고객명", "매출처", "매입처", "상호", "공급받는자", "공급자", "업체", "업체명",
              "customer", "customername", "vendor", "vendorname"]),
    ("amt", ["금액", "표본금액", "장부금액", "장부가액", "공급가액", "합계금액", "매출액", "매입액", "거래금액", "amount", "bookvalue", "bookamount"]),
    ("file", ["증빙파일", "증빙파일명", "증빙", "파일", "파일명", "첨부", "첨부파일", "file", "filename", "attachment"]),
    ("doc", ["증빙번호", "송장번호", "승인번호", "세금계산서번호", "계산서번호", "인보이스번호", "invoiceno", "invoicenumber"]),
])
SYN = OrderedDict((r, [jet._norm(w) for w in ws]) for r, ws in _SYN.items())
ST_NAME = OrderedDict([("ok", "일치"), ("part", "일부"), ("miss", "못 찾음"), ("unseen", "못 봄")])
SRC_NAME = {"text": "글자층", "ocr": "글자 인식", "none": "글자 없음"}
DEFAULTS = dict(vat=False, days=3)
CORP = re.compile(r"\(\s*주\s*\)|㈜|주식회사|\(\s*유\s*\)|유한책임회사|유한회사|\(\s*재\s*\)|재단법인|\(\s*사\s*\)|사단법인|"
                  r"\bco\b\.?|\bltd\b\.?|\binc\b\.?|\bcorp\b\.?|corporation|limited|company", re.I)
_MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
_MONRX = r"(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?"
_DRX = [
    (re.compile(r"(?<!\d)((?:19|20)\d{2})\s?[-./]\s?(\d{1,2})\s?[-./]\s?(\d{1,2})(?!\d)"), "ymd"),
    (re.compile(r"(?<!\d)((?:19|20)\d{2})\s?년\s?(\d{1,2})\s?월\s?(\d{1,2})\s?일"), "ymd"),
    (re.compile(r"(?<!\d)((?:19|20)\d{2})(\d{2})(\d{2})(?!\d)"), "ymd"),
    (re.compile(r"(?<![\d.])(\d{2})\s?[.\-/]\s?(\d{2})\s?[.\-/]\s?(\d{2})(?![\d.])"), "yy"),
    (re.compile(r"(?<![\d.])(\d{1,2})\s?[-./]\s?(\d{1,2})\s?[-./]\s?((?:19|20)\d{2})(?!\d)"), "xy"),
    (re.compile(r"(?i)(?<![a-z])" + _MONRX + r"\s?(\d{1,2})(?:st|nd|rd|th)?,?\s?((?:19|20)\d{2})(?!\d)"), "mdy"),
    (re.compile(r"(?i)(?<!\d)(\d{1,2})(?:st|nd|rd|th)?\s?" + _MONRX + r",?\s?((?:19|20)\d{2})(?!\d)"), "dmy"),
]


def _sq(s):
    """맞대는 글: 글자·숫자만 남기고 소문자로 (띄어쓰기·괄호·쉼표·하이픈은 뺀다)."""
    return "".join(ch for ch in str(s or "").lower() if ch.isalnum())


def ckey(s):
    """거래처 이름 → 열쇠: (주)·주식회사·Co., Ltd. 같은 꼬리를 떼고 글자·숫자만."""
    return _sq(CORP.sub(" ", str(s or "")))


def _fkey(s):
    s = str(s or "").strip().lower().replace("\\", "/").rsplit("/", 1)[-1]
    s = re.sub(r"\.(pdf|jpg|jpeg|png|tif|tiff)$", "", s)
    return _sq(s)


def read_samples(name, data, cmap=None, sheet=None):
    """표본 목록 → (읽은 정보, 건 목록). 금액 열이 없으면 need만 채우고 건은 비워 돌려준다."""
    sh, sheets, rows = jet._open(name, data, sheet or None)
    if not sheet and sheets and "표본" in sheets and sh != "표본":
        sh, sheets, rows = jet._open(name, data, "표본")
    head = list(itertools.islice(rows, jet.HEAD_SCAN))
    hi, auto = jet._head(head, SYN, 1)
    if hi is None:
        hi = next((i for i, r in enumerate(head) if sum(1 for v in r if jet._txt(v)) >= 2), None)
        if hi is None:
            raise ValueError(f"표본 목록 {name}: 첫 {jet.HEAD_SCAN}줄에 글이 든 줄이 없습니다.")
        auto = {}
    heads = [jet._txt(v) for v in head[hi]]
    below = head[hi + 1:]
    if cmap:
        m = {r: int(j) for r, j in cmap.items() if r in ROLES and j not in (None, "", -1) and 0 <= int(j) < max(len(heads), 1)}
    else:
        m = dict(auto)
    info = dict(name=name, sheet=sh, sheets=sheets, head_row=hi + 1, cols=jet._cols(heads, below), map=m,
                roles=[[r, ROLE_NAME[r]] for r in ROLES], need=[] if "amt" in m else ["amt"], n=0, total=0, bad={})
    if info["need"]:
        return info, []

    def g(r, k):
        j = m.get(k)
        return r[j] if j is not None and j < len(r) else None

    recs, bad, tot = [], Counter(), 0
    for ln, r in enumerate(itertools.chain(below, rows), start=hi + 2):
        if not r or all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
            continue
        date = jet._date(g(r, "date")) if "date" in m else None
        first = next((jet._txt(v) for v in r if jet._txt(v)), "")
        if date is None and (jet._norm(first) in jet.TOTALW or jet._norm(first).startswith(("합계", "소계", "총계", "total"))):
            tot += 1
            continue
        amt, b = jet._amt(g(r, "amt"))
        if b:
            bad["금액"] += 1
        if "date" in m and date is None and jet._txt(g(r, "date")):
            bad["일자"] += 1
        recs.append(dict(ln=ln, no=jet._txt(g(r, "no")) if "no" in m else "", date=date, dtext=jet._txt(g(r, "date")) if "date" in m else "",
                         cust=jet._txt(g(r, "cust")) if "cust" in m else "", amt=amt, file=jet._txt(g(r, "file")) if "file" in m else "",
                         doc=jet._txt(g(r, "doc")) if "doc" in m else ""))
        if len(recs) > MAX_SAMPLES:
            raise ValueError(f"표본이 {MAX_SAMPLES:,}건을 넘습니다 — 나눠 넣어 주세요.")
    info.update(n=len(recs), total=tot, bad=dict(bad))
    return info, recs


def _ocr_why():
    if contract is None:
        return "웹판은 글자 인식을 하지 않습니다 — 글자가 없는 쪽(스캔)이나 풀 수 없는 글꼴로 된 쪽은 PC 대시보드에서 읽어 주세요"
    ok, why = contract.ocr_ready()
    return "" if ok else why


def read_pdf(fi, name, data, budget, ready=None):
    """PDF 한 편 → (쪽 목록, 알림, 글자 인식한 쪽 수). ready: 한 번 돌릴 때 글자 인식을 쓸 수 있는지 한 번만 묻도록 담아 두는 곳. 쪽: {f, n, W, H, src, lines, img}. 자리는 그 쪽 W·H에 대한 값 (글자층은 포인트, 글자 인식은 픽셀)."""
    try:
        tp = pdftext.read(data)
    except Exception:
        tp = []
    texty = lambda p: p["chars"] - p.get("bad", 0) >= MIN_CHARS and p.get("bad", 0) <= MAX_BAD * p["chars"]
    pages = [dict(f=fi, n=p["n"], W=float(p["w"]) or 1.0, H=float(p["h"]) or 1.0, src="text" if texty(p) else "none",
                  lines=p["lines"] if texty(p) else [], img=None) for p in tp]
    empty = [p for p in pages if p["src"] == "none"]
    if tp and not empty:
        return pages, "", 0
    ready = {} if ready is None else ready
    if "why" not in ready:
        ready["why"] = _ocr_why()
    why = ready["why"]
    count = len(tp) or len(re.findall(rb"/Type\s*/Page(?![s\w])", data))
    if why:
        if not tp:
            return [], "PDF를 읽지 못했습니다 — 암호가 걸렸거나 PDF가 아니거나, 글자가 없는 PDF입니다. " + why, 0
        return pages, f"글자가 없거나 풀 수 없는 글꼴인 쪽 {len(empty)}개는 읽지 못함 — {why}", 0
    if count > budget:
        if not tp:
            return [], f"글자 인식할 쪽이 한 번에 {MAX_OCR_PAGES}쪽을 넘어 읽지 않음 — 파일을 나눠 넣어 주세요", 0
        return pages, f"글자가 없거나 풀 수 없는 글꼴인 쪽 {len(empty)}개는 읽지 못함 — 글자 인식은 한 번에 {MAX_OCR_PAGES}쪽까지", 0
    try:
        op = contract.read_pdf(data)
    except Exception as e:
        msg = str(e) if isinstance(e, getattr(contract, "ContractError", ())) else "글자 인식을 하지 못했습니다"
        if not tp:
            return [], msg, 0
        return pages, f"글자가 없거나 풀 수 없는 글꼴인 쪽 {len(empty)}개는 읽지 못함 — {msg}", 0
    byn = {p["n"]: p for p in pages}
    out, done = [], 0
    for p in op:
        t = byn.get(p["n"])
        img = p.get("img") or None
        if t and t["src"] == "text":
            out.append(dict(t, img=img))
        elif p.get("failed") or not p.get("lines"):
            out.append(dict(f=fi, n=p["n"], W=float(p.get("w") or 1), H=float(p.get("h") or 1), src="none", lines=[], img=img))
        else:
            out.append(dict(f=fi, n=p["n"], W=float(p["w"]) or 1.0, H=float(p["h"]) or 1.0, src="ocr", lines=p["lines"], img=img))
            done += 1
    left = sum(1 for p in out if p["src"] == "none")
    return out, (f"글자를 읽지 못한 쪽 {left}개" if left else ""), done


def _index(pg):
    """쪽 → 찾기용 글. 낱말 사이는 빈칸, 줄 사이는 줄바꿈. 글자마다 어느 낱말인지 적어 둔다."""
    ix = pg.get("_ix")
    if ix:
        return ix
    parts, owner, starts, words, pos = [], [], [], [], 0
    for ln in pg["lines"]:
        first = True
        for w in ln:
            t = str(w[0])
            if not t:
                continue
            if not first:
                parts.append(" ")
                owner.append(-1)
                pos += 1
            first = False
            starts.append(pos)
            owner.extend([len(words)] * len(t))
            words.append(w)
            parts.append(t)
            pos += len(t)
        parts.append("\n")
        owner.append(-1)
        pos += 1
    text = "".join(parts)
    sq, sqi = [], []
    for i, ch in enumerate(text):
        lc = ch.lower()
        if len(lc) == 1 and lc.isalnum():
            sq.append(lc)
            sqi.append(i)
    dates = []
    for rx, kind in _DRX:
        for mm in rx.finditer(text):
            for d, amb in _dparse(mm, kind):
                weak = kind == "ymd" and mm.group(0).isdigit()
                dates.append((d, mm.start(), mm.end(), amb, weak))
    ix = pg["_ix"] = dict(text=text, owner=owner, starts=starts, words=words, sq="".join(sq), sqi=sqi, dates=dates,
                          nums=_nums(text, pg.get("src") == "ocr"))
    return ix


def _mkdate(y, m, d):
    try:
        return dt.date(int(y), int(m), int(d))
    except ValueError:
        return None


def _dparse(mm, kind):
    g = mm.groups()
    if kind == "ymd":
        d = _mkdate(*g)
        return [(d, False)] if d else []
    if kind == "yy":
        d = _mkdate(2000 + int(g[0]), g[1], g[2])
        return [(d, False)] if d else []
    if kind == "xy":
        a, b = _mkdate(g[2], g[0], g[1]), _mkdate(g[2], g[1], g[0])
        both = [x for x in (a, b) if x]
        amb = len(set(both)) > 1
        return [(x, amb) for x in dict.fromkeys(both)]
    if kind == "mdy":
        d = _mkdate(g[2], _MONTHS.index(g[0].lower()[:3]) + 1, g[1])
        return [(d, False)] if d else []
    if kind == "dmy":
        d = _mkdate(g[2], _MONTHS.index(g[1].lower()[:3]) + 1, g[0])
        return [(d, False)] if d else []
    return []


_NUMTOK = re.compile(r"(?<![\d,.])\d(?:[\d,.]*\d)?")
_STRICT = re.compile(r"\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?")
_DOTS3 = re.compile(r"\d{1,3}(?:[.,]\d{3})+")
_LASTDEC = re.compile(r"(\d{1,3}(?:[.,]\d{3})*)[.,](\d{2})")
_IDCH = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ-_/")


def _key(ip, frac):
    return (ip.lstrip("0") or "0", frac.rstrip("0"))


def _akey(v):
    """표본 금액 → 맞대는 열쇠 (정수 부분 글, 소수 부분 글). 음수는 절댓값."""
    ip, _, fr = f"{abs(v):.4f}".partition(".")
    return _key(ip, fr)


def _nums(text, loose):
    """쪽 글의 숫자 덩어리 → {열쇠: 첫 자리 (a, b)}. 세 자리 쉼표는 있어도 없어도, 소수점 아래 0은 있어도 없어도 같은 열쇠.
    양옆이 모두 영문자·하이픈·밑줄·빗금인 숫자(승인번호 '1c2d3e' · '-41000013-' 같은 번호 안)는 금액으로 보지 않는다.
    글자 인식한 쪽(loose)은 쉼표↔마침표를 잘못 읽는 일이 있어 1.234.000과 12,345,50도 받는다."""
    out = {}
    for mm in _NUMTOK.finditer(text):
        a, b = mm.start(), mm.end()
        if a > 0 and b < len(text) and text[a - 1] in _IDCH and text[b] in _IDCH:
            continue
        for k in _numkeys(mm.group(0), loose):
            out.setdefault(k, (a, b))
    return out


def _numkeys(t, loose):
    """숫자 덩어리 글 하나 → 맞대는 열쇠들 (⑲ 금융거래조회서도 씀)."""
    keys = []
    if _STRICT.fullmatch(t):
        ip, _, fr = t.replace(",", "").partition(".")
        keys.append(_key(ip, fr))
    if loose:
        if _DOTS3.fullmatch(t):
            keys.append(_key(re.sub(r"[.,]", "", t), ""))
        m2 = _LASTDEC.fullmatch(t)
        if m2:
            keys.append(_key(re.sub(r"[.,]", "", m2.group(1)), m2.group(2)))
    return keys


def _vat_alts(v):
    """부가세를 더한 금액과 뺀 금액 (원 단위 — 세액은 버림·반올림 둘 다)."""
    a = abs(v)
    if abs(a - round(a)) > 1e-6:
        return OrderedDict()
    ip = int(round(a))
    out = OrderedDict()
    for x in (ip + ip // 10, ip + (ip + 5) // 10):
        out.setdefault(x, "부가세를 더한 금액")
    for x in (round(ip * 10 / 11), ip * 10 // 11, -(-ip * 10 // 11)):
        out.setdefault(int(x), "부가세를 뺀 금액")
    out.pop(ip, None)
    return out


def _sq_find(ix, key, limit=3):
    out, at = [], 0
    while len(out) < limit:
        k = ix["sq"].find(key, at)
        if k < 0:
            break
        out.append((ix["sqi"][k], ix["sqi"][k + len(key) - 1] + 1))
        at = k + 1
    return out


def _boxes(ix, a, b, W, H):
    """글 [a, b) → 쪽 위 상자들 [x, y, 너비, 높이] (W·H에 대한 비율). 낱말의 일부만 맞으면 글자 수 비례로 자른다."""
    out = []
    for k in sorted({ix["owner"][i] for i in range(a, min(b, len(ix["owner"]))) if ix["owner"][i] >= 0}):
        t, x, y, w, h = ix["words"][k][:5]
        s0, L = ix["starts"][k], max(1, len(str(t)))
        s, e = max(a, s0) - s0, min(b, s0 + L) - s0
        out.append([round((x + w * s / L) / W, 4), round(y / H, 4), round(max(w * (e - s) / L, 1.0) / W, 4), round(max(h, 1.0) / H, 4)])
    return out


def _snip(ix, a, b, pad=60):
    t = ix["text"]
    s = max(t.rfind("\n", 0, a) + 1, a - pad)
    e = t.find("\n", b)
    e = min(e if e >= 0 else len(t), b + pad)
    return (("… " if s > 0 and t[s - 1] != "\n" else "") + t[s:e].strip() + (" …" if e < len(t) and t[e] != "\n" else "")).replace("\n", " ")


def _hit(ix, pg, a, b, how="exact", why=""):
    return dict(how=how, why=why, txt=ix["text"][a:b].replace("\n", " ").strip(), a=a, b=b,
                boxes=_boxes(ix, a, b, pg["W"], pg["H"]), snip=_snip(ix, a, b))


def _look(s, pg, o):
    """한 건 × 한 쪽 → (점수, 찾은 것)."""
    ix = _index(pg)
    h, score = {}, 0
    if s.get("akey"):
        sp = ix["nums"].get(s["akey"])
        if sp:
            h["amt"] = _hit(ix, pg, *sp)
            score += 4
        elif o["vat"]:
            for v, why in s["vat"].items():
                sp = ix["nums"].get((str(v), ""))
                if sp:
                    h["amt"] = _hit(ix, pg, *sp, "alt", f"{why} {v:,.0f}")
                    score += 3
                    break
    if s["date"]:
        ex = sorted((x for x in ix["dates"] if x[0] == s["date"]), key=lambda x: (x[4], x[1]))
        if ex:
            d, a, b, amb, weak = ex[0]
            h["date"] = _hit(ix, pg, a, b, "exact", "월/일 순서를 모양만으로는 가릴 수 없음" if amb else "")
            score += 2
        elif ix["dates"] and o["days"] > 0:
            d, a, b, amb, weak = min(ix["dates"], key=lambda x: (abs((x[0] - s["date"]).days), x[4], x[1]))
            gap = (d - s["date"]).days
            if abs(gap) <= o["days"]:
                h["date"] = _hit(ix, pg, a, b, "near", f"{d.isoformat()} ({gap:+d}일)")
                score += 1
    ck = ckey(s["cust"])
    if len(ck) >= 2:
        f = _sq_find(ix, ck, 1)
        if f:
            h["cust"] = _hit(ix, pg, *f[0])
            score += 2
    dk = _sq(s["doc"])
    if len(dk) >= 3:
        f = _sq_find(ix, dk, 1)
        if f:
            h["doc"] = _hit(ix, pg, *f[0])
            score += 2
    return score, h


def match(samples, pages, files, o):
    """건마다 가장 많이 맞는 쪽을 고르고 판정한다."""
    byfile = defaultdict(list)
    for pg in pages:
        byfile[pg["f"]].append(pg)
    fkeys = [(i, _fkey(f["name"])) for i, f in enumerate(files)]
    out = []
    for s in samples:
        r = dict(id=f"s{s['ln']}", ln=s["ln"], no=s["no"], date=s["date"].isoformat() if s["date"] else "", dtext=s["dtext"], cust=s["cust"],
                 amt=s["amt"], file=s["file"], doc=s["doc"], st="unseen", say=[], best=None, amt_pages=0, where=[])
        out.append(r)
        if s["amt"] is None or s["amt"] == 0:
            r["say"].append("표본 목록의 금액 칸이 비었거나 읽지 못함")
            continue
        s = dict(s, akey=_akey(s["amt"]), vat=_vat_alts(s["amt"]) if o["vat"] else {})
        cand = pages
        if s["file"]:
            k = _fkey(s["file"])
            fs = [i for i, fk in fkeys if fk and k and fk == k]
            if not fs:
                near = [files[i]["name"] for i, fk in fkeys if fk and k and (k in fk or fk in k)]
                r["say"].append(f"파일을 찾지 못함 — 이름 확인: {s['file']} (비슷한 이름 {', '.join(near[:3])}{' 외' if len(near) > 3 else ''})"
                                if near else f"넣지 않은 증빙 파일: {s['file']}")
                continue
            cand = [pg for i in fs for pg in byfile[i]]
        seen = [pg for pg in cand if pg["src"] != "none"]
        if not seen:
            r["say"].append("찾아볼 쪽에 읽을 글자가 없음 (스캔이거나 풀 수 없는 글꼴 — 글자 인식을 하지 못함)" if cand else "찾아볼 쪽이 없음")
            continue
        best, amt_where = None, []
        for pg in seen:
            sc, h = _look(s, pg, o)
            if "amt" in h:
                amt_where.append([pg["f"], pg["n"]])
            if sc and (best is None or sc > best[0]):
                best = (sc, pg, h)
        r["amt_pages"] = len(amt_where)
        r["where"] = amt_where[:20]
        if best is None:
            r["st"] = "miss"
            r["say"].append("금액 · 날짜 · 거래처를 모두 찾지 못함")
            continue
        sc, pg, h = best
        r["best"] = dict(f=pg["f"], fname=files[pg["f"]]["name"], n=pg["n"], src=pg["src"], hits=h)
        want = [("date", bool(s["date"]), "날짜"), ("cust", len(ckey(s["cust"])) >= 2, "거래처"), ("doc", len(_sq(s["doc"])) >= 3, "증빙 번호")]
        if "amt" not in h:
            r["st"] = "miss"
            got = [nm for k, w, nm in want if w and k in h]
            r["say"].append("금액을 찾지 못함" + (f" — {'·'.join(got)}가 있는 쪽을 보여 줌" if got else ""))
            continue
        r["st"] = "ok"
        if not s["date"] and s["dtext"]:
            r["st"] = "part"
            r["say"].append(f"표본 일자 '{s['dtext'][:20]}'를 날짜로 읽지 못해 날짜를 견주지 않음")
        if h["amt"]["how"] == "alt":
            r["st"] = "part"
            r["say"].append(f"금액을 {h['amt']['why']}으로 찾음")
        for k, w, nm in want:
            if not w:
                continue
            if k not in h:
                r["st"] = "part"
                r["say"].append(f"{nm}를 같은 쪽에서 찾지 못함" if k != "date" else
                                f"같은 날짜를 찾지 못함" + (f" (±{o['days']}일 안에도 없음)" if o["days"] > 0 else ""))
            elif h[k]["how"] == "near":
                r["st"] = "part"
                r["say"].append(f"날짜가 {h[k]['why']} 다름")
        if h.get("date", {}).get("why") and h["date"]["how"] == "exact":
            r["say"].append("날짜: " + h["date"]["why"])
        if r["amt_pages"] > 1:
            r["say"].append(f"같은 금액이 다른 쪽에도 있음 ({r['amt_pages']}쪽)")
    use = defaultdict(list)
    for r in out:
        b = r["best"]
        if b and "amt" in b["hits"] and r["st"] in ("ok", "part"):
            use[(b["f"], b["n"], b["hits"]["amt"]["a"])].append(r)
    for rs in use.values():
        if len(rs) > 1:
            for r in rs:
                others = [x["no"] or f"{x['ln']}째 줄" for x in rs if x is not r]
                r["st"] = "part"
                r["say"].append("같은 증빙 자리를 다른 건도 씀 (" + ", ".join(others[:5]) + (" …" if len(others) > 5 else "") + ")")
    return out


def _opts(x):
    o = dict(DEFAULTS)
    x = x or {}
    o["vat"] = bool(x.get("vat"))
    try:
        o["days"] = int(float(x.get("days") if x.get("days") not in (None, "") else DEFAULTS["days"]))
    except (TypeError, ValueError):
        raise ValueError("날짜 폭은 숫자로 넣어 주세요.") from None
    if not 0 <= o["days"] <= 60:
        raise ValueError("날짜 폭은 0~60일로 넣어 주세요.")
    return o


def _store(files):
    s = files.get("sample") if isinstance(files, dict) else None
    pdfs = files.get("pdfs") if isinstance(files, dict) else None
    if not s:
        raise ValueError("표본 목록 파일을 넣어 주세요.")
    if not pdfs:
        raise ValueError("증빙 PDF를 하나 이상 넣어 주세요.")
    if len(pdfs) > MAX_PDFS:
        raise ValueError(f"증빙 PDF는 한 번에 {MAX_PDFS}개까지 넣어 주세요.")
    F = dict(sample=dict(name=str(s.get("name") or "표본 목록"), data=jet._b64(s.get("b64")), cache=None), pdfs=[], pages=None, notes=None)
    total = 0
    for p in pdfs:
        data = jet._b64(p.get("b64"))
        total += len(data)
        if total > MAX_BYTES:
            raise ValueError(f"증빙 PDF 크기 합계가 {MAX_BYTES // 1024 // 1024}MB를 넘습니다 — 나눠 넣어 주세요.")
        F["pdfs"].append(dict(name=str(p.get("name") or "증빙.pdf"), data=data, size=len(data)))
    return F


def _pages(F):
    """증빙 PDF를 모두 읽는다 (한 번만 — 다시 돌릴 때는 읽어 둔 것을 쓴다)."""
    if F["pages"] is not None:
        return F["pages"], F["finfo"]
    pages, finfo, budget, ready = [], [], MAX_OCR_PAGES, {}
    for i, f in enumerate(F["pdfs"]):
        ps, note, done = read_pdf(i, f["name"], f["data"], budget, ready)
        budget -= done
        pages.extend(ps)
        c = Counter(p["src"] for p in ps)
        finfo.append(dict(i=i, name=f["name"], size=f["size"], pages=len(ps), text=c["text"], ocr=c["ocr"], none=c["none"], note=note,
                          err=not ps))
    F["pages"], F["finfo"] = pages, finfo
    return pages, finfo


def run(st):
    t0 = time.time()
    o = _opts(st.get("opts"))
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
    S = F["sample"]
    sig = json.dumps([st.get("map"), st.get("sheet")], sort_keys=True, default=str)
    if S["cache"] and S["cache"][0] == sig:
        info, recs = S["cache"][1]
    else:
        info, recs = read_samples(S["name"], S["data"], st.get("map") or None, st.get("sheet") or None)
        S["cache"] = (sig, (info, recs)) if not info["need"] else None
    base = dict(id=fid, sample=info, opts=o, made=dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    if info["need"]:
        base["need"] = [ROLE_NAME[r] for r in info["need"]]
        base["say"] = ["표본 목록에서 금액 열을 찾지 못했습니다 — 아래 열 맞추기에서 골라 주세요"]
        return base
    if not recs:
        raise ValueError("표본 목록에 읽을 줄이 없습니다.")
    pages, finfo = _pages(F)
    rows = match(recs, pages, finfo, o)
    say = []
    if info["total"]:
        say.append(f"표본 목록의 합계 줄 {info['total']:,}개를 뺌")
    for k, v in info["bad"].items():
        say.append(f"표본 목록의 {k} 칸 {v:,}곳을 읽지 못해 빈 칸으로 둠")
    for f in finfo:
        if f["note"]:
            say.append(f"{f['name']}: {f['note']}")
    if "file" not in info["map"]:
        say.append("표본 목록에 증빙 파일 열이 없어 건마다 넣은 모든 파일에서 찾음")
    cnt = Counter(r["st"] for r in rows)
    rid = f"{fid}-{int(time.time() * 1000) % 100000:x}"
    R = dict(base, rid=rid, files=finfo, rows=rows, say=say, count={k: cnt.get(k, 0) for k in ST_NAME},
             pages_n=len(pages), sec=round(time.time() - t0, 1))
    _LAST[rid] = R
    while len(_LAST) > KEEP:
        _LAST.popitem(last=False)
    return R


def page(fid, f, n):
    return page_view(_FILES.get(str(fid or "")), f, n)


def image(fid, f, n):
    return page_image(_FILES.get(str(fid or "")), f, n)


def page_view(F, f, n):
    """쪽 보기 — 낱말과 자리(W·H에 대한 비율). 그림이 있으면(PC) img = True. F: 읽어 둔 파일 묶음 (⑲도 같은 모양으로 넘긴다)."""
    if not F or F["pages"] is None:
        raise ValueError("넣은 파일이 메모리에 없습니다 — [대사하기]를 다시 눌러 주세요.")
    pg = next((p for p in F["pages"] if p["f"] == int(f) and p["n"] == int(n)), None)
    if pg is None:
        raise ValueError("그 쪽이 없습니다.")
    W, H = pg["W"], pg["H"]
    words = [[str(w[0]), round(w[1] / W, 4), round(w[2] / H, 4), round(w[3] / W, 4), round(w[4] / H, 4)]
             for ln in pg["lines"] for w in ln][:SHOW_WORDS]
    can = bool(pg["img"]) or (contract is not None and os.name == "nt")
    return dict(f=pg["f"], n=pg["n"], W=W, H=H, src=pg["src"], words=words, img=can)


def page_image(F, f, n):
    """쪽 그림 (PC만) — 글자 인식한 파일은 그때 그린 그림, 글자층 PDF는 처음 볼 때 그 파일을 한 번 그려 둔다 (저장하지 않음)."""
    if not F or F["pages"] is None:
        raise ValueError("넣은 파일이 메모리에 없습니다.")
    f, n = int(f), int(n)
    pg = next((p for p in F["pages"] if p["f"] == f and p["n"] == n), None)
    if pg is None:
        raise ValueError("그 쪽이 없습니다.")
    if not pg["img"]:
        if contract is None:
            raise ValueError("쪽 그림은 PC 대시보드에서만 그립니다.")
        drawn = {p["n"]: p.get("img") for p in contract.ocr_pdf(F["pdfs"][f]["data"], ocr=False)}
        for p in F["pages"]:
            if p["f"] == f and not p["img"]:
                p["img"] = drawn.get(p["n"]) or None
    if not pg["img"]:
        raise ValueError("이 쪽 그림을 그리지 못했습니다.")
    return pg["img"]


def criteria():
    return dict(
        checks=[
            dict(name="금액", how="표본 금액과 같은 숫자가 쪽 글에 있는지 — 세 자리 쉼표·원 표시·괄호와 소수점 아래 0은 상관없이. 음수는 절댓값으로. "
                                 "글자 인식한 쪽은 쉼표가 마침표로 읽힌 것도 같게 봄",
                 diff="없으면 '못 찾음'. 부가세를 더한 금액(×1.1, 세액 버림·반올림)·뺀 금액(÷1.1)은 '부가세 금액도 찾기'를 고른 때만 찾고 '일부'로 둠"),
            dict(name="날짜", how="2025-03-05 · 2025.3.5 · 2025/03/05 · 2025년 3월 5일 · 20250305(세금계산서 승인번호 앞 8자리 포함) · 25.03.05 · 3/5/2025 · "
                                 "5/3/2025 · Mar 5, 2025 · 5 March 2025 모양을 모두 날짜로 읽어 같은 날을 찾음",
                 diff="같은 날이 없고 '날짜 폭' 안의 날짜가 있으면 '일부'(며칠 차이인지 적음), 그것도 없으면 '일부'(날짜 못 찾음). 3/5/2025처럼 월·일 순서를 가릴 수 없으면 적어 둠"),
            dict(name="거래처", how="표본의 거래처 이름에서 (주)·주식회사·Co., Ltd.·띄어쓰기·문장부호를 뺀 글이 쪽 글(띄어쓰기·문장부호 뺌) 안에 있는지 — 두 글자 이상일 때만",
                 diff="같은 쪽에 없으면 '일부'. 약칭·영문 이름처럼 다르게 적힌 것은 잇지 않음"),
            dict(name="증빙 번호", how="표본 목록에 증빙 번호(송장·승인번호 등) 열이 있으면 같은 글(띄어쓰기·하이픈 뺌)이 쪽 글 안에 있는지 — 세 글자 이상일 때만",
                 diff="같은 쪽에 없으면 '일부'"),
            dict(name="쪽 고르기", how="건마다 증빙 파일 열의 이름과 같은 파일에서(확장자 · 띄어쓰기 · 기호는 빼고 견줌 — 매출_1과 매출_10은 다른 파일. "
                                    "열이 비었으면 넣은 모든 파일에서) 쪽마다 점수를 매겨 가장 높은 쪽 — 금액 4 · 부가세 금액 3 · 날짜 2 · "
                                    "날짜 폭 안 1 · 거래처 2 · 증빙 번호 2. 같으면 앞 파일 · 앞 쪽",
                 diff="모두 찾으면 '일치'. 같은 금액이 다른 쪽에도 있으면 쪽 수를 적음"),
            dict(name="같은 증빙을 두 건이 씀", how="두 건 이상이 같은 파일 · 같은 쪽 · 같은 금액 자리를 골랐는지",
                 diff="'일부'로 두고 다른 건 번호를 적음"),
        ],
        verdicts=[dict(k="ok", name="일치", say="금액과 표본 목록에 있는 날짜 · 거래처 · 증빙 번호를 한 쪽에서 모두 찾음"),
                  dict(k="part", name="일부", say="금액은 찾았으나 날짜 · 거래처 · 증빙 번호 가운데 못 찾은 것이 있거나, 부가세 금액으로 찾았거나, 같은 증빙을 다른 건도 씀"),
                  dict(k="miss", name="못 찾음", say="글자가 있는 쪽 어디에도 그 금액이 없음 — 거래처 · 날짜가 있는 쪽이 있으면 그 쪽을 보여 줌"),
                  dict(k="unseen", name="못 봄", say="표본 금액이 없음 · 증빙 파일을 넣지 않았거나 이름이 같은 파일이 없음(비슷한 이름은 알려 줌) · 찾아볼 쪽에 읽을 글자가 없음(스캔이거나 풀 수 없는 글꼴인데 글자 인식을 못 함)")],
        why=[dict(p="ISA 530 문단 9", say="표본으로 고른 건마다 목적에 맞는 감사절차를 수행해야 함"),
             dict(p="ISA 530 문단 11", say="고른 건에 설계한 절차나 알맞은 대체 절차를 적용할 수 없으면(예: 증빙을 잃어버림) 세부테스트에서는 왜곡표시로 봄"),
             dict(p="ISA 500 문단 11", say="한 출처의 증거가 다른 출처와 맞지 않으면 절차를 어떻게 바꾸거나 더할지 정하고 다른 부분에 미칠 영향을 생각해야 함")],
        roles=[dict(role=ROLE_NAME[r], ex=" · ".join(_SYN[r][:6]), need=r == "amt") for r in ROLES],
        opts=[dict(name="날짜 폭", say=f"기본 {DEFAULTS['days']}일 — 같은 날이 없을 때 이 날수 안의 날짜를 '며칠 차이'로 보여 줌. 0이면 같은 날만"),
              dict(name="부가세 금액도 찾기", say="기본 끔 — 켜면 표본 금액에 부가세를 더한 금액 · 뺀 금액도 찾고 '일부'로 둠 (공급가액과 합계금액이 섞인 표본일 때)")],
        read=["글자가 들어 있는 PDF(워드 · 한글 · 전자세금계산서에서 만든 것)는 글자를 그대로 읽어 숫자를 틀리지 않음",
              "글자가 없는 쪽(스캔)과 풀 수 없는 글꼴로 된 쪽(글자의 2할 넘게 �로 읽힘)은 PC판에서만 윈도우 한국어 글자 인식으로 읽음 — 숫자를 틀리게 읽을 수 있으니 칠한 자리를 그림으로 확인. 웹판은 그 쪽을 '글자 없음'으로 둠",
              f"글자 인식은 한 번에 {MAX_OCR_PAGES}쪽까지 · 증빙 PDF는 {MAX_PDFS}개 · 합계 {MAX_BYTES // 1024 // 1024}MB까지",
              "⑩ 표본감사 조서 엑셀을 넣으면 '표본' 시트를 읽음. 제목 줄은 첫 30줄에서 찾고, 모르는 제목이면 '열 맞추기'에서 고름"],
        skip=["증빙이 진짜인지(위조 · 변조), 승인 · 서명 · 날인이 있는지 — 눈으로 확인",
              "증빙 안의 품목 · 수량 · 단가 · 세액 계산이 맞는지 (서류끼리 맞대기는 ⑰ 매출 3-way 대사)",
              "금액이 여러 장에 나뉘어 적힌 것을 더해 맞추기",
              "칠한 PDF 파일을 따로 만들지 않음 — 화면에서 칠한 자리를 보여 주고, 조서 엑셀에 파일 · 쪽 · 찾은 글을 적음",
              "그림 파일(JPG · PNG)과 엑셀 증빙 — PDF만 읽음"],
        src=ISA_SRC, checked=CHECKED,
    )


def _htxt(r, k):
    b = r["best"]
    h = b["hits"].get(k) if b else None
    if not h:
        return ""
    return h["txt"] + (f" ({h['why']})" if h.get("why") else "")


def xlsx(rid, marks):
    R = _LAST.get(str(rid or ""))
    if not R:
        raise ValueError("결과가 메모리에 없습니다 — [대사하기]를 다시 눌러 주세요 (대시보드를 다시 켜거나 결과를 여러 번 새로 만들면 지워집니다).")
    marks = marks or {}
    o = R["opts"]
    bk = xlw.Book()
    s = bk.sheet("요약", widths=[26, 100])
    s.row(["증빙 대사 — 표본 건마다 증빙 PDF에서 금액 · 날짜 · 거래처 찾기"], ["title"])
    s.blank()
    si = R["sample"]
    cols = " · ".join(f"{ROLE_NAME[r]}={next((c['head'] for c in si['cols'] if c['j'] == j), j)}" for r, j in si["map"].items())
    for k, v in (("만든 시각", R["made"]), ("만든 곳", "대시보드 ⑱ 증빙 대사"),
                 ("표본 목록", f"{si['name']}{' · ' + si['sheet'] if si['sheet'] else ''} · {si['head_row']}째 줄 제목 · {si['n']:,}건 · 열: {cols}"),
                 ("증빙 PDF", f"{len(R['files'])}개 · {R['pages_n']:,}쪽"),
                 ("날짜 폭", f"{o['days']}일"), ("부가세 금액도 찾기", "켬" if o["vat"] else "끔")):
        s.row([k, v], ["b", ""])
    s.blank()
    s.head(["판정", "건수"])
    for k, nm in ST_NAME.items():
        s.row([nm, R["count"][k]], ["b", "num"])
    n_ok = sum(1 for m in marks.values() if m.get("ok"))
    s.row(["확인함 표시", n_ok], ["b", "num"])
    for x in R["say"]:
        s.row(["알림", x], ["b", ""])

    s = bk.sheet("증빙 대사", widths=[8, 14, 12, 22, 16, 10, 40, 26, 6, 10, 24, 18, 22, 18, 8, 8, 30], freeze=1, filt=True)
    s.head(["줄", "번호", "일자", "거래처", "금액", "판정", "까닭", "증빙 파일", "쪽", "읽은 방법", "찾은 금액", "찾은 날짜", "찾은 거래처", "찾은 증빙 번호",
            "같은 금액 쪽 수", "확인함", "메모"])
    for r in R["rows"]:
        b = r["best"] or {}
        m = marks.get(r["id"]) or {}
        s.row([r["ln"], r["no"], r["date"] or r["dtext"], r["cust"], r["amt"], ST_NAME[r["st"]], " · ".join(r["say"]), b.get("fname", ""), b.get("n", ""),
               SRC_NAME.get(b.get("src"), ""), _htxt(r, "amt"), _htxt(r, "date"), _htxt(r, "cust"), _htxt(r, "doc"), r["amt_pages"],
               "○" if m.get("ok") else "", m.get("memo") or ""],
              ["num", "", "", "", "num", "", "", "", "num", "", "", "", "", "", "num", "", ""])

    s = bk.sheet("증빙 파일", widths=[40, 12, 8, 10, 10, 10, 50], freeze=1)
    s.head(["파일", "크기(KB)", "쪽", "글자층", "글자 인식", "글자 없음", "알림"])
    for f in R["files"]:
        s.row([f["name"], round(f["size"] / 1024), f["pages"], f["text"], f["ocr"], f["none"], f["note"]], ["", "num", "num", "num", "num", "num", ""])

    c = criteria()
    s = bk.sheet("기준", widths=[22, 80, 70])
    s.head(["찾는 것", "어떻게", "차이로 보는 것"])
    for x in c["checks"]:
        s.row([x["name"], x["how"], x["diff"]])
    s.blank()
    s.head(["판정", "뜻", ""])
    for x in c["verdicts"]:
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
    return bk.bytes(), f"증빙대사_{R['made'][:10]}.xlsx"


def route(method, path, q, body):
    if path == "/api/vouch/rules":
        return 200, criteria(), JSON, None
    if method == "GET" and path == "/api/vouch/page":
        return 200, page(q.get("id"), q.get("f", 0), q.get("n", 1)), JSON, None
    if method == "GET" and path == "/api/vouch/img":
        return 200, image(q.get("id"), q.get("f", 0), q.get("n", 1)), "image/jpeg", {"Cache-Control": "no-store"}
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/vouch/run":
        return 200, run(st), JSON, None
    if path == "/api/vouch/xlsx":
        data, name = xlsx(st.get("id"), st.get("marks"))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
