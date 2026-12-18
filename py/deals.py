"""M&A 공시 연표 — 한 회사의 합병·분할·주식교환·양수도·지분 취득과 처분·경영권 계약 공시를 날짜순으로 놓는다 (탭 ㉕).

회사와 기간을 넣으면 공시 목록에서 거래에 관한 공시만 고르고, 원문의 양식 칸에서 무엇을·누구와·얼마에·언제를 그대로 옮긴다.
칸을 못 찾으면 비워 두고 '읽지 못함'이라 적는다 — 값을 짐작해 채우지 않는다.
정정 공시는 처음 공시의 줄에 합치고 가장 최근 정정본의 값을 쓴다 (짝은 제목·원문에 적힌 제출일, 여럿이면 대상 이름까지).
같은 거래를 거래소 공시와 주요사항보고서로 두 번 낸 것은 한 줄로 합친다 (방향·대상·금액이 모두 같고 열흘 안일 때만).

지분 취득·처분 공시에는 산 값(또는 판 값)·주식 수·발행주식총수와 대상 회사의 요약 재무가 같이 적혀 있다.
이것으로 지분 100%로 환산한 값과 자본총계·매출액·당기순이익 배수를 낸다. 새 주식을 받는 거래, 발행주식총수가 취득(처분) 뒤 지분율과 맞지 않는 공시,
요약 재무에서 자산 − 부채 = 자본이 맞지 않는 공시는 계산하지 않고 까닭을 적는다.

읽는 것: 기업개황 1회, 공시 목록 4회 안팎(주요사항보고서·거래소공시·합병등종료보고서·공개매수), 거래 공시의 원문(공시마다 1회, 한 번에 DOC_CAP건).
"""
import datetime as dt
import json
import re
from urllib.parse import quote

import dart
import funds
import kfin
import listing
import screen
import subseq

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
DOC_CAP = 30
PAGES = 6
LISTS = [("B", None, "주요사항보고서"), ("I", None, "거래소공시"), ("E", "E003", "합병등종료보고서"), ("D", "D004", "공개매수")]
GROUPS = {"mna": "합병·분할·교환", "biz": "영업·자산", "stake": "지분·사채권", "ctrl": "경영권"}

KINDS = [
    (r"합병등종료보고서", "done", "종료 보고", "mna"),
    (r"분할합병결정", "split", "분할합병", "mna"),
    (r"(?<!주식)(?<!액면)분할결정", "split", "회사분할", "mna"),
    (r"합병결정", "merge", "합병", "mna"),
    (r"(?:주식의?)?포괄적(?:교환|이전)|주식교환|주식이전", "swap", "주식교환·이전", "mna"),
    (r"영업양수", "biz_in", "영업 양수", "biz"),
    (r"영업양도", "biz_out", "영업 양도", "biz"),
    (r"유형자산(?:양수|취득)", "as_in", "유형자산 취득", "biz"),
    (r"유형자산(?:양도|처분)", "as_out", "유형자산 처분", "biz"),
    (r"타법인주식및출자증권(?:취득|양수)", "st_in", "지분 취득", "stake"),
    (r"타법인주식및출자증권(?:처분|양도)", "st_out", "지분 처분", "stake"),
    (r"사채권양수", "bd_in", "사채권 양수", "stake"),
    (r"사채권양도", "bd_out", "사채권 양도", "stake"),
    (r"최대주주변경을수반하는주식양수도", "ctrl", "최대주주 변경 계약", "ctrl"),
    (r"경영권변경", "ctl2", "경영권 변경 계약", "ctrl"),
    (r"공개매수신고서", "tender", "공개매수", "ctrl"),
    (r"^최대주주(?:의)?변경(?!을)", "owner", "최대주주 변경", "ctrl"),
]
SIDE = {"biz_in": 1, "as_in": 1, "st_in": 1, "bd_in": 1, "biz_out": -1, "as_out": -1, "st_out": -1, "bd_out": -1}

N = r"(\d[\d,]*)(?![\d,.])"
P = r"(-?\d[\d,]*(?:\.\d+)?)(?![\d,])"
D = r"(\d{4}\s*[-.년]\s*\d{1,2}\s*[-.월]\s*\d{1,2}\s*일?)"
WON, STK, PC = r"\s*\(\s*원\s*\)\s*(?:\(\s*[A-Z]\s*\)\s*)?", r"\s*\(\s*주\s*\)\s*", r"\s*\(\s*%\s*\)\s*(?:\(\s*[A-Z]\s*/\s*[A-Z]\s*\)\s*)?"
TO = r"(?=\s+\d{1,2}\.\s|\s+-\s*[가-힣]|\s*$)"
BOARD = ("board", "이사회 결의일", "date", r"(이사회\s*결의일\s*(?:\(\s*결정일\s*\))?)\s*" + D)
VAL = [("val", "외부평가기관", "text", r"(외부평가기관의\s*명칭)\s+(.+?)\s+외부평가\s*기간"), ("opin", "외부평가 의견", "text", r"(외부평가\s*의견)\s+(.+?)(?=\s+\d{1,2}\.\s*[가-힣]|\s*$)")]
WHO = [("who", "거래상대방", "text", r"(거래\s*상대방\s+회사명\s*\(\s*성명\s*\))\s+(.+?)\s+자본금"), ("rel", "회사와의 관계", "text", r"본점\s*소재지\s*\(\s*주소\s*\)\s.{0,120}?(회사와의\s*관계)\s+(.+?)" + TO)]
A = r"(?:양수|취득|양도|처분)"
SPEC = {
    "merge": [("way", "합병 방법", "text", r"(합병\s*방법)\s+(.+?)\s+-\s*합병\s*형태"), ("form", "합병 형태", "text", r"(합병\s*형태)\s+(\S+)"),
              ("who", "합병상대회사", "text", r"(합병\s*상대\s*회사)\s+회사명\s+(.+?)\s+주요\s*사업"), ("rel", "회사와의 관계", "text", r"(회사와의\s*관계)\s+(.+?)\s+최근\s*사업\s*연도"),
              ("ratio", "합병비율", "ratio", r"\d\.\s*(합병\s*비율)\s+(.+?)(?=\s+-\s*기업인수목적|\s+5\.\s|\s*$)"), ("new", "합병신주 (보통주, 주)", "num", r"(합병\s*신주의\s*종류와\s*수\s*\(\s*주\s*\))\s*보통\s*주식\s*" + N),
              ("day", "합병기일", "date", r"(합병\s*기일)\s+" + D), ("meet", "주주총회 예정일", "date", r"(주주총회\s*예정\s*일자)\s+" + D), ("put", "주식매수청구 예정가격 (원)", "num", r"(매수\s*예정\s*가격)\s+" + N), BOARD] + VAL,
    "split": [("way", "분할 방법", "text", r"(분할(?:합병)?\s*방법)\s+(.+?)\s+2\.\s*분할"), ("who", "분할설립회사", "text", r"(분할\s*설립\s*회사)\s+회사명\s+(.+?)\s+설립\s*시"),
              ("ratio", "분할비율", "ratio", r"\d\.\s*(분할\s*비율)\s+(.+?)(?=\s+5\.\s|\s*$)"), ("day", "분할기일", "date", r"(분할\s*기일)\s+" + D),
              ("meet", "주주총회 예정일", "date", r"(주주총회\s*예정\s*일자)\s+" + D), ("relist", "재상장 신청", "text", r"(재상장\s*신청\s*여부)\s+(\S+)"), BOARD],
    "swap": [("form", "형태", "text", r"(교환\s*[ㆍ·]\s*이전\s*형태)\s+(\S+)"), ("who", "대상 법인", "text", r"(대상\s*법인)\s+(?:가\.\s*)?회사명\s+(.+?)\s+(?:나\.\s*)?대표자"),
             ("rel", "회사와의 관계", "text", r"(회사와의\s*관계)\s+(.+?)\s+(?:마\.\s*)?발행\s*주식"), ("ratio", "교환·이전 비율", "ratio", r"\d\.\s*(교환\s*[ㆍ·]\s*이전\s*비율)\s+(.+?)(?=\s+4\.\s|\s*$)"),
             ("day", "교환·이전일", "date", r"(교환\s*[ㆍ·]\s*이전\s*일자)\s+" + D), ("meet", "주주총회 예정일", "date", r"(주주총회\s*예정\s*일자)\s+" + D), BOARD] + VAL,
    "biz": [("obj", "대상 영업", "text", r"((?:양수|양도)\s*영업)\s+(.+?)\s+2\.\s"), ("amt", "양수(양도)가액 (원)", "num", r"((?:양수|양도)\s*가액)" + WON + N),
            ("aw", "자산 비중 (%)", "pct", r"(자산액)\s+[\d,]+\s+[\d,]+\s+" + P), ("sw", "매출 비중 (%)", "pct", r"(매출액)\s+[\d,]+\s+[\d,]+\s+" + P),
            *WHO, ("day", "양수(양도)기준일", "date", r"((?:양수|양도)\s*기준일)\s+" + D), ("why", "목적", "text", r"((?:양수|양도)\s*목적)\s+(.+?)\s+\d\.\s"), BOARD] + VAL,
    "as": [("obj", "대상 자산", "text", r"(자산명|" + A + r"\s*물건의?\s*구분|" + A + r"\s*목적물)\s+(.+?)\s+(?:2\.|-)\s"), ("amt", "금액 (원)", "num", r"(" + A + r"\s*(?:금액|가액))" + WON + N),
           ("eq", "자산총액 대비 (%)", "pct", r"(자산\s*총액\s*대비)" + PC + P), *WHO, ("day", "기준일", "date", r"(" + A + r"\s*(?:기준일|예정\s*일자))\s+" + D), ("why", "목적", "text", r"(" + A + r"\s*목적)\s+(.+?)\s+\d\.\s"), BOARD] + VAL,
    "st": [("obj", "대상 회사", "text", r"(발행\s*회사)\s+회사명\s*(?:\(\s*국적\s*\))?\s+(.+?)\s+(?:국적|대표\s*(?:이사|자))"), ("amt", "금액 (원)", "num", r"(" + A + r"\s*금액)" + WON + N),
           ("sh", "주식 수", "num", r"(" + A + r"\s*주식\s*수)" + STK + N), ("tot", "발행주식총수", "num", r"(발행\s*주식\s*총수)" + STK + N), ("eq", "자기자본 대비 (%)", "pct", r"(자기\s*자본\s*대비)" + PC + P),
           ("own", "거래 뒤 소유주식 수", "num", r"(소유\s*주식\s*수)" + STK + N), ("pct", "거래 뒤 지분율 (%)", "pct", r"(지분\s*비율)" + PC + P),
           ("how", "방법", "text", r"\d\.\s*(" + A + r"\s*방법)\s+(.+?)\s+5\.\s"), ("pay", "대금 지급", "text", r"(거래\s*대금\s*지급)\s+(.+?)\s+8\.\s"), *WHO, ("day", "예정일", "date", r"(" + A + r"\s*예정\s*일자)\s+" + D),
           ("why", "목적", "text", r"(" + A + r"\s*목적)\s+(.+?)\s+\d\.\s"), BOARD] + VAL,
    "bd": [("obj", "사채권", "text", r"(사채권의\s*(?:종류|명칭))\s+(.+?)" + TO), ("amt", "금액 (원)", "num", r"(" + A + r"\s*(?:금액|가액))" + WON + N), ("eq", "자기자본 대비 (%)", "pct", r"(자기\s*자본\s*대비)" + PC + P),
           *WHO, ("day", "예정일", "date", r"(" + A + r"\s*예정\s*일자)\s+" + D), BOARD] + VAL,
    "ctrl": [("obj", "변경 예정 최대주주", "text", r"(변경\s*예정\s*최대\s*주주)\s+(.+?)\s+-\s*변경"), ("sell", "양도인", "text", r"-\s*(양도인)\s+(.+?)\s+회사와의"), ("who", "양수인", "text", r"-\s*(양수인)\s+(.+?)\s+회사와의"),
             ("amt", "양수도 대금 (원)", "num", r"(양수도\s*대금)" + WON + N), ("sh", "양수도 주식 수", "num", r"(양수도\s*주식\s*수)" + STK + N), ("ps", "1주당 가액 (원)", "num", r"(1\s*주당\s*가액)" + WON + N),
             ("pct", "예정 소유비율 (%)", "pct", r"(예정\s*소유\s*비율)" + PC + P), ("day", "변경 예정일", "date", r"(변경\s*예정\s*일자)\s+" + D), ("board", "계약일", "date", r"(계약\s*일자)\s+" + D)],
    "ctl2": [("obj", "계약의 목적물", "text", r"(계약의\s*목적물)\s+(.+?)\s+(?:의무\s*보유|-\s*의무|양수도)"), ("sell", "양도인", "text", r"(양도인)\s+(.+?)\s+회사와의"), ("who", "양수인", "text", r"(양수인)\s+(.+?)\s+회사와의"),
             ("amt", "양수도 대금 (원)", "num", r"(양수도\s*대금)" + WON + N), ("board", "계약일", "date", r"(계약\s*일자)\s+" + D)],
    "owner": [("sell", "변경 전 최대주주", "text", r"(변경\s*전\s*최대\s*주주\s*등)\s+(.+?)\s+소유\s*주식"), ("p0", "변경 전 소유비율 (%)", "pct", r"변경\s*전\s*최대.{0,160}?(소유\s*비율)" + PC + P),
              ("who", "변경 후 최대주주", "text", r"(변경\s*후\s*최대\s*주주\s*등)\s+(.+?)\s+소유\s*주식"), ("pct", "변경 후 소유비율 (%)", "pct", r"변경\s*후\s*최대.{0,160}?(소유\s*비율)" + PC + P),
              ("why", "변경 사유", "text", r"\d\.\s*(변경\s*사유)\s+(.+?)" + TO), ("day", "변경일", "date", r"\d\.\s*(변경\s*일자)\s+" + D)],
    "done": [], "tender": [],
}
NEED = {"merge": ("who", "ratio"), "split": ("way",), "swap": ("who", "ratio"), "biz": ("amt",), "as": ("amt",), "st": ("obj", "amt"), "bd": ("amt",), "ctrl": ("who", "amt"), "ctl2": ("who",), "owner": ("who",)}
_OFF = re.compile(r"철회|해제|해지|취소")
_SUM = re.compile(r"요약\s*재무\s*상황\s*】?\s*\]?\s*\(\s*단위\s*[:：]\s*(백만\s*원|천\s*원|원|억\s*원)\s*\)\s*구\s*분\s*자산\s*총계\s*부채\s*총계\s*자본\s*총계\s*자본금\s*매출액\s*당기\s*순이익.{0,30}?당해\s*[연년]도\s+((?:\(?-?[\d,]+\)?\s+){6})")
UNIT = {"원": 1, "천원": 1e3, "백만원": 1e6, "억원": 1e8}
_NEWSH = re.compile(r"유상\s*증자|신주\s*(?:인수|취득|발행)|제\s*3\s*자\s*배정|현물\s*출자|신규\s*(?:설립|출자)|출자\s*전환|주금\s*납입")


def spec_of(key):
    return SPEC.get(key) or SPEC.get(key.split("_")[0]) or []


def kind_of(title):
    s = subseq._bare(title)
    if re.search(r"담보제공|공급계약", s):
        return None
    for pat, key, name, g in KINDS:
        if re.search(pat, s):
            return {"key": key, "name": name, "g": g}
    return None


def _iso(s):
    m = re.match(r"(\d{4})\D+(\d{1,2})\D+(\d{1,2})", s)
    try:
        return dt.date(*map(int, m.groups())).isoformat()
    except (AttributeError, ValueError):
        return None


def _ratio(s):
    """비율 칸의 글 → '1 : 0.1876' 모양만 떼거나, 없으면 글 앞머리."""
    m = re.search(r"\d[\d,.]*\s*[:：대]\s*\d[\d,.]*\d|\d[\d,.]*\s*[:：]\s*\d[\d,.]*", s)
    if not m:
        return subseq._clip(s, 70), None
    who = re.fullmatch(r"\s*([^=]{2,70}?)\s*=\s*", s[:m.start()])
    return (who.group(1) + " = " if who else "") + re.sub(r"\s*[:：대]\s*", " : ", m.group(0)), m.group(0)


def fields(key, t):
    """본문 글 → {칸 열쇠: {label, v, kind, marks}} — 칸이 없거나 '-'면 넣지 않는다 ('-'로 적힌 칸 이름은 blank에)."""
    out, blank = {}, []
    for k, label, kind, pat in spec_of(key):
        m = re.search(pat, t)
        if not m:
            continue
        lab, raw = re.sub(r"\s+", " ", m.group(1)).strip(), m.group(2).strip()
        if kind in ("num", "pct"):
            v = dart.num(raw)
            mk = listing._mark(m.group(1), raw)
        elif kind == "date":
            v, mk = _iso(raw), listing._mark(m.group(1), raw)
        elif re.fullmatch(r"[-–\s.]*|해당\s*사항\s*없음\.?|미해당|해당\s*없음\.?", raw):
            blank.append(k)
            continue
        elif kind == "ratio":
            v, hit = _ratio(raw)
            mk = listing._mark(m.group(1), hit or raw[:18].strip())
        else:
            v, mk = subseq._clip(raw, 160), listing._mark(m.group(1), raw[:18].strip())
        if v is not None:
            out[k] = {"label": label, "v": v, "kind": kind, "lab": lab, "mark": mk}
    if "amt" not in out and re.search(r"(?:금액|가액|대금)" + WON + r"-(?=\s|$)", t):
        blank.append("amt")
    return out, blank


def summary(t):
    """'발행회사의 요약 재무상황' 당해연도 → {assets, liab, eq, cap, rev, ni, unit, raw} (원). 자산 − 부채 = 자본이 안 맞으면 None과 까닭."""
    m = _SUM.search(t)
    if not m:
        return None, "대상 회사의 요약 재무를 읽지 못함"
    raw = m.group(2).split()
    unit = UNIT[re.sub(r"\s", "", m.group(1))]
    v = [(-1 if x.startswith("(") else 1) * dart.num(x.strip("()")) for x in raw]
    if abs(v[0] - v[1] - v[2]) > max(2, abs(v[0]) * 1e-4):
        return None, "요약 재무의 자산 − 부채가 자본과 맞지 않음"
    a, li, e, cap, rev, ni = (x * unit for x in v)
    return {"assets": a, "liab": li, "eq": e, "cap": cap, "rev": rev, "ni": ni, "unit": re.sub(r"\s", "", m.group(1)), "raw": raw}, None


def multiple(F, t):
    """지분 취득·처분의 값 → 100% 환산과 배수. → {full, pbr, psr, per, fs} 또는 {why}"""
    g = lambda k: F[k]["v"] if k in F else None
    amt, sh, tot, own, pct = (g(k) for k in ("amt", "sh", "tot", "own", "pct"))
    if not (amt and sh and tot):
        return {"why": "금액·주식 수·발행주식총수 가운데 빈 칸이 있음"}
    if _NEWSH.search(" ".join(str(g(k) or "") for k in ("how", "why", "pay"))):
        return {"why": "새 주식을 받는 거래라 구주 값으로 환산하지 않음"}
    if sh > tot:
        return {"why": "주식 수가 공시의 발행주식총수보다 많음"}
    if own and pct and abs(own / tot * 100 - pct) > 0.5:
        return {"why": f"거래 뒤 지분율({pct:g}%)이 소유주식 수 ÷ 발행주식총수({own / tot * 100:.1f}%)와 맞지 않음"}
    fs, why = summary(t)
    full = amt * tot / sh
    out = {"full": full, "share": sh / tot, "fs": fs, "why": why}
    if fs:
        out.update({k: (full / fs[b] if fs[b] > 0 else None) for k, b in (("pbr", "eq"), ("psr", "rev"), ("per", "ni"))})
    return out


def read(r, x):
    """거래 공시 원문 → 행에 칸·정정 제출일·철회 여부를 적는다."""
    p = funds.doc_parts(x)
    t = p["main"]
    r["orig"], r["orig_kind"] = subseq._orig(p["head"])
    r["withdrawn"] = bool(r["withdrawn"] or subseq._WITHDRAW.search(t[:800]))
    F, blank = fields(r["key"], t)
    P = {"f": F, "blank": blank, "mult": None}
    if r["key"] == "done":
        m = re.search(r"종료\s*보고서?\s*\(([^)]{2,20})\)", t)
        P["sub"] = re.sub(r"\s+", "", m.group(1)) if m else None
    if r["key"] == "split":
        kinds = {k for k in ("물적분할", "인적분할") if k in re.sub(r"\s", "", (F.get("way") or {"v": ""})["v"] + str((F.get("ratio") or {"v": ""})["v"]))}
        P["sub"] = kinds.pop() if len(kinds) == 1 else None
    if r["key"] in ("st_in", "st_out"):
        P["mult"] = multiple(F, t)
    r["detail"], r["read"] = P, True


def _row(d, k):
    nm = re.sub(r"\s+", " ", d.get("report_nm") or "").strip()
    rm = d.get("rm") or ""
    day, sent = dart._iso(d["rcept_dt"]), dart._iso(d["rcept_no"][:8])
    return {"date": day, "title": nm, "t": nm, "bare": subseq._bare(nm), "kind": k["name"], "g": k["g"], "key": k["key"], "sub": not dart.own(nm), "filer": (d.get("flr_nm") or "").strip(),
            "rc": d["rcept_no"], "fixed": subseq._sq(nm) != subseq._bare(nm), "fixes": 0, "sent0": sent, "day0": day, "subm": {sent}, "dates": {day},
            "withdrawn": bool(_OFF.search(subseq._sq(nm))) or "철" in rm, "later_fix": "정" in rm, "read": False, "detail": None, "marks": []}


def listings(corp_code, start, stop):
    """네 종류의 공시 목록에서 거래 공시만 (오래된 것부터). → (행, 다 받지 못한 종류 이름들)"""
    rows, part = [], []
    for ty, sub, name in LISTS:
        page = 1
        while True:
            q = {"pblntf_ty": ty, **({"pblntf_detail_ty": sub} if sub else {})}
            j = dart._json("list.json", corp_code=corp_code, bgn_de=start.replace("-", ""), end_de=stop.replace("-", ""), page_no=page, page_count=100, **q)
            for d in j.get("list") or []:
                k = kind_of(d.get("report_nm"))
                if k:
                    rows.append(_row(d, k))
            if page >= int(j.get("total_page", 1) or 1):
                break
            if page == PAGES:
                part.append(name)
                break
            page += 1
    seen, out = set(), []
    for r in sorted(rows, key=lambda r: (r["date"], r["rc"])):
        if r["rc"] not in seen:
            seen.add(r["rc"])
            out.append(r)
    return out, part


def _nm(r):
    """거래 대상 이름의 앞머리 (회사 모양·괄호·부호를 떼고) — 같은 거래인지 볼 때만 쓴다."""
    f = (r["detail"] or {}).get("f") or {}
    return re.sub(r"\(주\)|㈜|주식회사|\(.*?\)|\W", "", str(f["obj"]["v"] if "obj" in f else ""))[:8].lower()


def merge_fixes(rows):
    """정정 공시를 앞선 판의 줄에 합친다 (오래된 것부터). 짝은 subseq와 같이 제목과 원문에 적힌 제출일로 찾고,
    같은 날 같은 제목의 공시가 여럿이면 거래 대상 이름까지 같은 것만. 하나로 좁혀지지 않으면 합치지 않는다."""
    keep = []
    for r in rows:
        o, same = r.get("orig"), []
        if r["fixed"] and o:
            cand = [k for k in keep if k["bare"] == r["bare"] and k["sub"] == r["sub"] and (r["orig_kind"] != "first" or not k["fixed"])]
            days = (("sent0",), ("day0",)) if r["orig_kind"] == "first" else (("subm",), ("dates",))
            for (d,) in days:
                same = same or [k for k in cand if (o == k[d] if isinstance(k[d], str) else o in k[d])]
            if len(same) > 1:
                same = [k for k in same if _nm(r) and _nm(k) == _nm(r)]
                r["pair"] = None if same else "many"
        if len(same) != 1:
            r["pair"] = "many" if len(same) > 1 else r.get("pair")
            keep.append(r)
            continue
        hit = same[0]
        hit["fixes"] += 1
        hit["subm"] |= r["subm"]
        hit["dates"] |= r["dates"]
        hit.update(rc=r["rc"], t=r["title"], later_fix=r["later_fix"], withdrawn=hit["withdrawn"] or r["withdrawn"], read=r["read"],
                   detail=hit["detail"] if r["withdrawn"] and not ((r["detail"] or {}).get("f") or {}).get("amt") else r["detail"])
        hit.pop("skipped", None)
        hit.pop("failed", None)
    return keep


def _same(a, b):
    """같은 거래를 거래소 공시와 주요사항보고서로 낸 것인가."""
    fa, fb = ((r["detail"] or {}).get("f") or {} for r in (a, b))
    v = lambda f, k: f[k]["v"] if k in f else None
    major = lambda r: "주요사항" in r["title"]
    return (a["key"] == b["key"] and a["sub"] == b["sub"] and major(a) != major(b) and v(fa, "amt") and v(fa, "amt") == v(fb, "amt") and _nm(a) and _nm(a) == _nm(b)
            and abs((dt.date.fromisoformat(a["date"]) - dt.date.fromisoformat(b["date"])).days) <= 10)


def join(rows):
    """같은 거래의 두 공시를 한 줄로 — 주요사항보고서 쪽을 남기고 다른 공시는 also에."""
    out = []
    for r in rows:
        hit = next((o for o in out if _same(o, r)), None)
        if not hit:
            out.append(r)
            continue
        keep, other = (r, hit) if "주요사항" in r["title"] else (hit, r)
        keep["also"] = (keep.get("also") or []) + (other.get("also") or []) + [{"rc": other["rc"], "t": other["t"], "date": other["date"]}]
        keep["fixes"] = max(keep["fixes"], other["fixes"])
        keep["date"] = min(keep["date"], other["date"])
        out[out.index(hit)] = keep
    return out


def view(r):
    """행 → 화면이 쓰는 모양."""
    P = r["detail"] or {"f": {}, "blank": [], "mult": None}
    F = P["f"]
    g = lambda k: F[k]["v"] if k in F else None
    title = f"{r['t']} ({r['date']})"
    need = [k for k in NEED.get(r["key"], NEED.get(r["key"].split("_")[0], ())) if k not in F and k not in P["blank"]]
    lab = {k: l for k, l, *_ in spec_of(r["key"])}
    why = []
    if r["fixed"]:
        why.append(f"앞선 공시({r['orig']})를 이 기간에서 찾지 못한 정정" if r.get("orig") and r.get("pair") != "many" else "어느 공시를 고친 정정인지 원문에서 확인")
    if r.get("later_fix"):
        why.append("이 판 뒤에 정정 공시가 또 있음")
    if need and r["read"] and not r["withdrawn"]:
        why.append("읽지 못한 칸: " + ", ".join(lab[k] for k in need))
    void = [k for k in NEED.get(r["key"], NEED.get(r["key"].split("_")[0], ())) if k in P["blank"]]
    if void and not r["withdrawn"]:
        why.append("공시에 '-'로 적힌 칸: " + ", ".join(lab[k] for k in void))
    if r.get("failed"):
        why.append("원문을 받지 못함")
    M = P["mult"]
    ev = lambda *ks: listing._ev(r["rc"], title, *[F[k]["mark"] for k in ks if k in F])
    return {"date": r["date"], "kind": r["kind"] + (f" ({P['sub']})" if P.get("sub") else ""), "g": r["g"], "key": r["key"], "side": SIDE.get(r["key"], 0), "subco": r["sub"], "off": r["withdrawn"],
            "obj": g("obj"), "who": g("who"), "sell": g("sell"), "amt": g("amt"), "ratio": g("ratio"), "pct": g("pct"), "day": g("day"), "fixes": r["fixes"], "note": " · ".join(why) or None, "miss": bool(need and r["read"] and not r["withdrawn"]),
            "skipped": bool(r.get("skipped")), "filer": r["filer"] if r["key"] == "tender" else None, "rc": r["rc"], "t": r["t"], "also": r.get("also") or [],
            "f": [{"k": k, "label": F[k]["label"], "v": F[k]["v"], "kind": F[k]["kind"], "ev": ev(k)} for k, *_ in spec_of(r["key"]) if k in F],
            "mult": M and {**{k: M.get(k) for k in ("full", "share", "pbr", "psr", "per", "why")}, "fs": M.get("fs") and {k: M["fs"][k] for k in ("eq", "rev", "ni", "unit")},
                           "ev": M.get("full") and listing._ev(r["rc"], title, *[F[k]["mark"] for k in ("tot", "sh", "amt") if k in F], *([listing._mark("요약 재무상황", M["fs"]["raw"][2], M["fs"]["raw"][4], M["fs"]["raw"][5])] if M.get("fs") else []))},
            "ev": listing._ev(r["rc"], title, *[F[k]["mark"] for k in ("obj", "who", "amt", "ratio", "pct", "day") if k in F]) or {"rc": r["rc"], "t": title, "marks": []}}


def run(corp_code, years=3):
    """최근 years년의 거래 공시 연표."""
    co = kfin.corp(corp_code)
    stop = kfin.today()
    try:
        start = stop.replace(year=stop.year - years)
    except ValueError:
        start = stop.replace(year=stop.year - years, day=28)
    key = ("deals", corp_code, years, stop.isoformat())
    res = screen._memo(key, lambda: _run(co, corp_code, start.isoformat(), stop.isoformat()), ttl=1800)
    if res["left"]:
        screen._MEM.pop(key, None)
    return res


def _run(co, corp_code, start, stop):
    rows, part = listings(corp_code, start, stop)
    notes = [f"{n} 목록이 {PAGES * 100}건을 넘어 최근 것만 받았습니다 — 기간을 줄여 다시 보세요." for n in part]
    fetched = left = 0
    for r in reversed(rows):
        if not spec_of(r["key"]) and r["key"] != "done" and not r["fixed"]:
            continue
        have = subseq._cached(r["rc"])
        if not have and fetched >= DOC_CAP:
            r["skipped"] = True
            left += 1
            continue
        fetched += not have
        try:
            read(r, dart.document_xml(r["rc"]))
        except Exception:
            r["failed"] = True
    if left:
        notes.append(f"DART에서 새로 받는 원문은 한 번에 {DOC_CAP}건까지입니다 — 나머지 {left}건은 제목만 있습니다. [이어 읽기]를 누르면 다음 건을 읽습니다.")
    rows = join(merge_fixes(rows))
    rows.sort(key=lambda r: (r["date"], r["rc"]), reverse=True)
    return {"corp": {"corp_code": corp_code, "corp_name": co.get("corp_name"), "stock_code": (co.get("stock_code") or "").strip()}, "start": start, "stop": stop, "rows": [view(r) for r in rows],
            "groups": [{"g": g, "name": n} for g, n in GROUPS.items()], "left": left, "notes": notes}


def xlsx(res):
    if not res["rows"]:
        raise ValueError("내려받을 공시가 없습니다.")
    X, name = kfin.Sheets(), res["corp"]["corp_name"]
    ws = X.sheet("연표", [12, 20, 14, 30, 30, 18, 20, 11, 12, 10, 44, 18], "A5")
    X.put(ws, "A1", "M&A 공시 연표", bold=True, size=14)
    X.text(ws, "A2", f"{name} · {res['start']} ~ {res['stop']} · 공시에 적힌 값을 옮긴 것 (빈칸은 공시에 없거나 읽지 못한 칸)")
    for j, h in enumerate(["공시일", "종류", "묶음", "대상", "상대방", "금액 (원)", "비율", "지분율 (%)", "기준일·예정일", "상태", "알아 둘 것", "접수번호"]):
        X.put(ws, f"{chr(65 + j)}4", h, head=True)
    for i, r in enumerate(res["rows"], 5):
        X.put(ws, f"A{i}", r["date"])
        X.text(ws, f"B{i}", r["kind"] + (" — 자회사" if r["subco"] else ""))
        X.text(ws, f"C{i}", GROUPS[r["g"]])
        X.text(ws, f"D{i}", r["obj"] or "", wrap=True)
        X.text(ws, f"E{i}", r["who"] or r["filer"] or "", wrap=True)
        if r["amt"] is not None:
            X.put(ws, f"F{i}", r["amt"], "num", inp=True)
        X.text(ws, f"G{i}", r["ratio"] or "", wrap=True)
        if r["pct"] is not None:
            X.put(ws, f"H{i}", r["pct"], "#,##0.00", inp=True)
        X.put(ws, f"I{i}", r["day"])
        X.text(ws, f"J{i}", "철회·해제" if r["off"] else f"정정 {r['fixes']}회" if r["fixes"] else "")
        X.text(ws, f"K{i}", " · ".join(x for x in (r["note"], "원문 읽기 전" if r["skipped"] else None) if x), wrap=True)
        X.text(ws, f"L{i}", r["rc"])
    ws.auto_filter.ref = f"A4:L{4 + len(res['rows'])}"
    m = [r for r in res["rows"] if r["mult"] and r["mult"]["full"] and not r["off"]]
    if m:
        ws = X.sheet("거래 배수", [12, 28, 18, 16, 16, 12, 20, 18, 18, 18, 10, 10, 10, 18], "C5")
        X.put(ws, "A1", "지분 거래를 100%로 환산한 값과 배수", bold=True, size=14)
        X.text(ws, "A2", "파란 글씨는 공시 숫자(원·주), 검은 글씨는 수식. 경영권 프리미엄·할인은 나누지 않았고, 요약 재무는 공시가 적은 당해연도 값입니다.")
        for j, h in enumerate(["공시일", "대상 회사", "금액", "주식 수", "발행주식총수", "지분", "100% 환산", "자본총계", "매출액", "당기순이익", "PBR", "PSR", "PER", "접수번호"]):
            X.put(ws, f"{chr(65 + j)}4", h, head=True)
        for i, r in enumerate(m, 5):
            F = {f["k"]: f["v"] for f in r["f"]}
            X.put(ws, f"A{i}", r["date"])
            X.text(ws, f"B{i}", r["obj"] or "")
            for c, v in zip("CDE", (F["amt"], F["sh"], F["tot"])):
                X.put(ws, f"{c}{i}", v, "num", inp=True)
            X.put(ws, f"F{i}", f"=D{i}/E{i}", "pct")
            X.put(ws, f"G{i}", f"=C{i}/F{i}", "num")
            if r["mult"]["fs"]:
                for c, k, o in (("H", "eq", "K"), ("I", "rev", "L"), ("J", "ni", "M")):
                    X.put(ws, f"{c}{i}", r["mult"]["fs"][k], "num", inp=True)
                    if r["mult"]["fs"][k] > 0:
                        X.put(ws, f"{o}{i}", f"=G{i}/{c}{i}", "x")
            X.text(ws, f"N{i}", r["rc"])
    ws = X.sheet("읽은 칸", [12, 20, 28, 60, 18], "A4")
    X.put(ws, "A1", "공시마다 읽은 칸", bold=True, size=14)
    for j, h in enumerate(["공시일", "종류", "칸", "값", "접수번호"]):
        X.put(ws, f"{chr(65 + j)}3", h, head=True)
    i = 4
    for r in res["rows"]:
        for f in r["f"]:
            X.put(ws, f"A{i}", r["date"])
            X.text(ws, f"B{i}", r["kind"])
            X.text(ws, f"C{i}", f["label"])
            if f["kind"] in ("num", "pct"):
                X.put(ws, f"D{i}", f["v"], "#,##0.######", inp=True)
            else:
                X.text(ws, f"D{i}", f["v"], wrap=True)
            X.text(ws, f"E{i}", r["rc"])
            i += 1
    return X.bytes(), kfin.fname("MA공시연표", name)


def criteria():
    return {"groups": [{"name": n, "say": " · ".join(dict.fromkeys(k[2] for k in KINDS if k[3] == g))} for g, n in GROUPS.items()],
            "how": ["공시 제목으로 종류를 정하고, 대상·상대방·금액·비율·날짜는 원문 양식의 칸에서 그대로 옮깁니다. 칸이 '-'면 비워 두고, 칸을 찾지 못하면 '읽지 못한 칸'으로 적습니다.",
                    "정정 공시는 처음 공시의 줄에 합치고 가장 최근 정정본의 값을 씁니다. 철회·해제된 거래는 지우지 않고 그렇게 표시합니다.",
                    "거래소 공시와 주요사항보고서로 두 번 낸 거래는 방향·대상·금액이 모두 같고 열흘 안일 때만 한 줄로 합칩니다.",
                    "100% 환산 = 금액 × 발행주식총수 ÷ 주식 수. 배수는 환산한 값을 같은 공시의 '발행회사의 요약 재무상황' 당해연도 자본총계·매출액·당기순이익으로 나눕니다.",
                    "새 주식을 받는 거래, 거래 뒤 지분율이 주식 수와 맞지 않는 공시, 요약 재무의 자산 − 부채가 자본과 다른 공시는 환산하지 않고 까닭을 적습니다. 적자 회사의 PER은 비워 둡니다."],
            "read": f"DART 공시 목록 네 종류(주요사항보고서·거래소공시·합병등종료보고서·공개매수)와 거래 공시의 원문 — 원문은 한 번에 {DOC_CAP}건까지, 이어 읽기로 다음 건.",
            "skip": ["공시 의무가 없는 작은 거래와 비상장회사의 거래", "결정 공시 뒤 실제로 끝났는지 — 종료 보고서가 있으면 따로 한 줄로 보입니다", "경영권 프리미엄·소수지분 할인을 나눈 값", "이전 상호로 낸 공시의 상대방 이름 맞추기"]}


def route(method, path, q, body):
    if path == "/api/deals/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    cc, years = str(st.get("corp_code") or ""), int(st.get("years") or 3)
    if not re.fullmatch(r"\d{8}", cc):
        raise ValueError("회사를 먼저 찾아 주세요.")
    if years not in (1, 3, 5, 10):
        raise ValueError("기간은 1·3·5·10년 가운데 고르세요.")
    if path == "/api/deals/run":
        return 200, run(cc, years), JSON, None
    if path == "/api/deals/xlsx":
        data, name = xlsx(run(cc, years))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
