"""후속사건 점검 — 보고기간말 뒤에 나온 공시를 묶음별로 나누고, 주요 금액에 근거를 단다 (감사팀용 탭 ⑨).

회사와 보고기간말(비우면 DART 기업개황의 결산월로 오늘보다 앞선 가장 최근 결산일)을 넣으면, 그 다음 날부터 끝 날(비우면 오늘)까지의
공시를 여덟 묶음으로 나눈다: 계속기업·상장 · 부정·재해 · 소송 · 자본 거래 · 약정·보증 · 자산·사업 · 지배구조 · 배당.
묶음마다 K-IFRS 제1010호 '보고기간후사건'에서 볼 문단을 붙인다. 재무제표를 수정할 사건인지 주석에 적을 사건인지는 정하지 않는다 (감사인의 판단).
기간 안에 이 회사의 '감사보고서 제출' 공시가 있으면 그 날을 적어 두고, 그 뒤의 공시에는 after 표시를 단다 (화면은 그 날에 선을 긋는다).
상관없는 공시(정기보고서·주총 소집·지분 보고 등)는 '그 밖의 공시'로 제목만 둔다.

읽는 것: 기업개황 1회, 기간의 공시 목록(100건마다 1회), 금액을 읽는 공시와 정정 공시의 원문(공시마다 1회 — 받은 원문은 캐시에 남는다.
DART에서 새로 받는 원문은 한 번에 회사마다 DOC_CAP건까지 — 한도에 걸린 결과는 기억하지 않아, 다시 부르면 받아 둔 원문은 건너뛰고 다음 건을 이어 읽는다).
금액은 공시 양식의 칸 이름 바로 뒤에 적힌 값만 옮긴다 (매출액·자기자본 대비 비율도 공시에 적힌 값). 칸에 '-'로 적혀 있으면 그대로 '-'라고 적고,
칸을 못 찾으면 비워 두고 '금액을 읽지 못함'으로 적는다.
정정 공시는 원문에 적힌 제출일로 짝을 찾아 그 행에 합치고, 금액은 가장 최근 정정본의 값을 쓴다. 짝을 못 찾으면 따로 둔다.
주요사항보고서의 '최초제출일'은 처음 공시와, 거래소 공시의 '정정관련 공시서류제출일'은 바로 앞 판(정정의 정정이면 앞선 정정)과 맞춘다.
날짜는 접수번호 앞 8자리(제출한 날)로 먼저 맞추고, 없으면 목록의 접수일로 맞춘다.
"""
import datetime as dt
import os
import re

import dart
import funds
import listing
import screen

RULE_CHECKED = "2026-12-09"
DOC_CAP = 30
LIST_PAGES = 6
BASIS = (f"K-IFRS 제1010호 '보고기간후사건' 문단 3·9·12~16·21~22 ({RULE_CHECKED} 기준서 원문 확인), 감사기준서 560 '후속사건'. "
         "보고기간후사건은 보고기간말과 재무제표 발행승인일 사이의 사건이다 (문단 3). 수정할 사건인지 공시할 사건인지는 감사인이 판단한다.")

GROUPS = {
    "going": ("계속기업·상장", "bad", "문단 14~16 — 청산이나 경영활동 중단 외에 현실적 대안이 없으면 계속기업 기준으로 작성하지 않음(14), "
                                   "보고기간 후의 영업성과·재무상태 악화는 계속기업 가정을 다시 볼 신호(15)"),
    "fraud": ("부정·재해", "bad", "문단 9(5) — 재무제표가 부정확하다는 것을 보여 주는 부정이나 오류를 발견하면 수정"),
    "suit": ("소송", "warn", "보고기간말에 있던 의무가 소송 확정으로 확인되면 문단 9(1) 수정 · 보고기간 후 사건에서만 생긴 새 소송이면 문단 22(10) 공시"),
    "capital": ("자본 거래", "warn", "문단 22(6) — 보고기간 후 주요한 보통주·잠재적보통주 거래는 공시"),
    "commit": ("약정·보증", "warn", "문단 22(9) — 유의적인 약정이나 우발부채의 발생(예: 유의적인 지급보증)은 공시"),
    "asset": ("자산·사업", "warn", "문단 22(1)·(3) — 주요 사업결합·주요 종속기업 처분, 주요한 자산의 구입·처분은 공시"),
    "gov": ("지배구조", "warn", "제1010호의 예시에는 없음 — 살펴볼 것"),
    "div": ("배당", "info", "문단 12~13 — 보고기간 후 선언한 배당은 보고기간말 부채가 아니고, 제1001호에 따라 주석으로 공시"),
}
SEE = {
    "split": "문단 22(6) 괄호 — 무상증자·주식분할·병합처럼 제1033호 '주당이익'에 따라 수정되는 거래는 22(6)에서 빠지고, 주당이익을 소급해 조정",
    "disaster": "문단 22(4) — 보고기간 후 화재로 인한 주요 생산 설비 파손 같은 사건은 공시",
    "stop": "문단 14~15 계속기업 가정 · 영업을 그만두는 계획이면 문단 22(2)",
    "merge": "문단 22(1) — 보고기간 후 주요 사업결합은 공시 (제1103호가 정한 공시도)",
    "customer": "매출처 파산 때문이면 문단 9(2) — 보고기간말 매출채권 손상의 증거",
    "judged": "보고기간말에 있던 소송의 확정이면 문단 9(1) — 충당부채를 수정하거나 새로 인식 (우발부채 공시로 끝내지 않음)",
    "record": "배당 결정 전의 기준일 공시 — 배당을 선언하면 문단 12~13",
}

RULES = [
    (r"횡령|배임", "fraud", "횡령·배임", "fraud", None),
    (r"재해발생", "fraud", "재해 발생", None, "disaster"),
    (r"생산중단|영업중단", "going", "생산·영업 중단", None, "stop"),
    (r"유무?상증자결정", "capital", "유상증자", "rights", None),
    (r"무상증자결정", "capital", "무상증자", None, "split"),
    (r"감자결정", "capital", "감자", None, None),
    (r"전환사채권?발행결정", "capital", "전환사채 발행", "bond", None),
    (r"신주인수권부사채권?발행결정", "capital", "신주인수권부사채 발행", "bond", None),
    (r"교환사채권?발행결정", "capital", "교환사채 발행", "bond", None),
    (r"자본으로인정되는채무증권|조건부자본증권", "capital", "신종자본증권 발행", "bond", None),
    (r"자기주식취득신탁계약체결", "capital", "자기주식 신탁계약 체결", "trust", None),
    (r"자기주식취득신탁계약해지", "capital", "자기주식 신탁계약 해지", None, None),
    (r"자기주식취득결정", "capital", "자기주식 취득", "buyback", None),
    (r"자기주식처분결정", "capital", "자기주식 처분", "resale", None),
    (r"주식소각결정|자기주식소각", "capital", "주식 소각", None, None),
    (r"주식(?:병합|분할)결정", "capital", "주식 병합·분할", None, "split"),
    (r"자기전환사채매도|자기사채매도", "capital", "자기 전환사채 매도", None, None),
    (r"만기전사채취득|만기전취득", "capital", "사채 만기 전 취득", None, None),
    (r"주식매수선택권", "capital", "주식매수선택권", None, None),
    (r"(?:전환|교환|신주인수권)청구권행사|신주인수권행사", "capital", "전환청구 등 행사", None, None),
    (r"(?:전환|행사|교환)가액의?조정", "capital", "전환가액 조정", None, None),
    (r"증권발행결과|증권발행실적보고서", "capital", "증권 발행 결과", None, None),
    (r"주식담보", "gov", "주주의 주식 담보 계약", None, None),
    (r"최대주주변경을수반하는주식양수도", "gov", "최대주주 변경 계약", None, None),
    (r"최대주주(?:의)?변경", "gov", "최대주주 변경", None, None),
    (r"경영권변경", "gov", "경영권 변경 계약", None, None),
    (r"대표이사.{0,12}변경", "gov", "대표이사 변경", None, None),
    (r"공급계약해지", "commit", "공급계약 해지", "supply_end", None),
    (r"공급계약", "commit", "공급계약 체결", "supply", None),
    (r"채무보증", "commit", "채무보증", "guarantee", None),
    (r"담보제공|담보설정", "commit", "담보 제공", "collateral", None),
    (r"차입금증가|차입결정", "commit", "차입", None, None),
    (r"금전대여|자금대여", "commit", "금전 대여", None, None),
    (r"채무인수|채무면제", "commit", "채무 인수·면제", None, None),
    (r"합병등종료보고서", "asset", "합병 등 종료 보고", None, None),
    (r"타법인주식및출자증권(?:취득|양수)", "asset", "타법인 주식 취득", "buy", None),
    (r"타법인주식및출자증권(?:처분|양도)", "asset", "타법인 주식 처분", "sell", None),
    (r"유형자산(?:양수|취득)", "asset", "유형자산 취득", "buy", None),
    (r"유형자산(?:양도|처분)", "asset", "유형자산 처분", "sell", None),
    (r"영업양수", "asset", "영업 양수", "buy", None),
    (r"영업양도", "asset", "영업 양도", "sell", None),
    (r"사채권양수", "asset", "사채권 양수", "buy", None),
    (r"사채권양도", "asset", "사채권 양도", "sell", None),
    (r"자산양수", "asset", "자산 양수", "buy", None),
    (r"자산양도", "asset", "자산 양도", "sell", None),
    (r"분할합병결정|분할결정", "asset", "분할", None, None),
    (r"합병결정", "asset", "합병", None, "merge"),
    (r"주식의?포괄적(?:교환|이전)|주식교환|주식이전", "asset", "주식 교환·이전", None, None),
    (r"신규시설투자", "asset", "신규 시설투자", None, None),
    (r"거래처와의거래중단", "asset", "거래처와의 거래 중단", None, "customer"),
    (r"소송등의판결|판결[ㆍ·]?결정", "suit", "소송 판결·결정", "suit", "judged"),
    (r"소송등의제기|소송등의신청|경영권분쟁소송|가처분", "suit", "소송 제기", "suit", None),
    (r"배당결정", "div", "배당 결정", "dividend", None),
    (r"배당.*(?:기준일|주주명부폐쇄)|(?:기준일|주주명부폐쇄).*배당", "div", "배당 기준일", None, "record"),
]
_LISTING_ELSEWHERE = {"최대주주 변경", "주식병합·감자", "유상증자", "횡령·배임"}
_AUDIT = re.compile(r"감사보고서제출(?!기한)")

_W = r"\s*\(\s*원\s*\)\s*(?:\(\s*[A-Z]\s*\)\s*)?"
_AMT = r"(\d[\d,]{3,})(?![\d,])"
_PCT = r"\s*\(\s*%\s*\)\s*(?:\(\s*[A-Z]\s*/\s*[A-Z]\s*\)\s*)?(\d+(?:\.\d+)?)(?![\d.])"
_TO = r"(?=\s+\d+\.\s|\s*$)"
_RATIOS = [r"(자기\s*자본\s*대비)" + _PCT, r"((?:연결\s*)?자산\s*총액\s*대비)" + _PCT, r"(총\s*자산\s*대비)" + _PCT]
SPEC = {
    "supply": ([r"(계약\s*금액\s*총액)" + _W + _AMT, r"(확정\s*계약\s*금액)\s*" + _AMT], [r"(매출액\s*대비)" + _PCT],
               [("내용", r"판매\s*[ㆍ·]?\s*공급\s*계약\s*내용\s+(.+?)" + _TO)]),
    "supply_end": ([r"(해지\s*금액)" + _W + _AMT], [r"(매출액\s*대비)" + _PCT],
                   [("내용", r"공급\s*계약\s*해지\s*내용\s+(.+?)" + _TO), ("해지 사유", r"주요\s*해지\s*사유\s+(.+?)" + _TO)]),
    "guarantee": ([r"(채무\s*보증\s*금액)" + _W + _AMT], [r"(자기\s*자본\s*대비)" + _PCT], [("채무자", r"채무자\s+(.+?)\s*-\s*회사와의\s*관계")]),
    "collateral": ([r"(담보\s*(?:제공|설정)\s*금액(?:\s*총액)?)" + _W + _AMT], [r"(자기\s*자본\s*대비)" + _PCT], []),
    "buy": ([r"((?:취득|양수)\s*(?:예정\s*)?(?:금액|가액))" + _W + _AMT], _RATIOS,
            [("대상", r"회사명\s*\(\s*국적\s*\)\s+(.+?)\s+대표\s*이사"), ("대상", r"취득\s*목적물\s+(.+?)" + _TO),
             ("대상", r"양수\s*영업\s+(.+?)" + _TO)]),
    "sell": ([r"((?:처분|양도)\s*(?:예정\s*)?(?:금액|가액))" + _W + _AMT], _RATIOS,
             [("대상", r"회사명\s*\(\s*국적\s*\)\s+(.+?)\s+대표\s*이사"), ("대상", r"처분\s*목적물\s+(.+?)" + _TO),
              ("대상", r"양도\s*영업\s+(.+?)" + _TO)]),
    "bond": ([r"(권면\s*(?:\(\s*전자\s*등록\s*\)\s*)?총액)" + _W + _AMT], [], [("회차", r"사채의\s*종류\s+회\s*차\s+(\d+)")]),
    "buyback": ([r"(취득\s*예정\s*금액)" + _W + r"보통\s*주식\s*" + _AMT], [], [("방법", r"취득\s*방법\s+(.+?)" + _TO)]),
    "resale": ([r"(처분\s*예정\s*금액)" + _W + r"보통\s*주식\s*" + _AMT], [], [("상대방", r"처분\s*상대방\s+(.+?)" + _TO)]),
    "trust": ([r"(계약\s*금액)" + _W + _AMT], [], [("목적", r"계약\s*목적\s+(.+?)" + _TO)]),
    "fraud": ([r"(발생\s*금액)" + _W + _AMT, r"((?:횡령|배임)\S{0,8}\s*금액)" + _W + _AMT], [r"(자기\s*자본\s*대비)" + _PCT],
              [("내용", r"사고\s*발생\s*내용\s+(.+?)" + _TO)]),
    "suit": ([r"(청구\s*금액|소송\s*가액|소가)\s*(?:\(\s*원\s*\)\s*)?[:：]?\s*(?:금\s*)?" + _AMT], [],
             [("사건", r"사건의\s*명칭\s+(.+?)\s+사건\s*번호"), ("청구 내용", r"청구\s*내용\s+(.+?)\s+\d+\.\s*관할\s*법원"),
              ("판결·결정", r"판결\s*[ㆍ·]?\s*결정\s*내용\s+(.+?)\s+\d+\.\s*판결")]),
    "dividend": ([r"(배당금\s*총액)" + _W + _AMT], [], [("구분", r"배당\s*구분\s+(\S+)"),
                                                     ("1주당(원)", r"1\s*주당\s*배당금\s*\(\s*원\s*\)\s*보통\s*주식\s+([\d,]+)")]),
    "rights": ([], [], [("증자방식", r"증자\s*방식\s+(\S+)")]),
}
OPTIONAL = {"suit"}
_PURPOSE = re.compile(r"(시설\s*자금|영업\s*양수\s*자금|운영\s*자금|채무\s*상환\s*자금|타법인\s*증권\s*취득\s*자금|기타\s*자금)" + _W + _AMT)
_ORIG = re.compile(r"(정정\s*관련\s*공시\s*서류\s*제출\s*일|최초\s*제출\s*일)\s*:?\s*(\d{4})\s*[-.년]\s*(\d{1,2})\s*[-.월]\s*(\d{1,2})")
_WITHDRAW = re.compile(r"제출\s*사유\s*.{0,80}?철회|철회\s*사유|철회\s*내용")


def _sq(s):
    return re.sub(r"\s+", "", s or "")


def _one(s):
    """칸 이름 → 빈칸을 한 칸으로 (화면에 원문과 같은 모양으로)."""
    return re.sub(r"\s+", " ", s or "").strip()


def _bare(title):
    """제목 → 빈칸과 앞의 [기재정정]·[발행조건확정] 같은 머리를 뗀 글."""
    return re.sub(r"^(?:\[[^\]]*\])+", "", _sq(title))


def _clip(s, n=60):
    s = re.sub(r"\s+", " ", s or "").strip(" -·")
    return s if len(s) <= n else s[:n - 1] + "…"


def _orig(head):
    """정정 공시의 머리(정정 표) → (적힌 제출일, 'first' 처음 공시의 제출일 | 'prev' 바로 앞 판의 제출일). 없으면 (None, None)."""
    m = _ORIG.search(head or "")
    if not m:
        return None, None
    try:
        d = dt.date(*map(int, m.groups()[1:])).isoformat()
    except ValueError:
        return None, None
    return d, ("first" if "최초" in m.group(1) else "prev")


def _cached(rc):
    """원문이 이미 캐시에 있는가 — 있으면 DART를 부르지 않으므로 원문 한도에 세지 않는다."""
    return os.path.exists(os.path.join(dart.CACHE, f"{rc}.xml"))


def last_close(acc_mt, today):
    """결산월(예: '12') → 오늘보다 앞선 가장 최근 결산일 (그 달 말일). 결산월이 없거나 이상하면 None."""
    try:
        m = int(str(acc_mt).strip())
    except (TypeError, ValueError):
        return None
    if not 1 <= m <= 12:
        return None
    t = dt.date.fromisoformat(today)
    for y in (t.year, t.year - 1):
        end = dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1)
        if end < t:
            return end.isoformat()
    return None


def _rule(r):
    return {"g": r[1], "name": r[2], "spec": r[3], "see": SEE[r[4]] if r[4] else None, "tone": None}


def kind_of(title):
    """공시 제목 → {'g': 묶음, 'name': 종류, 'spec': 금액 양식, 'see': 볼 곳, 'tone': 색} · 'audit'(감사보고서 제출) · None(그 밖의 공시)."""
    s = _bare(title)
    if _AUDIT.search(s):
        return "audit"
    if "매매거래정지" in s:
        if re.search(r"횡령|배임", s):
            return _rule(RULES[0])
        c = listing.classify(title)
        return {"g": "going", "name": c[1], "spec": None, "see": None, "tone": c[0]} if c else None
    for r in RULES:
        if re.search(r[0], s):
            return _rule(r)
    c = listing.classify(title)
    if c and c[1] not in _LISTING_ELSEWHERE:
        return {"g": "going", "name": c[1], "spec": None, "see": None, "tone": c[0]}
    return None


def amount_of(spec, t):
    """공시 본문 글 t에서 금액·비율·설명. → {amount, amt_raw, amt_label, ratio, ratio_raw, ratio_label, detail, marks}"""
    amts, pcts, descs = SPEC[spec]
    o = {"amount": None, "amt_raw": None, "amt_label": None, "ratio": None, "ratio_raw": None, "ratio_label": None, "blank": None, "detail": [], "marks": []}
    if spec == "rights":
        seen = {}
        for m in _PURPOSE.finditer(t):
            seen.setdefault(_sq(m.group(1)), (m.group(1), m.group(2)))
        if seen:
            o.update(amount=sum(dart.num(v) for _, v in seen.values()), amt_label="자금조달 목적 합계",
                     amt_raw=" + ".join(v for _, v in seen.values()), marks=[listing._mark(lab, raw) for lab, raw in seen.values()])
            o["detail"].append(("자금조달 목적", " · ".join(f"{_one(lab)} {raw}" for lab, raw in seen.values())))
    for pat in amts:
        m = re.search(pat, t)
        if m:
            o.update(amount=dart.num(m.group(2)), amt_raw=m.group(2), amt_label=_one(m.group(1)))
            o["marks"].append(listing._mark(m.group(1), m.group(2)))
            break
    if o["amount"] is None:
        for pat in amts:
            m = re.search(pat[:-len(_AMT)] + r"(-)(?=\s|$)", t) if pat.endswith(_AMT) else None
            if m:
                o["blank"] = _one(m.group(1))
                o["marks"].append(listing._mark(m.group(1), "-"))
                break
    for pat in pcts:
        m = re.search(pat, t)
        if m:
            o.update(ratio=float(m.group(2)), ratio_raw=m.group(2), ratio_label=_one(m.group(1)))
            o["marks"].append(listing._mark(m.group(1), m.group(2)))
            break
    names = set()
    for name, pat in descs:
        m = re.search(pat, t)
        if name not in names and m and not re.fullmatch(r"[-\s]*", m.group(1)):
            o["detail"].append((name, _clip(m.group(1))))
            names.add(name)
    o["marks"] = [k for k in o["marks"] if k]
    return o


def filings(corp_code, start, stop):
    """기간의 공시 목록 (오래된 것부터). → (목록, 다 받았는가) — 받은 마지막 쪽이 전체 쪽 수에 닿았을 때만 '다 받음'."""
    out, got, total = [], 0, 1
    for page in range(1, LIST_PAGES + 1):
        j = dart._json("list.json", corp_code=corp_code, bgn_de=start.replace("-", ""), end_de=stop.replace("-", ""), page_no=page, page_count=100)
        out += j.get("list") or []
        got, total = page, int(j.get("total_page", 1) or 1)
        if page >= total:
            break
    out.sort(key=lambda d: (d["rcept_dt"], d["rcept_no"]))
    return out, got >= total


def _row(d, k):
    nm = re.sub(r"\s+", " ", d.get("report_nm") or "").strip()
    g = GROUPS[k["g"]]
    tone = k["tone"] or g[1]
    rm = d.get("rm") or ""
    day, sent = dart._iso(d["rcept_dt"]), dart._iso(d["rcept_no"][:8])
    return {"date": day, "title": nm, "t": nm, "bare": _bare(nm), "kind": k["name"], "g": k["g"], "gname": g[0],
            "tone": "info" if tone == "good" else tone, "see": k["see"] or g[2], "spec": k["spec"], "sub": not dart.own(nm),
            "rc": d["rcept_no"], "fixed": _sq(nm) != _bare(nm), "fixes": 0,
            "sent0": sent, "day0": day, "subm": {sent}, "dates": {day},
            "withdrawn": "철회" in _sq(nm) or "철" in rm, "later_fix": "정" in rm, "read": False, "amount": None, "detail": [], "marks": []}


def _read(r, read):
    """원문을 읽어 금액·비율·설명, 정정의 처음(앞선) 제출일, 철회 여부를 행에 적는다."""
    try:
        p = funds.doc_parts(read(r["rc"]))
    except Exception:
        r["failed"] = True
        return
    t = p["main"]
    r["orig"], r["orig_kind"] = _orig(p["head"])
    r["withdrawn"] = bool(r["withdrawn"] or _WITHDRAW.search(t[:800]))
    if r["spec"] and not r["withdrawn"]:
        r.update(amount_of(r["spec"], t))
    r["read"] = True


def _merge_fixes(rows):
    """정정 공시를 앞선 판의 행에 합친다 (행은 오래된 것부터). 짝은 같은 제목(앞의 [기재정정] 같은 머리를 뗀 것)이고, 원문에 적힌 제출일에 낸 공시:
    '최초제출일'(주요사항보고서)이면 처음 판(정정이 아닌 행)과, '정정관련 공시서류제출일'(거래소 공시)이면 바로 앞 판과 맞춘다 —
    앞 판이 정정이어도 이어 붙인다. 날짜는 접수번호의 날짜(제출한 날)로 먼저, 없으면 목록의 접수일로.
    짝이 둘 이상이거나, 제출일을 못 읽었거나(원문을 못 읽은 것 포함), 기간 안에 없으면 합치지 않고 따로 둔다."""
    keep = []
    for r in rows:
        o, kind, same = r.get("orig"), r.get("orig_kind"), []
        if r["fixed"] and o:
            cand = [k for k in keep if k["bare"] == r["bare"] and k["sub"] == r["sub"]]
            if kind == "first":
                cand = [k for k in cand if not k["fixed"]]
                same = [k for k in cand if k["sent0"] == o] or [k for k in cand if k["day0"] == o]
            else:
                same = [k for k in cand if o in k["subm"]] or [k for k in cand if o in k["dates"]]
        if len(same) != 1:
            r["pair"] = "many" if len(same) > 1 else None
            keep.append(r)
            continue
        hit = same[0]
        hit["fixes"] += 1
        hit["subm"] |= r["subm"]
        hit["dates"] |= r["dates"]
        hit["rc"], hit["t"], hit["later_fix"] = r["rc"], r["title"], r["later_fix"]
        hit["withdrawn"] = hit["withdrawn"] or r["withdrawn"]
        for k in ("amount", "amt_raw", "amt_label", "ratio", "ratio_raw", "ratio_label", "blank", "detail", "marks", "read"):
            hit[k] = r.get(k)
        hit.pop("skipped", None)
        hit.pop("failed", None)
    return keep


def _check(corp_code, end, until, today):
    co = dart.company(corp_code)
    corp = {"corp_code": corp_code, "corp_name": co.get("corp_name"), "stock_code": co.get("stock_code")}
    notes = []
    if end:
        how = "직접 넣은 보고기간말"
    else:
        end = last_close(co.get("acc_mt"), today)
        if not end:
            raise ValueError("DART 기업개황에서 결산월을 받지 못했습니다 — 보고기간말을 넣어 주세요.")
        how = f"결산월({int(co['acc_mt'])}월)로 정한 보고기간말"
    start = (dt.date.fromisoformat(end) + dt.timedelta(days=1)).isoformat()
    stop = until or today
    if stop > today:
        notes.append(f"끝 날({stop})이 오늘보다 뒤라 오늘({today})까지만 봅니다.")
        stop = today
    if stop < start:
        raise ValueError(f"끝 날({stop})이 보고기간말({end}) 다음 날보다 앞입니다.")
    items, whole = filings(corp_code, start, stop)
    if not whole:
        first = dart._iso(items[0]["rcept_dt"]) if items else stop
        notes.append(f"공시가 많아 최근 {LIST_PAGES * 100}건({first} 이후)만 받았습니다 — {start}부터 {first}까지의 공시 일부는 받지 못했으니 DART에서 확인하세요.")

    audit, rows, other = None, [], []
    for d in items:
        nm = re.sub(r"\s+", " ", d.get("report_nm") or "").strip()
        k = kind_of(nm)
        if k == "audit" and audit is None and dart.own(nm):
            audit = {"date": dart._iso(d["rcept_dt"]), "rc": d["rcept_no"], "t": nm}
        elif k in (None, "audit"):
            other.append({"date": dart._iso(d["rcept_dt"]), "title": nm, "rc": d["rcept_no"]})
        else:
            rows.append(_row(d, k))
    for r in rows:
        r["after"] = bool(audit and r["date"] > audit["date"])

    want = [r for r in rows if (r["spec"] or r["fixed"]) and not r["withdrawn"]]
    want.sort(key=lambda r: (r["after"], not r["spec"]))
    fetched = skipped = 0
    for r in want:
        have = _cached(r["rc"])
        if not have and fetched >= DOC_CAP:
            r["skipped"] = True
            skipped += 1
            continue
        fetched += not have
        _read(r, dart.document_xml)
    if skipped:
        notes.append(f"DART에서 새로 받는 원문은 한 번에 회사마다 {DOC_CAP}건까지입니다 — 나머지 {skipped}건은 아직 금액 없이 제목만 둡니다. "
                     f"[점검하기]를 다시 누르면 다음 {DOC_CAP}건을 이어 읽습니다 (DART 하루 조회 한도 · 받아 둔 원문은 다시 받지 않고 이 수에도 넣지 않음 · "
                     "웹은 페이지를 새로 고치면 처음부터).")
    rows = _merge_fixes(rows)

    lost = 0
    for r in rows:
        why = []
        if r["fixed"]:
            if r.get("pair") == "many":
                why.append(f"같은 날({r['orig']}) 같은 제목의 공시가 여럿이라 어느 것을 고친 정정인지 원문에서 확인")
            elif r.get("orig") and r["orig"] < start:
                why.append(f"보고기간말 이전({r['orig']})에 낸 공시를 고친 정정")
            elif r.get("orig"):
                why.append(f"앞선 공시({r['orig']})를 이 목록에서 찾지 못한 정정")
            else:
                why.append("어느 공시를 고친 정정인지 원문에서 확인")
        if r["later_fix"]:
            why.append("이 판 뒤에 정정 공시가 또 있음 (끝 날 뒤이거나 짝을 찾지 못함) — 금액은 이 판의 값")
        if r["withdrawn"]:
            r["tone"] = "info"
        r["note"] = " · ".join(why) or None
        empty = bool(r["spec"] and r.get("read") and r.get("amount") is None and not r.get("blank") and not r["withdrawn"])
        r["missing"] = empty and r["spec"] not in OPTIONAL
        r["no_field"] = empty and r["spec"] in OPTIONAL
        r["blank"] = r.get("blank") if r.get("read") and r.get("amount") is None and not r["withdrawn"] else None
        lost += r["missing"]
        r["ev"] = listing._ev(r["rc"], f"{r['t']} ({r['date']})", *r.get("marks") or [])
        r["detail"] = [list(x) for x in r.get("detail") or []]
        for k in ("bare", "dates", "subm", "sent0", "day0", "marks", "spec", "pair", "orig", "orig_kind", "later_fix"):
            r.pop(k, None)
    if lost:
        notes.append(f"금액 칸을 읽지 못한 공시가 {lost}건 있습니다 — [근거]로 원문을 열어 확인하세요.")
    if audit:
        n = sum(r["after"] for r in rows)
        notes.append(f"감사보고서 제출 공시({audit['date']}) 뒤의 공시 {n}건은 선 아래에 둡니다 — 그 해 감사의 후속사건 기간이 끝난 뒤입니다.")

    counts = {g: sum(1 for r in rows if r["g"] == g) for g in GROUPS}
    return {"corp": corp, "asof": today, "end": end, "how": how, "start": start, "until": stop, "audit": audit, "rows": rows, "other": other, "left": skipped,
            "counts": counts, "notes": notes, "basis": BASIS, "groups": [{"g": g, "name": v[0], "tone": v[1]} for g, v in GROUPS.items()]}


def _date(s, what):
    if s in (None, ""):
        return None
    try:
        return dt.date.fromisoformat(str(s).strip()).isoformat()
    except ValueError:
        raise ValueError(f"{what} 날짜 형식 오류 (예: 2025-12-31)")


def check(corp_code, end=None, until=None, today=None):
    if not re.fullmatch(r"\d{8}", str(corp_code or "")):
        raise ValueError("회사 코드 형식 오류")
    end, until = _date(end, "보고기간말"), _date(until, "끝 날")
    today = today or dt.datetime.now(dart._KST).date().isoformat()
    key = ("subseq", corp_code, end, until, today)
    res = screen._memo(key, lambda: _check(corp_code, end, until, today), ttl=1800)
    if res.get("left"):
        screen._MEM.pop(key, None)
    return res
