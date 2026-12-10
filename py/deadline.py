"""기한 달력 (⑫ 탭) — 상장회사(유가증권·코스닥)의 정기보고서·외부감사 법정 기한을 DART 공시로 세어 달력에 놓는다.

회사마다 DART를 3~5번 부른다: 기업개황(결산월·시장) · 공시 목록 두 갈래(정기공시·거래소공시, 약 15개월)
· 그 사업연도 정기주총 소집결의 원문(공시가 나왔으면) · 가장 최근 정기보고서 원문(12월 결산이면 감사인 계약기간)
· 새로 뽑는 해일 때만 주요계정(별도 자산총계 — 감사위원회를 두어야 하는 회사인지).

기한을 세는 법 — 2026-12-10에 법령 현행 원문(law.go.kr)과 금감원 안내 원문으로 확인 (LAW · FSS_FS · FSS_APPT):
- 앞으로 세는 기한: 분기·반기보고서 45일, 사업보고서 90일은 기간이 끝난 날을 빼고 센다(민법 제157조) → 끝난 날 + 45일 / + 90일.
  감사인 선임 45일은 금감원 안내대로 개시일을 1일째로 센다 → 개시일 + 44일 (12월 결산이면 2월 14일).
  끝나는 날이 토요일·공휴일(일요일 포함)이면 다음 영업일 (민법 제161조, 금감원 안내).
- 주총에서 거꾸로 세는 기한: 감사 전 재무제표 6주(별도)·4주(연결)는 금감원 안내대로 주총일을 빼고 거꾸로 센다 → 주총일 − 43일 / − 29일,
  그날이 공휴일이면 다음 영업일까지 인정(금감원 안내). 감사보고서·내부회계 평가보고 1주는 같은 세는 법을 쓴 이 화면의 해석 → 주총일 − 8일,
  미루는 규정이 없어 쉬는 날이면 표시만 한다. 주총이 사업보고서 기한 뒤면 감사 전 재무제표·감사보고서는 그 기한에서 센다(시행령 제8조 ②·제27조 ②).
- 주총일은 그 사업연도의 정기주총 소집결의 공시가 나온 뒤에만 쓴다(추정하지 않음). 그 전에는 '주총일 공시 전'과 작년 실제 공시일(참고),
  주총일과 상관없이 넘을 수 없는 날(사업보고서 기한에서 센 날)만 보여 준다.
"""
import calendar
import datetime as dt
import re

import dart
import funds
import listing
import notes
import screen

CHECKED = "2026-12-10"
HORIZON = 365
LOOKBACK = 460
LIST_PAGES = 3
CYCLE = 200
DOC_CAP = 3
TWO_TRIL = 2_000_000_000_000
WD = "월화수목금토일"

HOLI_FROM, HOLI_TO = "2026-12-01", "2027-12-31"
HOLIDAYS = {
    "2026-12-25": "기독탄신일",
    "2027-01-01": "1월 1일", "2027-02-06": "설날 전날", "2027-02-07": "설날", "2027-02-08": "설날 다음 날", "2027-02-09": "대체공휴일(설날)",
    "2027-03-01": "3·1절", "2027-05-01": "노동절", "2027-05-03": "대체공휴일(노동절)", "2027-05-05": "어린이날", "2027-05-13": "부처님 오신 날",
    "2027-06-06": "현충일", "2027-07-17": "제헌절", "2027-07-19": "대체공휴일(제헌절)", "2027-08-15": "광복절", "2027-08-16": "대체공휴일(광복절)",
    "2027-09-14": "추석 전날", "2027-09-15": "추석", "2027-09-16": "추석 다음 날", "2027-10-03": "개천절", "2027-10-04": "대체공휴일(개천절)",
    "2027-10-09": "한글날", "2027-10-11": "대체공휴일(한글날)", "2027-12-25": "기독탄신일", "2027-12-27": "대체공휴일(기독탄신일)",
}
HOLI_REFS = [
    {"t": "관공서의 공휴일에 관한 규정 제2조·제3조 [시행 2026. 5. 11.]", "url": "https://www.law.go.kr/법령/관공서의공휴일에관한규정"},
    {"t": "우주항공청 「2027년 월력요항」 (2026.6.29. 발표)", "url": "https://www.korea.kr/briefing/pressReleaseView.do?newsId=156768474"},
]
LAW = {
    "cma159": "자본시장법 제159조 ① (사업보고서 — 사업연도 경과 후 90일 이내) [시행 2026. 12. 9.]",
    "cma160": "자본시장법 제160조 ① (반기·분기보고서 — 그 기간 경과 후 45일 이내) [시행 2026. 12. 9.]",
    "civil": "민법 제157조 (첫날은 빼고 셈) · 제161조 (끝날이 토요일·공휴일이면 다음 날) [시행 2026. 3. 17.]",
    "fs": "외부감사법 제6조 ②·④ [시행 2025. 4. 1.] · 시행령 제8조 ① 1호·② 1호·⑤ [시행 2026. 5. 26.]",
    "cfs": "외부감사법 제6조 ②·④ [시행 2025. 4. 1.] · 시행령 제8조 ① 2호 가목·② 2호 가목·⑤ [시행 2026. 5. 26.]",
    "aud": "외부감사법 제23조 ① [시행 2025. 4. 1.] · 시행령 제27조 ① 1호·② [시행 2026. 5. 26.]",
    "icfr": "외부감사법 제8조 ⑤ [시행 2025. 4. 1.] · 시행령 제9조 ⑦ [시행 2026. 5. 26.]",
    "appt": "외부감사법 제10조 ①·③ [시행 2025. 4. 1.]",
    "appt_ac": "외부감사법 제10조 ① 단서 [시행 2025. 4. 1.] · 상법 제542조의11 ① [시행 2026. 9. 10.] · 상법 시행령 제37조 ① [시행 2026. 7. 23.]",
    "agm": "거래소 공시 '주주총회소집결의' (정기주주총회)",
}
FSS_FS = {"t": "금융감독원 보도자료 「2024 회계연도 감사前 재무제표 점검결과 및 유의사항 안내」 (2026.9.4. 조간) 7쪽 — 주총일을 빼고 거꾸로 6주·4주, 공휴일이면 다음 영업일 인정",
          "url": "https://eiec.kdi.re.kr/policy/materialView.do?num=286265"}
FSS_APPT = {"t": "금융감독원 보도자료 「2026년 외부감사인 선임시 유의사항 안내」 (2025.11.27. 석간) 3쪽 — 12월 결산은 2월 14일(D+45), 토요일이면 다음 영업일",
            "url": "https://eiec.kdi.re.kr/policy/materialView.do?num=273968"}
ROLL = "토요일·공휴일이면 다음 영업일 (민법 제161조)"
STAY = "미루는 규정이 없어 그대로 — 쉬는 날이면 표시만"
KINDS = {
    "y": {"name": "사업보고서 제출", "short": "사업보고서", "group": "rep", "how": "사업연도 끝난 날 + 90일 (끝난 날은 빼고 셈)",
          "roll": ROLL, "law": [LAW["cma159"], LAW["civil"]]},
    "h": {"name": "반기보고서 제출", "short": "반기보고서", "group": "rep", "how": "반기 끝난 날 + 45일", "roll": ROLL, "law": [LAW["cma160"], LAW["civil"]]},
    "q": {"name": "분기보고서 제출", "short": "분기보고서", "group": "rep", "how": "분기 끝난 날 + 45일", "roll": ROLL, "law": [LAW["cma160"], LAW["civil"]]},
    "agm": {"name": "정기주주총회", "short": "정기주총", "group": "agm", "how": "그 사업연도 정기주총 소집결의 공시의 '일시'", "roll": "—", "law": [LAW["agm"]]},
    "fs": {"name": "감사 전 재무제표 제출 (별도 → 감사인, 상장사는 바로 증선위에도)", "short": "감사 전 재무제표", "group": "aud",
           "how": "주총일 − 43일 (6주 전 — 주총일은 빼고 거꾸로 셈). 주총이 사업보고서 기한 뒤면 그 기한에서 셈",
           "roll": "공휴일이면 다음 영업일까지 인정 (금감원 안내)", "law": [LAW["fs"]], "refs": [FSS_FS]},
    "cfs": {"name": "감사 전 연결재무제표 제출 (→ 감사인, 상장사는 바로 증선위에도)", "short": "감사 전 연결재무제표", "group": "aud",
            "how": "주총일 − 29일 (4주 전). 주총이 사업보고서 기한 뒤면 그 기한에서 셈 — 연결재무제표를 내는 회사만",
            "roll": "공휴일이면 다음 영업일까지 인정 (금감원 안내)", "law": [LAW["cfs"]], "refs": [FSS_FS]},
    "aud": {"name": "감사보고서 받는 날 (감사인 → 회사)", "short": "감사보고서", "group": "aud",
            "how": "주총일 − 8일 (1주 전 — 감사 전 재무제표와 같은 세는 법을 쓴 이 화면의 해석). 주총이 사업보고서 기한 뒤면 그 기한에서 셈",
            "roll": STAY, "law": [LAW["aud"]]},
    "icfr": {"name": "내부회계 평가보고서 (감사 → 이사회 대면 보고)", "short": "내부회계 평가보고", "group": "aud",
             "how": "주총일 − 8일 (1주 전 — 같은 세는 법을 쓴 이 화면의 해석)", "roll": STAY, "law": [LAW["icfr"]]},
    "appt": {"name": "감사인 선임 (새 3년 계약)", "short": "감사인 선임", "group": "aud",
             "how": "사업연도 개시일 + 44일 (개시일을 1일째로 세어 45일 — 12월 결산이면 2월 14일). 3년 계약이 끝나 새로 뽑는 해에만, 12월 결산만",
             "roll": "토요일·공휴일이면 다음 영업일 (금감원 안내)", "law": [LAW["appt"]], "refs": [FSS_APPT]},
    "appt_ac": {"name": "감사인 선임 (감사위원회를 두어야 하는 회사)", "short": "감사인 선임", "group": "aud",
                "how": "사업연도 개시일 전날까지 — 최근 사업연도 말 별도 자산총계 2조원 이상 상장회사 (리츠·공공기관·회생절차·신규상장 첫 정기주총 전은 빠짐 — 상법 시행령 제37조 ① 단서, 이 화면은 가리지 않음)",
                "roll": STAY, "law": [LAW["appt_ac"]], "refs": [FSS_APPT]},
}
AGM_SAY = ("주총에서 거꾸로 세는 기한(감사 전 재무제표·감사보고서·내부회계 평가보고)은 그 사업연도의 정기주총 소집결의 공시가 나온 뒤에만 셉니다. "
           "공시 전에는 '주총일 공시 전'과 작년 실제 공시일(참고), 주총일과 상관없이 넘을 수 없는 날(사업보고서 기한에서 센 날 — 시행령 제8조 ②·제27조 ②)만 보여 줍니다.")
READS = ("회사마다 DART를 3~5번 부릅니다: 기업개황(결산월·시장) · 공시 목록(정기공시·거래소공시, 약 15개월) · 정기주총 소집결의 원문(나왔으면) "
         "· 가장 최근 정기보고서 원문(12월 결산의 감사인 계약기간) · 새로 뽑는 해일 때만 주요계정(별도 자산총계).")
SKIPPED = [
    "회생절차 중인 회사의 기한 (사업연도 끝난 뒤 45일·60일·3개월 — 외부감사법 시행령 제8조 ①·제27조 ①의 괄호)",
    "연결재무제표를 처음 만드는 사업연도와 그다음 사업연도의 반기·분기보고서 60일 (자본시장법 제160조 ① 단서)",
    "증권선물위원회가 지정한 감사인을 받거나 계약이 해지되어 감사인을 뽑는 경우의 2개월 (외부감사법 제10조 ⑦·⑧), 처음 감사받는 회사의 4개월 (제10조 ②)",
    "결산월이 12월이 아닌 회사의 감사인 선임 — 계약기간 글('…년부터 …년까지')이 어느 사업연도인지 갈리지 않아 세지 않습니다",
    "「금융회사의 지배구조에 관한 법률」 제16조로 감사위원회를 두어야 하는 금융회사 — 자산총계와 상관없이 개시일 전날까지 뽑아야 하지만 (외부감사법 제10조 ① 단서), 이 화면은 상법 기준(별도 자산총계 2조원)으로만 가릅니다",
    "임시공휴일 — 정부가 그때그때 정하므로 공휴일 표에 넣지 않았습니다. 공휴일 표는 2026-12-01~2027-12-31만 있어 그 밖의 날은 주말만 넘깁니다",
    "대표자의 내부회계 운영실태 보고 — 법령에 날짜가 없습니다 (외부감사법 제8조 ④, 시행령 제9조 ④)",
    "감사인의 감사보고서 증선위·한국공인회계사회 제출 (시행령 제27조 ③), 회사의 승인 재무제표 증선위 제출 (시행령 제27조 ⑤), 주총 소집 통지·공고와 거래소 공시 기한",
    "코넥스·비상장 회사 — 유가증권·코스닥 상장회사만 셉니다 (코넥스는 K-IFRS 의무가 없는 등 셈 법이 다릅니다 — 외부감사법 시행령 제6조 ①)",
]
MARKET = {"Y": "유가증권시장", "K": "코스닥시장", "N": "코넥스시장", "E": "기타법인"}

_AGM_CALL = re.compile(r"주주\s*총회\s*소집\s*결의")
_TEMP = re.compile(r"임시")
_AGM_RESULT = re.compile(r"정기\s*주주\s*총회\s*결과")
_AUDIT = re.compile(r"감사\s*보고서\s*제출(?!\s*기한)")
_AGM_DATE = re.compile(r"일\s*시\s*(?:날\s*짜)?\s*[:：]?\s*((20\d\d)\s*[-.년]\s*(\d{1,2})\s*[-.월]\s*(\d{1,2})\s*일?)")
_AGM_KIND = re.compile(r"구\s*분\s*[:：]?\s*(정기|임시)\s*주\s*주\s*총\s*회")
_REP = re.compile(r"^(사업보고서|반기보고서|분기보고서)\s*\((\d{4})\.(\d{2})\)")
_Y = r"(?:\s*(?:년|사업\s*연도|사업\s*년도|회계\s*연도|년도))?"
_GI = r"(?:\s*\(\s*제?\s*\d+\s*기\s*\))?"
_AUD_RANGES = [
    (re.compile(rf"(20\d\d){_Y}{_GI}\s*부터\s*(20\d\d){_Y}{_GI}\s*까지"), "range"),
    (re.compile(r"(20\d\d)\s*[.\-/]\s*0?1\s*[.\-/]\s*0?1\s*\.?\s*[~∼～\-]\s*(20\d\d)\s*[.\-/]\s*12\s*[.\-/]\s*31"), "range"),
    (re.compile(r"(20\d\d)\s*년?\s*[~∼～]\s*(20\d\d)\s*년"), "range"),
    (re.compile(rf"(20\d\d){_Y}{_GI}\s*부터\s*(?:연속\s*(?:하는|되는|된)?\s*|계속\s*(?:되는|하는)?\s*)?(\d)\s*개?\s*(?:사업\s*연도|사업\s*년도|회계\s*연도|개?\s*년도|개년)"), "count"),
]
_GS = r"(?:사업\s*연도|사업\s*년도|회계\s*연도|개?\s*년도|개년)"
_AUD_GISU = [
    (re.compile(r"제\s*(\d+)\s*기\s*(\(\s*당\s*기\s*\))?\s*부터\s*제\s*(\d+)\s*기\s*까지"), "range"),
    (re.compile(rf"제\s*(\d+)\s*기\s*(\(\s*당\s*기\s*\))?\s*(?:와|과)\s*연속\s*(?:하는|되는|된)?\s*(\d)\s*개\s*{_GS}"), "plus"),
    (re.compile(rf"제\s*(\d+)\s*기\s*(\(\s*당\s*기\s*\))?\s*부터\s*(?:연속\s*(?:하는|되는|된)?\s*|계속\s*(?:되는|하는)?\s*)?(\d)\s*개?\s*{_GS}"), "count"),
]
_COVER = re.compile(r"\(\s*제\s*(\d+)\s*기[^)]{0,12}\)\s*.{0,40}?사\s*업\s*연\s*도\s*(20\d\d)\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일\s*부\s*터")
_AUD_ACT = re.compile(r"선임|선정|계약")
_AUD_WHO = re.compile(r"감사\s*인|외부\s*감사|회계\s*감사")


def _d(s):
    return s if isinstance(s, dt.date) else dt.date.fromisoformat(str(s)[:10])


def _dw(d):
    d = _d(d)
    return f"{d.isoformat()}({WD[d.weekday()]})"


def _month_end(y, m):
    return dt.date(y, m, calendar.monthrange(y, m)[1])


def _shift(end, months):
    """월말 end에서 months달 옮긴 달의 말일."""
    t = end.year * 12 + end.month - 1 + months
    return _month_end(t // 12, t % 12 + 1)


def _ym(d):
    return f"{d.year}.{d.month:02d}"


def known(d):
    """공휴일 표가 있는 날인가 (그 밖의 평일은 공휴일인지 가리지 못한다)."""
    return HOLI_FROM <= _d(d).isoformat() <= HOLI_TO


def rest_of(d):
    """쉬는 날의 까닭 (토·일요일, 공휴일 이름) — 영업일이면 None. 공휴일 표 밖의 평일도 None."""
    d = _d(d)
    name = HOLIDAYS.get(d.isoformat())
    if d.weekday() >= 5:
        return ("토요일" if d.weekday() == 5 else "일요일") + (f"·{name}" if name else "")
    return name


def roll(d):
    """d가 쉬는 날이면 다음 영업일로 → (날짜, [(넘긴 날, 까닭)], 공휴일 표 밖의 날을 지났는가)."""
    d = _d(d)
    passed, outside = [], not known(d)
    while rest_of(d):
        passed.append((d.isoformat(), rest_of(d)))
        d += dt.timedelta(1)
        outside = outside or not known(d)
    return d, passed, outside


def _roll_say(passed, final):
    return f" → 쉬는 날({', '.join(f'{p[5:]} {w}' for p, w in passed)})이라 다음 영업일 {_dw(final)}" if passed else ""


def _iso(d):
    return dart._iso(d["rcept_dt"])


def _bare(t):
    return re.sub(r"^(?:\[[^\]]*\]\s*)+", "", (t or "").strip())


def _gone(d):
    return "철" in (d.get("rm") or "")


def _between(items, rx, lo, hi, plain=False):
    """lo < 접수일 <= hi 인 공시 가운데 제목이 rx에 맞는 것 (철회 제외, 오래된 것부터). plain이면 [기재정정] 같은 머리 없는 원래 공시만."""
    out = []
    for d in items:
        nm = d["report_nm"].strip()
        if _gone(d) or not rx.search(_bare(nm)) or (plain and nm.startswith("[")):
            continue
        if lo.isoformat() < _iso(d) <= hi.isoformat():
            out.append(d)
    return out


def filings(corp_code, ty, start, stop):
    """공시 목록 한 갈래 (A 정기공시 · I 거래소공시, 오래된 것부터) → (목록, 다 받았는가). DART는 최신 것부터 주므로 못 받은 것은 오래된 공시다."""
    out, whole = [], False
    for page in range(1, LIST_PAGES + 1):
        j = dart._json("list.json", corp_code=corp_code, bgn_de=start.replace("-", ""), end_de=stop.replace("-", ""),
                       pblntf_ty=ty, page_no=page, page_count=100)
        out += j.get("list") or []
        if page >= int(j.get("total_page", 1) or 1):
            whole = True
            break
    out.sort(key=lambda d: (d["rcept_dt"], d["rcept_no"]))
    return out, whole


def _rep(d):
    """정기보고서 공시 → (종류, 'YYYY.MM') — 정기보고서가 아니면 None. 제목 앞의 [기재정정] 같은 머리는 뗀다."""
    m = _REP.match(_bare(d["report_nm"]))
    return (m.group(1), f"{m.group(2)}.{m.group(3)}") if m else None


def _ev(d, *marks):
    return listing._ev(d["rcept_no"], _bare(d["report_nm"]), *marks) if d else None


def agm_of(rc):
    """정기주총 소집결의 원문 → {'date', 'text'} · {'temp': True}(임시주총) · {'why'}."""
    main = funds.doc_parts(dart.document_xml(rc))["main"]
    k = _AGM_KIND.search(main)
    if k and k.group(1) == "임시":
        return {"temp": True, "why": "임시주주총회"}
    m = _AGM_DATE.search(main)
    if not m:
        return {"why": "본문에서 '일시'의 날짜를 찾지 못했습니다"}
    try:
        day = dt.date(int(m.group(2)), int(m.group(3)), int(m.group(4)))
    except ValueError:
        return {"why": f"'일시'의 날짜({m.group(1).strip()})가 달력에 없는 날입니다"}
    return {"date": day.isoformat(), "text": m.group(1).strip()}


def contract_of(x, fy=None):
    """정기보고서 원문 → 감사인 계약기간 {start, end, text, map} — '감사인'과 '선임·선정·계약'이 둘레에 있는 기간 글 가운데 가장 늦게 끝나는 것. 없으면 None.
    기수로 적은 글('제14기부터 제16기까지')은 해가 정확히 갈릴 때만 읽는다: 표지의 '(제 N 기) 사업연도 YYYY년 01월 01일 부터'로 당기 기수와 해를 알거나,
    그 기에 '(당기)'가 붙어 있을 때(그 해 = 이 보고서의 사업연도 fy). map에 기수를 해로 바꾼 까닭을 적는다."""
    plain = re.sub(r"\s+", " ", notes._cell(x))
    cov = _COVER.search(plain[:6000])
    g, gy = (int(cov.group(1)), int(cov.group(2))) if cov and int(cov.group(3)) == 1 and int(cov.group(4)) == 1 else (None, None)
    found = []
    for rx, kind in _AUD_RANGES:
        for m in rx.finditer(plain):
            a = int(m.group(1))
            b = a + int(m.group(2)) - 1 if kind == "count" else int(m.group(2))
            found.append((m, a, b, kind, ""))
    for rx, kind in _AUD_GISU:
        for m in rx.finditer(plain):
            n, cur, k = int(m.group(1)), bool(m.group(2)), int(m.group(3))
            if cur and (gy if g == n else fy):
                base_n, base_y, why = n, (gy if g == n else fy), "'(당기)' = 이 보고서의 사업연도"
            elif g and gy:
                base_n, base_y, why = g, gy, f"표지의 당기 제{g}기 = {gy}년"
            else:
                continue
            a = base_y - (base_n - n)
            b = {"range": base_y - (base_n - k), "plus": a + k, "count": a + k - 1}[kind]
            found.append((m, a, b, "range" if kind == "range" else "count", f"제{n}기 = {a}년 — {why}"))
    best = None
    for m, a, b, kind, how in found:
        if not ((a <= b) if kind == "count" else (a < b)) or b > a + 10:
            continue
        win = plain[max(0, m.start() - 150):m.end() + 100]
        if not _AUD_WHO.search(win) or not _AUD_ACT.search(win) or "비감사" in plain[max(0, m.start() - 60):m.end() + 40]:
            continue
        if not best or b > best["end"]:
            best = {"start": a, "end": b, "text": m.group(0).strip(), "map": how}
    return best


def _ctext(c):
    """메모에 쓰는 계약기간 글 — 기수로 적힌 것이면 해로 바꾼 까닭을 붙인다."""
    return f"'{c['text']}'" + (f" ({c['map']})" if c.get("map") else "")


def assets_ofs(corp_code, years):
    """DART 주요계정(사업보고서)의 별도 자산총계 → {year, value, rc} — 앞에 적은 해부터 찾는다. 없으면 None."""
    for y in years:
        a = listing._accounts(corp_code, y, "11011")
        v = listing._amt(a["OFS"], ["자산총계"]) if a and a.get("OFS") else None
        if v is not None:
            return {"year": y, "value": v, "rc": a["rcept_no"]}
    return None


def _item(kind, day, fy, calc, **kw):
    K, day = KINDS[kind], _d(day)
    return {"kind": kind, "group": K["group"], "name": K["name"], "short": K["short"], "fy": fy, "date": day.isoformat(),
            "wd": WD[day.weekday()], "calc": calc, "law": K["law"], "refs": K.get("refs", []),
            "status": kw.get("status", ""), "status_ev": kw.get("status_ev"), "flag": kw.get("flag", ""), "flag_say": kw.get("flag_say", ""),
            "ev": kw.get("ev"), "note": kw.get("note", "")}


def _fwd(kind, base, n, fy, what, **kw):
    """앞으로 세는 기한 — base + n일, 쉬는 날이면 다음 영업일."""
    d0 = base + dt.timedelta(n)
    day, passed, outside = roll(d0)
    calc = f"{what} {_dw(base)} + {n}일 = {_dw(d0)}{_roll_say(passed, day)}"
    if outside:
        kw.update(flag="공휴일 자료 없음", flag_say=f"공휴일 표({HOLI_FROM}~{HOLI_TO}) 밖이라 주말만 넘김 — 공휴일이면 더 미뤄질 수 있음")
    return _item(kind, day, fy, calc, **kw)


def _back(kind, base, n, fy, what, **kw):
    """주총(또는 사업보고서 기한)에서 거꾸로 세는 기한 — base − n일. 감사 전 재무제표만 공휴일이면 다음 영업일(금감원 안내)."""
    d0 = base - dt.timedelta(n)
    calc = f"{what} {_dw(base)} − {n}일 = {_dw(d0)}"
    if kind in ("fs", "cfs"):
        day, passed, outside = roll(d0)
        calc += _roll_say(passed, day)
    else:
        day, outside = d0, not known(d0)
        why = rest_of(d0)
        if why:
            kw.update(flag="쉬는 날", flag_say=f"이날은 {why} — 미루는 규정이 없어 그대로 둠")
    if outside and not kw.get("flag"):
        kw.update(flag="공휴일 자료 없음", flag_say=f"공휴일 표({HOLI_FROM}~{HOLI_TO}) 밖이라 공휴일인지 가리지 못함")
    return _item(kind, day, fy, calc, **kw)


def _cycle(out, A, I, E, t0, cons):
    """사업연도 끝 E의 정기주총에 묶인 기한 → out['items'] 또는 out['waits']."""
    fy = f"{_ym(E)} 결산"
    hi = E + dt.timedelta(CYCLE)
    if E < t0 - dt.timedelta(CYCLE) or _between(I, _AGM_RESULT, E, hi):
        return
    y_due = roll(E + dt.timedelta(90))[0]
    calls = sorted(_between(I, _AGM_CALL, E, hi), key=lambda d: d["rcept_no"], reverse=True)
    calls = [d for d in calls if not _TEMP.search(d["report_nm"])]
    got, bad = None, None
    for d in calls[:DOC_CAP]:
        a = agm_of(d["rcept_no"])
        if a.get("temp"):
            continue
        if "date" in a:
            got = (d, a)
            break
        bad = bad or (d, a)
    if got:
        d, a = got
        agm = _d(a["date"])
        if agm < t0:
            return
        ev = _ev(d, listing._mark("일시", a["text"]))
        late = agm > y_due
        base, what = (y_due, "사업보고서 기한") if late else (agm, "주총")
        note = f"주총({_dw(agm)})이 사업보고서 기한({_dw(y_due)}) 뒤라 그 기한에서 셈 (시행령 제8조 ②·제27조 ②)" if late else ""
        got_aud = _between(I, _AUDIT, E, hi)
        rows = [_item("agm", agm, fy, f"소집결의 공시({_iso(d)})의 일시 {a['text']}", ev=ev),
                _back("fs", base, 43, fy, what, ev=ev, note=note)]
        if cons is True:
            rows.append(_back("cfs", base, 29, fy, what, ev=ev, note=note))
        rows.append(_back("aud", base, 8, fy, what, ev=ev, note=note,
                          status="받음" if got_aud else "", status_ev=_ev(got_aud[0]) if got_aud else None))
        rows.append(_back("icfr", agm, 8, fy, "주총", ev=ev))
        out["items"] += [r for r in rows if r["date"] >= t0.isoformat()]
        return
    if bad:
        why = f"정기주총 소집결의 공시에서 일시를 읽지 못했습니다 ({bad[1]['why']}) — 원문에서 확인하세요"
        ref_ev = _ev(bad[0])
    else:
        why = "결산 전 — 주총일 공시 전" if E >= t0 else "결산은 끝났고 정기주총 소집결의 공시는 아직 없음"
        ref_ev = None
    E1 = _shift(E, -12)
    lo1, hi1 = E1, E1 + dt.timedelta(CYCLE)
    refs = []
    for name, got1 in (("정기주주총회결과 공시", _between(I, _AGM_RESULT, lo1, hi1, plain=True)),
                       ("감사보고서제출 공시", _between(I, _AUDIT, lo1, hi1, plain=True)),
                       ("사업보고서 접수", [x for x in A if not _gone(x) and not x["report_nm"].strip().startswith("[") and _rep(x) == ("사업보고서", _ym(E1))])):
        if got1:
            refs.append({"name": name, "date": _iso(got1[0]), "wd": WD[_d(_iso(got1[0])).weekday()], "ev": _ev(got1[0])})
    bound = [_back("fs", y_due, 43, fy, "사업보고서 기한")]
    if cons is True:
        bound.append(_back("cfs", y_due, 29, fy, "사업보고서 기한"))
    bound.append(_back("aud", y_due, 8, fy, "사업보고서 기한"))
    out["waits"].append({"fy": fy, "why": why, "ev": ref_ev, "last_fy": f"{_ym(E1)} 결산", "refs": refs,
                         "bound": [b for b in bound if b["date"] >= t0.isoformat()], "y_due": _dw(y_due)})


def _appoint(out, corp_code, A, t0):
    """12월 결산 감사인 선임 — 가장 최근 정기보고서에서 읽은 계약기간이 끝나 새로 뽑는 해에만 기한을 놓는다."""
    targets = []
    for y in (t0.year, t0.year + 1):
        S = dt.date(y, 1, 1)
        if t0 <= roll(S + dt.timedelta(44))[0] <= t0 + dt.timedelta(HORIZON):
            targets.append(S)
    if not targets:
        return
    reps = [d for d in A if _rep(d) and not _gone(d)]
    rep = max(reps, key=lambda d: d["rcept_no"]) if reps else None
    annual = sorted({int(_rep(d)[1][:4]) for d in reps if _rep(d)[0] == "사업보고서"}, reverse=True)
    if not rep:
        out["lines"].append({"text": "감사인 선임: 정기보고서가 없어 계약기간을 읽지 못했습니다.", "ev": None})
        return
    c = contract_of(dart.document_xml(rep["rcept_no"]), fy=int(_rep(rep)[1][:4]))
    title = _bare(rep["report_nm"])
    for S in targets:
        ys = S.year
        if not c:
            out["lines"].append({"text": f"감사인 선임 ({ys}년): 3년 계약이 끝나 새로 뽑는 해에만 기한이 생깁니다. {title}에서 계약기간 글을 찾지 못해 달력에 넣지 않았습니다"
                                         " — 원문 'V. 회계감사인의 감사의견 등'에서 확인하세요.", "ev": _ev(rep)})
            continue
        ev = _ev(rep, listing._mark(None, c["text"]))
        if c["end"] >= ys:
            out["lines"].append({"text": f"감사인 선임 ({ys}년): 계약기간 글 {_ctext(c)} → {c['end']}년까지 계약 중이라 {ys}년에는 선임 기한이 없습니다.", "ev": ev})
            continue
        if c["end"] < ys - 1:
            out["lines"].append({"text": f"감사인 선임 ({ys}년): 읽은 계약기간 {_ctext(c)}이 {c['end']}년에 끝나 지금 계약을 알 수 없습니다 — 원문에서 확인하세요.", "ev": ev})
            continue
        fy = f"{ys}년 감사"
        note = f"계약기간 글 {_ctext(c)} → {c['end']}년에 끝나 {ys}년에 새로 뽑음 (외부감사법 제10조 ③ 연속 3개 사업연도)"
        big = assets_ofs(corp_code, [y for y in annual if y <= ys - 1][:1])
        if not big:
            out["lines"].append({"text": f"감사인 선임 ({ys}년): {note} — 그런데 최근 사업보고서 주요계정에서 별도 자산총계를 읽지 못해 감사위원회를 두어야 하는 회사"
                                         f"(개시일 전날까지)인지 아닌지(개시일부터 45일)를 가르지 못했습니다.", "ev": ev})
            continue
        size = f"별도 자산총계 {big['value'] / 1e8:,.0f}억원 ({big['year']}년 사업보고서 주요계정)"
        if big["value"] >= TWO_TRIL:
            day = S - dt.timedelta(1)
            it = _item("appt_ac", day, fy, f"개시일 {_dw(S)} 전날 = {_dw(day)}", ev=ev,
                       note=f"{note} · {size} — 2조원 이상이라 감사위원회 의무 (상법 시행령 제37조 ①). 리츠·공공기관·회생절차·신규상장(첫 정기주총 전)이면 의무가 없어 개시일부터 45일 — 이 화면은 가리지 않음")
            if rest_of(day):
                it.update(flag="쉬는 날", flag_say=f"이날은 {rest_of(day)} — 미루는 규정이 없어 그대로 둠")
        else:
            it = _fwd("appt", S, 44, fy, "개시일", ev=ev, note=f"{note} · {size} — 2조원 미만 (금융회사라 금융회사지배구조법으로 감사위원회를 두어야 하면 개시일 전날까지)")
        if it["date"] >= t0.isoformat():
            out["items"].append(it)


def _check(corp_code, today):
    t0 = _d(today)
    co = dart.company(corp_code) or {}
    cls = co.get("corp_cls") or ""
    corp = {"corp_code": corp_code, "corp_name": co.get("corp_name") or corp_code, "stock_code": co.get("stock_code") or "",
            "corp_cls": cls, "market": MARKET.get(cls, ""), "acc_mt": co.get("acc_mt") or ""}
    out = {"corp": corp, "asof": today, "ok": True, "why": "", "items": [], "waits": [], "lines": [], "consolidated": None}
    if cls not in ("Y", "K"):
        out.update(ok=False, why=f"{MARKET.get(cls, '상장회사가 아님')} — 유가증권·코스닥 상장회사만 셉니다")
        return out
    try:
        m = int(corp["acc_mt"])
        assert 1 <= m <= 12
    except (ValueError, AssertionError):
        out.update(ok=False, why="기업개황에 결산월이 없어 기한을 셀 수 없습니다")
        return out
    start = (t0 - dt.timedelta(LOOKBACK)).isoformat()
    A, a_all = filings(corp_code, "A", start, today)
    I, i_all = filings(corp_code, "I", start, today)
    if not (a_all and i_all):
        out["lines"].append({"text": f"공시 목록이 {LIST_PAGES * 100}건을 넘어 오래된 공시는 읽지 못했습니다 — 작년 참고 날짜나 지난 보고서의 '제출함' 표시가 빠질 수 있습니다.", "ev": None})
    annual = [d for d in A if _rep(d) and _rep(d)[0] == "사업보고서" and not _gone(d)]
    firsts = [d for d in annual if not d["report_nm"].strip().startswith("[")] or annual
    if firsts:
        last = max(firsts, key=lambda d: d["rcept_no"])
        out["consolidated"] = "연" in (last.get("rm") or "")
        out["basis"] = f"{_bare(last['report_nm'])} 공시 목록 표시 '{'연결 포함' if out['consolidated'] else '연결 없음'}'"
    else:
        out["lines"].append({"text": "공시 목록에 사업보고서가 없어 연결재무제표를 내는지 알 수 없습니다 — 감사 전 연결재무제표 기한은 세지 않았습니다.", "ev": None})
    end_now = _month_end(t0.year, m) if t0 <= _month_end(t0.year, m) else _month_end(t0.year + 1, m)
    ends = [_shift(end_now, -12 * k) for k in (2, 1, 0)] + [_shift(end_now, 12)]
    lim = t0 + dt.timedelta(HORIZON)
    for E in ends:
        for kind, back, n in (("q", 9, 45), ("h", 6, 45), ("q", 3, 45), ("y", 0, 90)):
            pe = _shift(E, -back)
            typ = {"q": "분기보고서", "h": "반기보고서", "y": "사업보고서"}[kind]
            it = _fwd(kind, pe, n, f"{typ} ({_ym(pe)})", "끝난 날")
            if not (t0.isoformat() <= it["date"] <= lim.isoformat()):
                continue
            done = [d for d in A if not _gone(d) and _rep(d) == (typ, _ym(pe))]
            if done:
                it.update(status="제출함", status_ev=_ev(done[0]))
            out["items"].append(it)
    for E in ends:
        if E + dt.timedelta(30) <= lim:
            _cycle(out, A, I, E, t0, out["consolidated"])
    if m == 12:
        _appoint(out, corp_code, A, t0)
    else:
        out["lines"].append({"text": f"감사인 선임: {m}월 결산이라 세지 않았습니다 (계약기간 글이 어느 사업연도인지 갈리지 않음).", "ev": None})
    order = list(KINDS)
    out["items"].sort(key=lambda r: (r["date"], order.index(r["kind"])))
    for r in out["items"]:
        r["days"] = (_d(r["date"]) - t0).days
    return out


def check(corp_code, today=None):
    if not re.fullmatch(r"\d{8}", str(corp_code or "")):
        raise ValueError("회사 코드 형식 오류")
    today = today or dt.datetime.now(dart._KST).date().isoformat()
    _d(today)
    return screen._memo(("deadline", corp_code, today), lambda: _check(corp_code, today), ttl=1800)


def criteria():
    """기준표 (탭 ④·⑪과 같은 자리) — 기한마다 세는 법·쉬는 날 처리·근거 법령(시행일)·금감원 안내. 계산이 쓰는 같은 상수에서 만든다."""
    return {"checked": CHECKED, "rows": [dict(K, key=k) for k, K in KINDS.items()], "agm": AGM_SAY, "reads": READS,
            "holi": {"from": HOLI_FROM, "to": HOLI_TO, "days": [{"date": d, "wd": WD[_d(d).weekday()], "name": n} for d, n in sorted(HOLIDAYS.items())],
                     "refs": HOLI_REFS},
            "horizon": HORIZON, "skipped": SKIPPED}
