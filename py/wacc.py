"""WACC 계산 (㉘ 탭) — 유사기업(상장사)을 넣으면 공시와 시세로 유사기업 표를 채우고 가중평균자본비용(WACC)을 계산한다.
엑셀은 DCF · WACC · Proxy 세 시트로, 수식이 살아 있는 채로 내려 준다 (DCF의 할인율은 WACC 시트를, WACC 시트의 칸은 Proxy 시트의 칸을 가리킨다).
DCF 입력값(받은 추정치)을 넣지 않으면 DCF 시트는 양식만 싣고 WACC · Proxy만 채운다.

유사기업마다 받는 것
  재무제표   DART 정기보고서 재무제표(연결, 없으면 별도) — 평가기준일 이전에 끝난 가장 최근 보고기간
  이자부부채 재무상태표 부채 계정 가운데 이름에 차입금 · 사채 · 리스부채 · 유동성장기부채가 든 것 (화면에서 넣고 뺄 수 있다)
  주식수     DART 정기보고서 '주식의 총수' 보통주 — 발행주식수 · 자기주식수 · 유통주식수
  종가       네이버 일별 시세 — 평가기준일(쉬는 날이면 그 앞 거래일) 종가.  시가총액 = 종가 × 유통주식수
  세율       법인세비용차감전순이익이 든 과세표준 구간의 법인세율 × 1.1(지방소득세)
  베타       주간 수익률로 계산(네이버 종가 · 코스피 지수 · 2년 104주 · 5년 260주), 조정베타 = 실질베타 × 2/3 + 1/3.
             한국공인회계사회 베타 조회 결과를 붙여 넣으면 그 값을 쓴다.
계산
  비차입베타 = 조정베타 ÷ (1 + 부채/시가총액 × (1 − 세율))
  차입베타   = 유사기업 비차입베타 × (1 + (1 − 대상회사 세율) × 목표 부채/시가총액)
  자기자본비용 = 무위험이자율 + 시장위험프리미엄 × 차입베타 + 규모프리미엄 (+ 회사특수위험)
  WACC = 자기자본비용 × 자기자본 비중 + 세전 부채비용 × (1 − 세율) × 부채 비중,  부채 비중 = 목표 부채/시가총액 ÷ (1 + 목표 부채/시가총액)
DCF (받은 추정치를 넣었을 때)
  잉여현금흐름 = 세후영업이익 + 감가상각비 + 순운전자본 변동(현금흐름 부호) − 투자액
  투자액     추정기간은 넣은 투자계획, 영구기간만 투자액 = 감가상각비. 투자액 줄이 비어 있으면 감가상각비로 대신 채우지 않고 멈춘다
  감가상각비 '회사 추정 그대로' 또는 '기존 자산분 + 신규 투자분(투자액 ÷ 내용연수, 취득한 해는 반년치)' — 뒤쪽은 신규분을 영업이익에서도 뺀다
  영구가치   영구기간 FCF(마지막 해 × (1 + 영구성장률)) × 마지막 해 현가계수 ÷ (WACC − 영구성장률).  할인기간은 기말 기준 1, 2, 3 …
  주식가치 = 영업가치 + 비영업자산 − 이자부부채,  주당가치 = 주식가치 × 금액 단위 ÷ 총 주식 수
추정 금지: 무위험이자율 · 시장위험프리미엄 · 규모프리미엄 · 세전 부채비용 · 대상회사 세율은 넣은 값만 쓴다(기본값 없음).
  받지 못한 값 · 구간을 정하지 못한 세율 · 점이 모자란 베타는 비워 두고 어느 칸인지 알린다.
"""
import calendar
import datetime as dt
import io
import json
import math
import re
import statistics
import zipfile
from collections import OrderedDict
from urllib.parse import quote

import requests

import dart
import market

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
CHECKED = "2026-12-18"
TAX_FROM, TAX_TO = dt.date(2023, 1, 1), dt.date(2025, 12, 31)
TAX_TABLE = [(200_000_000, 0.09), (20_000_000_000, 0.19), (300_000_000_000, 0.21), (None, 0.24)]
TAX_SRC = ("국세청 누리집 법인세 법정세율표(2025년 기준) — 2023.1.1.~2025.12.31. 개시 사업연도. 법인세법 제55조는 2025.12.23. 개정(법률 제21217호)되어 "
           "그 뒤 개시 사업연도는 세율이 다르므로 자동으로 넣지 않는다 (국가법령정보센터 현행본의 세율표는 그림이라 글자로 대조하지 못함)")
LOCAL = 1.1
N2, N5 = 104, 260
INDEX = "KOSPI"
MAX_PEERS = 12
REPRT = {"11011": "사업보고서", "11012": "반기보고서", "11013": "1분기보고서", "11014": "3분기보고서"}
_PEERS = OrderedDict()
_INDEX = {}

_PICK = re.compile(r"차입금|사채|리스부채|유동성장기부채")
_PICK_NOT = re.compile(r"자산|채권|대여|회사채|국공채|미수|투자")
_ASK = re.compile(r"우선주부채|상환전환|전환상환|금융부채|파생상품부채|장기부채")
_HEAD_ID = {"ifrs-full_Assets", "ifrs-full_CurrentAssets", "ifrs-full_NoncurrentAssets", "ifrs-full_Equity", "ifrs-full_EquityAndLiabilities",
            "ifrs-full_Liabilities", "ifrs-full_CurrentLiabilities", "ifrs-full_NoncurrentLiabilities"}
_HEAD_NM = {"자산총계", "유동자산", "비유동자산", "자본총계", "자본과부채총계", "부채와자본총계", "부채및자본총계", "부채총계", "유동부채", "비유동부채", "자산", "부채", "자본"}
_LIAB_ID = {"ifrs-full_Liabilities", "ifrs-full_CurrentLiabilities", "ifrs-full_NoncurrentLiabilities"}
_LIAB_NM = {"부채총계", "유동부채", "비유동부채", "부채"}
_CODE_A = re.compile(r"^A(?=[0-9A-Z]{6}$)")


def _date(s):
    try:
        return dt.date.fromisoformat(str(s or "")[:10])
    except ValueError:
        raise ValueError("평가기준일을 넣어 주세요 (예: 2025-12-31).") from None


def _numin(v):
    """화면에서 넣은 숫자 글 → float (쉼표 · % 뗌). 비었으면 None, 숫자가 아니면 ValueError."""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v) if math.isfinite(v) else None
    t = str(v).replace(",", "").replace("%", "").strip()
    if not t:
        return None
    try:
        x = float(t)
    except ValueError:
        raise ValueError(f"숫자로 읽지 못했습니다: '{str(v)[:20]}'") from None
    if not math.isfinite(x):
        raise ValueError(f"숫자로 읽지 못했습니다: '{str(v)[:20]}'")
    return x


def _pct(v, name, lo=0.0, hi=100.0):
    """% 단위로 넣은 값 → 비율 (3.385 → 0.03385). 비었으면 None."""
    x = _numin(v)
    if x is None:
        return None
    if not lo <= x <= hi:
        raise ValueError(f"{name}: {x:g}% — {lo:g}~{hi:g}% 사이로 넣어 주세요 (% 단위).")
    return x / 100


def _nz(s):
    return re.sub(r"\s+", "", s or "")


def _naver(symbol, count):
    """네이버 일별 시세 → {날짜: 종가}. 액면분할 등은 소급 조정된 값이다(배당은 조정하지 않음)."""
    try:
        r = requests.get(market.NAVER, params={"symbol": symbol, "timeframe": "day", "count": int(count), "requestType": 0},
                         headers={"User-Agent": "Mozilla/5.0"}, timeout=40)
        r.raise_for_status()
    except RuntimeError:
        raise
    except Exception as ex:
        raise RuntimeError(f"네이버 시세를 받지 못했습니다 ({type(ex).__name__})") from None
    out = {}
    for m in re.finditer(r'data="(\d{4})(\d\d)(\d\d)\|[^|]*\|[^|]*\|[^|]*\|([0-9.]+)\|', r.text):
        out[dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))] = float(m.group(4))
    return out


def _count(d):
    """평가기준일 앞 5년 남짓의 거래일이 다 들어오게 받을 줄 수."""
    back = max(0, (dt.date.today() - d).days)
    return min(99999, (back + 5 * 366 + 90) * 5 // 7 + 40)


def last_friday(d):
    return d - dt.timedelta(days=(d.weekday() - 4) % 7)


def weekly(px, end, n):
    """{날짜: 종가} → 주마다 그 주(토~금) 마지막 거래일 종가 n+1개, 오래된 것부터. 거래가 없던 주는 None."""
    days = sorted(px)
    out, k = [], len(days) - 1
    for i in range(n + 1):
        hi = end - dt.timedelta(days=7 * i)
        lo = hi - dt.timedelta(days=6)
        while k >= 0 and days[k] > hi:
            k -= 1
        out.append(px[days[k]] if k >= 0 and days[k] >= lo else None)
    return out[::-1]


def beta(stock, index):
    """주별 값 두 줄 → (실질베타, 쓴 수익률 개수). 단순 수익률, 베타 = 공분산 ÷ 지수 분산. 네 값이 다 있는 주만 쓴다."""
    xs, ys = [], []
    for i in range(1, min(len(stock), len(index))):
        a, b, c, e = stock[i - 1], stock[i], index[i - 1], index[i]
        if None in (a, b, c, e) or a <= 0 or c <= 0:
            continue
        ys.append(b / a - 1)
        xs.append(e / c - 1)
    if len(xs) < 2:
        return None, len(xs)
    mx, my = statistics.fmean(xs), statistics.fmean(ys)
    var = sum((x - mx) ** 2 for x in xs)
    if var <= 0:
        return None, len(xs)
    return sum((x - mx) * (y - my) for x, y in zip(xs, ys)) / var, len(xs)


def adjusted(raw):
    return None if raw is None else raw * 2 / 3 + 1 / 3


def betas(px, idx, d):
    """종목 · 지수 일별 종가 → 2년 · 5년 주간 베타. 수익률 개수가 모자라면 그 기간은 값을 내지 않는다."""
    end = last_friday(d)
    out = {"end": end.isoformat()}
    for key, n in (("2", N2), ("5", N5)):
        raw, k = beta(weekly(px, end, n), weekly(idx, end, n))
        ok = raw is not None and k == n
        out["raw" + key], out["adj" + key], out["n" + key] = (raw if ok else None), (adjusted(raw) if ok else None), k
    return out


def _index(d):
    if d not in _INDEX:
        px = _naver(INDEX, _count(d))
        if len(px) < 30:
            raise RuntimeError("코스피 지수 시세를 받지 못했습니다.")
        if len(_INDEX) > 8:
            _INDEX.clear()
        _INDEX[d] = px
    return _INDEX[d]


def find(q):
    """넣은 글(이름 또는 종목코드) → 상장사 한 곳. 정하지 못하면 후보를 알리고 멈춘다."""
    t = str(q or "").strip()
    if not t:
        raise ValueError("유사기업 이름이 비었습니다.")
    code = _CODE_A.sub("", t.upper())
    hits = [c for c in dart.search(code if re.fullmatch(r"[0-9A-Z]{6}", code) else t, limit=40) if c.get("stock_code")]
    exact = [c for c in hits if c["stock_code"] == code or dart._norm(c["corp_name"]) == dart._norm(t)]
    if len(exact) == 1:
        return exact[0]
    if not exact and len(hits) == 1:
        return hits[0]
    if not hits:
        raise ValueError(f"'{t[:20]}' — 상장사 목록에서 찾지 못했습니다. 종목코드 6자리로 넣어 보세요.")
    names = ", ".join(f"{c['corp_name']}({c['stock_code']})" for c in (exact or hits)[:6])
    raise ValueError(f"'{t[:20]}' — 여러 회사가 나옵니다: {names}. 종목코드로 넣어 주세요.")


def _reports(d):
    out = []
    for y in (d.year, d.year - 1, d.year - 2):
        for m, code in ((12, "11011"), (9, "11014"), (6, "11012"), (3, "11013")):
            if dt.date(y, m, calendar.monthrange(y, m)[1]) <= d:
                out.append((y, code))
    return out[:5]


def _shares(rows):
    """'주식의 총수' 줄들 → 보통주 발행 · 자기 · 유통 주식수와 결산일. 보통주 줄이 없으면 합계 줄(알림을 붙인다)."""
    row = next((r for r in rows if "보통" in (r.get("se") or "")), None)
    total = row is None
    if row is None:
        row = next((r for r in rows if (r.get("se") or "").strip() == "합계"), None)
    if row is None:
        return None
    issued = dart.num(row.get("istc_totqy"))
    if not issued:
        return None
    tre_txt = str(row.get("tesstk_co") or "").strip()
    tre = dart.num(tre_txt)
    if tre is None and tre_txt == "-":
        tre = 0.0
    out = dart.num(row.get("distb_stock_co"))
    return {"issued": issued, "treasury": tre, "out": out if out else (issued - tre if tre is not None else None),
            "stlm": (row.get("stlm_dt") or "")[:10], "rcept_no": row.get("rcept_no"), "total_row": total}


def classify(bs):
    """재무상태표 줄(받은 순서) → 줄마다 liab(부채 묶음 안인지) · pick('auto' 이자부부채로 고름 / 'ask' 확인 필요 / '').
    부채 묶음은 유동부채 · 비유동부채 · 부채총계 줄 뒤부터 다음 묶음 제목 줄 앞까지로 본다. 그런 제목 줄이 하나도 없으면 이름만으로 고른다."""
    on, any_head = False, False
    for r in bs:
        nm = _nz(r["nm"])
        head = r["id"] in _HEAD_ID or nm in _HEAD_NM
        if head:
            on = r["id"] in _LIAB_ID or nm in _LIAB_NM
            any_head = any_head or on
            r["liab"], r["head"] = False, True
        else:
            r["liab"], r["head"] = on, False
    for r in bs:
        nm = _nz(r["nm"])
        r["pick"] = ""
        if r["head"] or r["a"][0] is None or (any_head and not r["liab"]):
            continue
        if _PICK.search(nm) and not _PICK_NOT.search(nm):
            r["pick"] = "auto"
        elif _ASK.search(nm):
            r["pick"] = "ask"
    return any_head


def tax_rate(pretax, stlm, reprt):
    """(법인세율, 까닭). 사업보고서이고 사업연도 개시일이 세율표 범위 안일 때만 구간 세율을 낸다."""
    if reprt != "11011":
        return None, f"{REPRT.get(reprt, '분기')}는 한 해 손익이 아니라 과세표준 구간을 정하지 않았습니다 — 세율을 넣어 주세요."
    try:
        end = dt.date.fromisoformat(stlm)
    except ValueError:
        return None, "결산일을 읽지 못해 세율표를 고르지 못했습니다 — 세율을 넣어 주세요."
    start = dt.date(end.year - 1, end.month, end.day) + dt.timedelta(days=1) if not (end.month == 2 and end.day == 29) else dt.date(end.year - 1, 3, 1)
    if not TAX_FROM <= start <= TAX_TO:
        return None, f"사업연도({start.isoformat()} 개시)가 세율표 범위({TAX_FROM.isoformat()}~{TAX_TO.isoformat()} 개시) 밖입니다 — 세율을 넣어 주세요."
    if pretax is None:
        return None, "법인세비용차감전순이익을 찾지 못했습니다 — 세율을 넣어 주세요."
    for top, rate in TAX_TABLE:
        if top is None or pretax <= top:
            return rate * LOCAL, f"세전이익 {pretax / 1e8:,.1f}억 → 법인세율 {rate * 100:g}% × {LOCAL:g}"
    return None, ""


def _fs(corp_code, y, reprt):
    """재무제표 전체 계정 → (구분, 줄). 연결이 없으면 별도."""
    for div in ("CFS", "OFS"):
        j = dart._json("fnlttSinglAcntAll.json", corp_code=corp_code, bsns_year=str(y), reprt_code=reprt, fs_div=div)
        rows = j.get("list") or []
        if rows:
            return div, rows
    return None, []


def load_peer(q, d):
    """유사기업 한 곳의 자료를 받는다 (DART 2~3회 · 네이버 1회, 지수는 평가기준일마다 1회)."""
    c = find(q)
    key = (c["stock_code"], d)
    if key in _PEERS:
        _PEERS.move_to_end(key)
        return _PEERS[key]
    say = []
    sh = rep = None
    tried = []
    for y, reprt in _reports(d):
        try:
            j = dart._json("stockTotqySttus.json", corp_code=c["corp_code"], bsns_year=str(y), reprt_code=reprt)
        except Exception as ex:
            raise RuntimeError(f"{c['corp_name']}: 주식의 총수를 받지 못했습니다 — {dart.scrub(ex)}") from None
        s = _shares(j.get("list") or [])
        if s and s["stlm"] and s["stlm"] <= d.isoformat():
            sh, rep = s, (y, reprt)
            break
        tried.append(f"{y}년 {REPRT[reprt]}")
        if len(tried) >= 3:
            break
    if not sh:
        raise RuntimeError(f"{c['corp_name']}: 평가기준일 이전 정기보고서의 주식의 총수를 찾지 못했습니다 ({', '.join(tried)}).")
    if tried:
        say.append(f"{', '.join(tried)}는 아직 없거나 결산일이 평가기준일 뒤라 {rep[0]}년 {REPRT[rep[1]]}(결산일 {sh['stlm']})를 썼습니다.")
    if sh["total_row"]:
        say.append("주식의 총수에 보통주 줄이 없어 합계 줄을 썼습니다 — 우선주가 섞였는지 확인하세요.")
    if sh["treasury"] is None:
        say.append("자기주식수를 읽지 못했습니다 — 유통주식수를 넣어 주세요.")
    try:
        div, rows = _fs(c["corp_code"], rep[0], rep[1])
    except Exception as ex:
        raise RuntimeError(f"{c['corp_name']}: 재무제표를 받지 못했습니다 — {dart.scrub(ex)}") from None
    if not rows:
        raise RuntimeError(f"{c['corp_name']}: {rep[0]}년 {REPRT[rep[1]]} 재무제표가 DART 재무제표 조회에 없습니다.")
    if div == "OFS":
        say.append("연결 재무제표가 없어 별도 재무제표를 썼습니다.")
    first = rows[0]
    names = [first.get("thstrm_nm") or "당기", first.get("frmtrm_nm") or "전기", first.get("bfefrmtrm_nm") or "전전기"]

    def lines(divs):
        out = []
        for r in rows:
            if r.get("sj_div") in divs:
                out.append({"nm": (r.get("account_nm") or "").strip(), "id": r.get("account_id") or "",
                            "a": [dart.num(r.get("thstrm_amount")), dart.num(r.get("frmtrm_amount")), dart.num(r.get("bfefrmtrm_amount"))]})
        return out
    bs = lines(("BS",))
    pl = lines(("CIS",)) or lines(("IS",))
    pl_name = next((r.get("sj_nm") for r in rows if r.get("sj_div") in ("CIS", "IS")), "손익계산서")
    if not bs:
        raise RuntimeError(f"{c['corp_name']}: 재무상태표 줄이 없습니다.")
    for i, r in enumerate(bs):
        r["i"] = i
    if not classify(bs):
        say.append("재무상태표에서 부채 묶음(유동부채 · 비유동부채)을 찾지 못해 계정 이름만으로 이자부부채를 골랐습니다 — 고른 계정을 확인하세요.")
    pre = next((k for k, r in enumerate(pl) if r["id"] == "ifrs-full_ProfitLossBeforeTax"), None)
    if pre is None:
        pre = next((k for k, r in enumerate(pl) if re.search(r"법인세(?:비용)?차감전", _nz(r["nm"]))), None)
    tx = next((k for k, r in enumerate(pl) if r["id"] == "ifrs-full_IncomeTaxExpenseContinuingOperations"), None)
    if tx is None:
        tx = next((k for k, r in enumerate(pl) if re.fullmatch(r"법인세비용(?:\(수익\))?|법인세수익\(비용\)", _nz(r["nm"]))), None)
    pretax = pl[pre]["a"][0] if pre is not None else None
    rate, why = tax_rate(pretax, sh["stlm"], rep[1])
    px = _naver(c["stock_code"], _count(d))
    days = [x for x in px if x <= d]
    if not days:
        raise RuntimeError(f"{c['corp_name']}: 평가기준일 이전 종가가 없습니다.")
    pday = max(days)
    if (d - pday).days > 10:
        say.append(f"가장 가까운 종가가 {pday.isoformat()}입니다 — 거래정지 여부를 확인하세요.")
    try:
        bt = betas(px, _index(d), d)
    except RuntimeError as ex:
        bt = {"end": last_friday(d).isoformat(), "raw2": None, "adj2": None, "n2": 0, "raw5": None, "adj5": None, "n5": 0, "why": str(ex)[:160]}
    p = {"code": c["stock_code"], "name": c["corp_name"], "corp_code": c["corp_code"],
         "fs": {"div": "연결" if div == "CFS" else "별도", "year": rep[0], "reprt": rep[1], "report": f"{rep[0]}년 {REPRT[rep[1]]}",
                "stlm": sh["stlm"], "rcept_no": first.get("rcept_no"), "names": names, "pl_name": pl_name},
         "bs": bs, "pl": pl, "pre": pre, "tx": tx, "pretax": pretax, "shares": sh,
         "price": {"date": pday.isoformat(), "close": px[pday]}, "beta": bt, "tax": {"rate": rate, "why": why}, "say": say}
    _PEERS[key] = p
    while len(_PEERS) > 40:
        _PEERS.popitem(last=False)
    return p


def parse_kicpa(text, codes):
    """한국공인회계사회 베타 조회 표를 붙여 넣은 글 → {종목코드: {raw2, adj2, n2, raw5, adj5, n5, end}}.
    줄마다 종목코드 칸 뒤로 한글종목명 · 영문종목명 · 주기 · 종가 · 2년(실질 · 조정 · 포인트수) · 5년(실질 · 조정 · 포인트수)이 온다."""
    out = {}
    want = set(codes)
    for ln in str(text or "").splitlines():
        cells = [x.strip() for x in re.split(r"\t| {2,}", ln.strip())]
        k = next((i for i, x in enumerate(cells) if _CODE_A.sub("", x.upper()) in want), None)
        if k is None:
            continue
        code = _CODE_A.sub("", cells[k].upper())
        f = next((i for i in range(k + 1, len(cells)) if cells[i].lower() in ("weekly", "monthly", "daily", "주간", "월간", "일간")), None)
        if f is None or len(cells) < f + 8:
            raise ValueError(f"한공회 베타 {code} 줄에서 주기 칸(Weekly) 뒤 일곱 칸(종가 · 2년 세 칸 · 5년 세 칸)을 찾지 못했습니다 — 표의 줄을 통째로 붙여 넣어 주세요.")
        if cells[f].lower() not in ("weekly", "주간"):
            raise ValueError(f"한공회 베타 {code} 줄의 주기가 '{cells[f]}'입니다 — 이 화면은 주간(Weekly) 베타를 씁니다.")
        v = [dart.num(x) for x in cells[f + 2:f + 8]]
        if v[1] is None and v[4] is None:
            raise ValueError(f"한공회 베타 {code} 줄에서 조정베타를 읽지 못했습니다.")
        ends = [x for x in cells[:k] if re.fullmatch(r"\d{8}", x)]
        end = ends[1] if len(ends) > 1 else (ends[0] if ends else "")
        out[code] = {"raw2": v[0], "adj2": v[1], "n2": int(v[2]) if v[2] is not None else None,
                     "raw5": v[3], "adj5": v[4], "n5": int(v[5]) if v[5] is not None else None,
                     "end": f"{end[:4]}-{end[4:6]}-{end[6:]}" if end else ""}
    return out


STAT = {"mean": ("평균", statistics.fmean), "median": ("중앙값", statistics.median)}
PERIOD = {"5": "5년 주간", "2": "2년 주간"}


def _state(x, d):
    """화면이 보낸 유사기업 한 줄(이름 · 고친 값) → 계산에 쓸 값. 받지 못하면 error만 담는다."""
    try:
        p = load_peer(x.get("q"), d)
    except (ValueError, RuntimeError) as ex:
        return {"q": str(x.get("q") or "")[:40], "error": str(ex)}
    except Exception as ex:
        return {"q": str(x.get("q") or "")[:40], "error": f"자료를 받지 못했습니다 — {dart.scrub(ex)[:200]}"}
    pick = x.get("pick")
    if pick is None:
        pick = [r["i"] for r in p["bs"] if r["pick"] == "auto"]
    else:
        ok = {r["i"] for r in p["bs"] if not r["head"] and r["a"][0] is not None}
        pick = sorted({int(i) for i in pick if isinstance(i, (int, float)) and int(i) in ok})
    debt = sum(p["bs"][i]["a"][0] for i in pick)
    edit = {}
    price = _numin(x.get("price"))
    out = _numin(x.get("out"))
    tax = _pct(x.get("tax"), f"{p['name']} 세율")
    if price is not None:
        edit["price"] = True
    if out is not None:
        edit["out"] = True
    if tax is not None:
        edit["tax"] = True
    price = p["price"]["close"] if price is None else price
    out = p["shares"]["out"] if out is None else out
    tax = p["tax"]["rate"] if tax is None else tax
    return {"q": p["code"], "p": p, "pick": pick, "debt": debt, "price": price, "out": out, "tax": tax, "edit": edit,
            "mcap": price * out if price and out else None}


def calc(st):
    """화면 상태 → 유사기업 표 · 평균 · WACC 단계. 빠진 칸은 need에 적고 그 뒤 단계는 계산하지 않는다."""
    d = _date(st.get("date"))
    items = [x for x in (st.get("peers") or []) if str((x or {}).get("q") or "").strip()]
    if not items:
        raise ValueError("유사기업을 한 곳 이상 넣어 주세요.")
    if len(items) > MAX_PEERS:
        raise ValueError(f"유사기업은 {MAX_PEERS}곳까지 넣을 수 있습니다.")
    S = [_state(x, d) for x in items]
    seen, need, say = set(), [], []
    for s in S:
        if "error" in s:
            need.append(f"{s['q']}: {s['error']}")
        elif s["q"] in seen:
            s["error"] = "같은 회사를 두 번 넣었습니다."
            need.append(f"{s['p']['name']}: 같은 회사를 두 번 넣었습니다.")
        else:
            seen.add(s["q"])
    good = [s for s in S if "error" not in s]
    kic = parse_kicpa(st.get("kicpa"), [s["q"] for s in good]) if str(st.get("kicpa") or "").strip() else {}
    if str(st.get("kicpa") or "").strip() and not kic:
        need.append("한공회 베타: 붙여 넣은 글에서 유사기업의 종목코드가 든 줄을 찾지 못했습니다.")
    P = st.get("params") or {}
    period = P.get("period") if P.get("period") in PERIOD else "5"
    bstat = P.get("beta_stat") if P.get("beta_stat") in STAT else "mean"
    dstat = P.get("de_stat") if P.get("de_stat") in STAT else "mean"
    rows = []
    for s in good:
        p = s["p"]
        b = kic.get(s["q"]) if kic else p["beta"]
        src = "한공회" if kic else "계산"
        if kic and s["q"] not in kic:
            need.append(f"{p['name']}: 한공회 베타 줄이 없습니다 (붙여 넣은 표에 {s['q']} 없음).")
            b = {}
        r = {"q": s["q"], "name": p["name"], "code": p["code"], "debt": s["debt"], "price": s["price"], "out": s["out"], "mcap": s["mcap"],
             "tax": s["tax"], "edit": s["edit"], "pick": s["pick"], "beta_src": src,
             "b2": b.get("adj2"), "b5": b.get("adj5"), "raw2": b.get("raw2"), "raw5": b.get("raw5"), "n2": b.get("n2"), "n5": b.get("n5"),
             "beta_end": b.get("end") or "", "calc_beta": p["beta"]}
        if s["mcap"] is None or s["mcap"] <= 0:
            need.append(f"{p['name']}: 유통주식수(또는 종가)가 없어 시가총액을 내지 못했습니다.")
            r["de"] = r["dv"] = None
        else:
            r["de"], r["dv"] = s["debt"] / s["mcap"], s["debt"] / (s["debt"] + s["mcap"])
        if s["tax"] is None:
            need.append(f"{p['name']}: 세율 — {p['tax']['why']}")
        for k in ("2", "5"):
            bb = r["b" + k]
            r["u" + k] = bb / (1 + r["de"] * (1 - r["tax"])) if None not in (bb, r["de"], r["tax"]) else None
        if r["b" + period] is None:
            why = p["beta"].get("why") or f"주간 수익률 {p['beta'].get('n' + period, 0)}개 (필요 {N5 if period == '5' else N2}개)"
            need.append(f"{p['name']}: {PERIOD[period]} 베타가 없습니다 — " + ("한공회 표의 그 칸이 비었습니다." if kic else f"{why}. 한공회 베타를 붙여 넣거나 기간을 바꾸세요."))
        rows.append(r)
        for t in p["say"]:
            say.append(f"{p['name']}: {t}")
        if any(x["pick"] == "ask" for x in p["bs"]) and items[[i for i, z in enumerate(S) if z is s][0]].get("pick") is None:
            say.append(f"{p['name']}: 이자부부채인지 확인이 필요한 계정이 있습니다 — " + ", ".join(x["nm"] for x in p["bs"] if x["pick"] == "ask")[:120])

    def stat(key, fn):
        v = [r[key] for r in rows if r.get(key) is not None]
        return fn(v) if v else None
    agg = {name: {k: stat(k, STAT[name][1]) for k in ("de", "dv", "tax", "b2", "u2", "b5", "u5")} for name in STAT}
    num = {}
    for k, nm, lo, hi in (("rf", "무위험이자율", 0, 30), ("mrp", "시장위험프리미엄", 0, 30), ("srp", "규모프리미엄", 0, 30),
                          ("csr", "회사특수위험", 0, 30), ("kd", "세전 부채비용", 0, 100), ("tax", "대상회사 세율", 0, 60)):
        num[k] = _pct(P.get(k), nm, lo, hi)
        if num[k] is None and k != "csr":
            need.append(f"{nm}을(를) 넣어 주세요 (% 단위).")
    steps = None
    if not need and rows:
        bu, de = agg[bstat]["u" + period], agg[dstat]["de"]
        t, csr = num["tax"], num["csr"] or 0.0
        bl = bu * (1 + (1 - t) * de)
        ke = num["rf"] + num["mrp"] * bl + num["srp"] + csr
        kda = num["kd"] * (1 - t)
        wd = de / (1 + de)
        steps = {"rf": num["rf"], "mrp": num["mrp"], "bu": bu, "de": de, "tax": t, "bl": bl, "srp": num["srp"], "csr": csr, "ke": ke,
                 "kd": num["kd"], "kd_after": kda, "we": 1 - wd, "wd": wd, "wacc": ke * (1 - wd) + kda * wd}
    peers = []
    for s in S:
        if "error" in s:
            peers.append({"q": s["q"], "error": s["error"]})
            continue
        p = s["p"]
        r = next(x for x in rows if x["q"] == s["q"])
        liab = [{"i": x["i"], "nm": x["nm"], "a": x["a"][0], "pick": x["pick"], "liab": x["liab"]}
                for x in p["bs"] if not x["head"] and x["a"][0] is not None and (x["liab"] or x["pick"] or x["i"] in s["pick"])]
        peers.append({**r, "fs": p["fs"], "shares": p["shares"], "price0": p["price"], "tax0": p["tax"], "liab": liab,
                      "others": [{"i": x["i"], "nm": x["nm"], "a": x["a"][0]} for x in p["bs"]
                                 if not x["head"] and x["a"][0] is not None and not (x["liab"] or x["pick"] or x["i"] in s["pick"])]})
    return {"date": d.isoformat(), "peers": peers, "agg": agg, "steps": steps, "need": need, "say": say, "dcf": dcf_calc(st.get("dcf"), steps),
            "opts": {"period": period, "beta_stat": bstat, "de_stat": dstat, "beta_src": "한공회" if kic else "계산"},
            "labels": {"period": PERIOD[period], "beta_stat": STAT[bstat][0], "de_stat": STAT[dstat][0]}}


DCF_MAX_N = 10
DCF_BLANK_N = 5
DCF_UNITS = {"1": "원", "1000": "천원", "1000000": "백만원"}
DCF_LINES = (("rev", "매출액"), ("cogs", "매출원가"), ("opex", "판매관리비"), ("ebit", "영업이익"), ("tax", "법인세"), ("da", "감가상각비"),
             ("nwc", "순운전자본 변동"), ("inv1", "유형자산 투자"), ("inv2", "무형자산 투자"), ("inv3", "그 밖의 투자"))
DCF_INV = ("inv1", "inv2", "inv3")
DCF_BUMP = (-0.01, -0.005, 0.0, 0.005, 0.01)
DCF_NWC = {"cf": "현금흐름표 부호 (음수 = 돈이 나감)", "inc": "증가액 (양수 = 돈이 나감)"}
DCF_DA = {"asis": "회사 추정 그대로", "split": "기존 자산분만 (신규 투자분은 다시 계산)"}
_DASH = {"-", "–", "—", "−"}


def _amt(v, name):
    """붙여 넣은 금액 글 → float. 빈칸은 None, '-'는 0, (1,234) · △1,234는 음수. 숫자가 아니면 ValueError."""
    if v is None:
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if not math.isfinite(v):
            raise ValueError(f"{name}: 숫자가 아닙니다.")
        return float(v)
    t = re.sub(r"[\s,₩원]", "", str(v))
    if not t:
        return None
    if t in _DASH:
        return 0.0
    neg = False
    if t.startswith("(") and t.endswith(")"):
        neg, t = True, t[1:-1]
    if t[:1] in "△▲−–":
        neg, t = True, t[1:]
    try:
        x = float(t)
    except ValueError:
        raise ValueError(f"{name}: '{str(v)[:20]}'은(는) 숫자가 아닙니다.") from None
    if not math.isfinite(x):
        raise ValueError(f"{name}: '{str(v)[:20]}'은(는) 숫자가 아닙니다.")
    return -x if neg else x


def _weight(a, life):
    """취득한 해로부터 a년 뒤의 해에 상각하는 연수 — 취득한 해는 반년(한 해의 가운데 취득), 그 뒤 해마다 1년, 내용연수가 끝나는 해는 남은 만큼."""
    return max(0.0, min(a + 1, life + 0.5) - max(a, 0.5))


def _dcf_blank(n=DCF_BLANK_N):
    return {"n": n, "rows": {k: [None] * n for k, _ in DCF_LINES}, "life": {}, "rate": None, "g": None, "noa": None, "ibd": None,
            "shares": None, "unit": None, "years": [None] * n}


def _dcf_vals(I, w):
    """넣은 값 → DCF 시트의 모든 칸 값. 엑셀 수식과 같은 순서로 계산한다 (빈칸은 엑셀처럼 0으로 읽힌다 — 빈칸이 남은 채로 결과를 내지 않는 일은 _dcf_read가 맡는다)."""
    n, X = I["n"], I["rows"]

    def z(v):
        return 0.0 if v is None else v
    g, rate, noa, ibd, unit, sh = z(I["g"]), z(I["rate"]), z(I["noa"]), z(I["ibd"]), z(I["unit"]), z(I["shares"])
    V = {"w": w}
    for k in DCF_INV:
        life = I["life"].get(k)
        V["new_" + k] = [sum(z(X[k][i]) * _weight(j - i, life) for i in range(j + 1)) / life if life and life > 0 else 0.0 for j in range(n)]
    V["new"] = [sum(V["new_" + k][j] for k in DCF_INV) for j in range(n)]
    for k in ("rev", "cogs", "opex"):
        V[k] = [z(x) for x in X[k]]
    V["ebit"] = [(X["ebit"][j] if X["ebit"][j] is not None else V["rev"][j] - V["cogs"][j] - V["opex"][j]) - V["new"][j] for j in range(n)]
    V["tax"] = [X["tax"][j] if X["tax"][j] is not None else max(0.0, V["ebit"][j] * rate) for j in range(n)]
    V["nop"] = [V["ebit"][j] - V["tax"][j] for j in range(n)]
    V["da"] = [z(X["da"][j]) + V["new"][j] for j in range(n)]
    V["nwc"] = [z(x) for x in X["nwc"]]
    V["cap"] = [-sum(z(X[k][j]) for k in DCF_INV) for j in range(n)]
    V["fcf"] = [V["nop"][j] + V["da"][j] + V["nwc"][j] + V["cap"][j] for j in range(n)]
    V["per"] = [float(j + 1) for j in range(n)]
    V["pvif"] = [1 / (1 + w) ** p for p in V["per"]]
    V["pv"] = [V["fcf"][j] * V["pvif"][j] for j in range(n)]
    for k in ("rev", "cogs", "opex", "new", "ebit", "tax", "da"):
        V[k + "_t"] = V[k][-1] * (1 + g)
    V["nop_t"] = V["ebit_t"] - V["tax_t"]
    V["cap_t"] = -V["da_t"]
    V["fcf_t"] = V["nop_t"] + V["da_t"] + V["cap_t"]
    V["pvif_t"] = V["pvif"][-1]
    ok = (w - g) > 0
    V["pv_t"] = V["fcf_t"] * V["pvif_t"] / (w - g) if ok else "WACC≤g"
    V["cum"] = sum(V["pv"])
    V["tv"] = V["pv_t"] if ok else 0.0
    V["ev"] = V["cum"] + V["tv"]
    V["eq"] = V["ev"] + noa - ibd
    V["ps"] = V["eq"] * unit / sh if sh > 0 else ""
    e0 = [V["ebit"][j] + V["new"][j] for j in range(n)]
    V["a_nop"] = [e0[j] - (X["tax"][j] if X["tax"][j] is not None else max(0.0, e0[j] * rate)) for j in range(n)]
    V["a_fcf"] = [V["a_nop"][j] + V["nwc"][j] for j in range(n)]
    V["a_pv"] = [V["a_fcf"][j] * V["pvif"][j] for j in range(n)]
    V["a_nop_t"] = V["a_nop"][-1] * (1 + g)
    V["a_fcf_t"] = V["a_nop_t"]
    V["a_pv_t"] = V["a_fcf_t"] * V["pvif_t"] / (w - g) if ok else "WACC≤g"
    V["a_ev"] = sum(V["a_pv"]) + (V["a_pv_t"] if ok else 0.0)
    V["a_ps"] = (V["a_ev"] + noa - ibd) * unit / sh if sh > 0 else ""
    V["a_diff"] = V["ps"] - V["a_ps"] if sh > 0 else ""
    V["sens_w"] = [w + b for b in DCF_BUMP]
    V["sens_g"] = [g + b for b in DCF_BUMP]
    V["sens"] = [[(sum(V["fcf"][j] / (1 + ww) ** V["per"][j] for j in range(n)) + V["nop"][-1] * (1 + gg) / (1 + ww) ** V["per"][-1] / (ww - gg) + noa - ibd) * unit / sh
                  if sh > 0 and (ww - gg) > 0 else "" for gg in V["sens_g"]] for ww in V["sens_w"]]
    return V


def _dcf_read(D):
    """화면이 보낸 DCF 입력 → (숫자로 바꾼 입력, 빠진 칸, 알릴 것, 곁들일 글). 아무것도 넣지 않았으면 입력이 None."""
    D = D if isinstance(D, dict) else {}
    raw = D.get("rows") if isinstance(D.get("rows"), dict) else {}
    life_raw = D.get("life") if isinstance(D.get("life"), dict) else {}
    try:
        n = int(D.get("n") or 0)
    except (TypeError, ValueError):
        n = 0
    need, say = [], []
    if not 1 <= n <= DCF_MAX_N:
        n = DCF_BLANK_N if not n else max(1, min(DCF_MAX_N, n))
        need.append(f"추정 연수를 1~{DCF_MAX_N} 사이로 골라 주세요.")
    try:
        y0 = int(str(D.get("y0") or "").strip() or 0)
    except ValueError:
        y0 = 0
    years = [y0 + j for j in range(n)] if 1990 <= y0 <= 2100 else [None] * n
    lab = [str(y) if y else f"{j + 1}번째 해" for j, y in enumerate(years)]
    name = dict(DCF_LINES)
    X = {}
    for k, nm in DCF_LINES:
        cells = list(raw.get(k) or [])[:n] if isinstance(raw.get(k), list) else []
        cells += [None] * (n - len(cells))
        X[k] = [_amt(c, f"{nm} {lab[j]}") for j, c in enumerate(cells)]
    scal = {k: str(D.get(k) if D.get(k) is not None else "").strip() for k in ("tax_rate", "g", "noa", "ibd", "shares")}
    lives = {k: str(life_raw.get(k) if life_raw.get(k) is not None else "").strip() for k in DCF_INV}
    if all(v is None for k in X for v in X[k]) and not any(scal.values()) and not any(lives.values()):
        return None, [], [], {}
    if years[0] is None:
        need.append("추정 첫 해를 넣어 주세요 (예: 2026).")
    unit = str(D.get("unit") or "")
    if unit not in DCF_UNITS:
        need.append("금액 단위(원 · 천원 · 백만원)를 골라 주세요.")
    have = {}
    for k, nm in DCF_LINES:
        got = [j for j in range(n) if X[k][j] is not None]
        have[k] = len(got) == n
        if got and not have[k]:
            need.append(f"{nm}: {' · '.join(lab[j] for j in range(n) if X[k][j] is None)} 칸이 비었습니다.")
    part = {k: any(v is not None for v in X[k]) for k in X}
    trio = [k for k in ("rev", "cogs", "opex") if have[k]]
    if have["ebit"]:
        if len(trio) == 3:
            off = [j for j in range(n) if abs(X["rev"][j] - X["cogs"][j] - X["opex"][j] - X["ebit"][j]) > max(1.0, 1e-6 * abs(X["ebit"][j]))]
            if off:
                need.append(f"영업이익 줄이 매출액 − 매출원가 − 판매관리비와 다릅니다 ({' · '.join(lab[j] for j in off)}) — 영업이익 줄을 비우거나 맞는 줄로 바꿔 주세요.")
    elif not part["ebit"]:
        if len(trio) < 3 and not any(part[k] and not have[k] for k in ("rev", "cogs", "opex")):
            need.append("영업이익 줄을 넣어 주세요 (또는 매출액 · 매출원가 · 판매관리비 세 줄).")
    rate = None
    if have["tax"]:
        if scal["tax_rate"]:
            need.append("법인세 줄과 세율을 함께 넣었습니다 — 한쪽만 남겨 주세요.")
    elif not part["tax"]:
        rate = _pct(scal["tax_rate"], "DCF 세율", 0, 60)
        if rate is None:
            need.append("법인세 줄을 넣거나 세율을 넣어 주세요 (% 단위).")
    for k in ("da", "nwc"):
        if not part[k]:
            need.append(f"{name[k]} 줄을 넣어 주세요.")
    sign = D.get("nwc_sign") if D.get("nwc_sign") in DCF_NWC else None
    if sign is None:
        need.append("순운전자본 변동 줄의 부호를 골라 주세요 (현금흐름표 부호인지, 증가액인지).")
    elif sign == "inc" and have["nwc"]:
        X["nwc"] = [-v for v in X["nwc"]]
        say.append("순운전자본 변동: 증가액으로 넣은 줄이라 부호를 바꿔 더했습니다 (엑셀 입력값 줄에도 현금흐름 부호로 적음).")
    invs = [k for k in DCF_INV if part[k]]
    if not invs:
        need.append("투자액 줄을 한 줄 이상 넣어 주세요 (회사 투자계획 — 감가상각비로 대신 채우지 않습니다).")
    for k in invs:
        if not have[k]:
            continue
        if any(v > 0 for v in X[k]) and any(v < 0 for v in X[k]):
            need.append(f"{name[k]}: 양수와 음수가 섞여 있습니다 — 나가는 돈만 같은 부호로 넣어 주세요 (처분으로 들어오는 돈은 빼고).")
        elif any(v < 0 for v in X[k]):
            X[k] = [abs(v) for v in X[k]]
            say.append(f"{name[k]}: 음수로 넣은 줄이라 나가는 돈으로 보고 부호를 바꿔 적었습니다.")
    mode = D.get("da_mode") if D.get("da_mode") in DCF_DA else None
    life = {}
    if mode is None:
        need.append("감가상각비 줄이 '회사 추정 그대로'인지 '기존 자산분만'인지 골라 주세요.")
    elif mode == "split":
        if have["tax"]:
            need.append("신규 투자분 상각비를 다시 계산하면 영업이익이 바뀌므로, 법인세는 줄 대신 세율로 넣어 주세요.")
        for k in invs:
            v = _numin(lives[k])
            if v is None:
                need.append(f"{name[k]}: 내용연수(년)를 넣어 주세요.")
            elif not 1 <= v <= 60:
                need.append(f"{name[k]}: 내용연수 {v:g}년 — 1~60 사이로 넣어 주세요.")
            else:
                life[k] = v
    g = _pct(scal["g"], "영구성장률", -5, 15)
    if g is None:
        need.append("영구성장률을 넣어 주세요 (% 단위, 0이면 0).")
    noa, ibd, sh = _amt(scal["noa"], "비영업자산"), _amt(scal["ibd"], "이자부부채"), _amt(scal["shares"], "총 주식 수")
    if noa is None:
        need.append("비영업자산을 넣어 주세요 (없으면 0).")
    if ibd is None:
        need.append("이자부부채를 넣어 주세요 (없으면 0).")
    if sh is None or sh <= 0:
        need.append("총 주식 수를 넣어 주세요.")
    I = {"n": n, "rows": X, "life": life, "rate": rate, "g": g, "noa": noa, "ibd": ibd, "shares": sh,
         "unit": float(unit) if unit in DCF_UNITS else None, "years": years}
    M = {"mode": mode, "sign": sign, "unit": DCF_UNITS.get(unit, ""), "lab": lab, "have": have, "invs": [k for k in invs if have[k]]}
    return I, need, say, M


def dcf_calc(D, steps):
    """DCF 입력 → 잉여현금흐름 · 영업가치 · 주당가치. 넣지 않았으면 None, 빠진 칸이 있으면 need만 돌려준다."""
    I, need, say, M = _dcf_read(D)
    if I is None:
        return None
    if not steps:
        need = need + ["WACC가 계산되어야 DCF를 계산합니다 — 위의 유사기업 · 직접 넣는 값을 먼저 채워 주세요."]
    elif I["g"] is not None and steps["wacc"] - I["g"] <= 0:
        need = need + [f"영구성장률({I['g'] * 100:g}%)이 WACC({steps['wacc'] * 100:.2f}%)보다 낮아야 영구가치를 계산합니다."]
    if need:
        return {"need": need, "say": say}
    n, X, w = I["n"], I["rows"], steps["wacc"]
    V = _dcf_vals(I, w)
    inv = [sum(X[k][j] for k in M["invs"]) for j in range(n)]
    if all(abs(inv[j] - X["da"][j]) <= 0.5 for j in range(n)):
        say.append("투자액 줄이 감가상각비 줄과 같은 값입니다 — 회사 투자계획에서 온 값인지 확인해 주세요 (감가상각비를 그대로 옮긴 값이면 추정기간의 투자가 빠집니다).")
    if V["ebit"][-1] <= 0:
        say.append(f"마지막 해({M['lab'][-1]}) 영업이익이 0 이하라 영구가치가 0 이하로 나옵니다.")
    elif M["have"]["tax"]:
        say.append(f"영구기간 법인세는 마지막 해 법인세 × (1 + 영구성장률)입니다 — 마지막 해 법인세 ÷ 영업이익 = {V['tax'][-1] / V['ebit'][-1] * 100:.1f}% "
                   "(이월결손금 공제로 낮아진 해라면 영구기간 세금이 작게 잡힙니다).")
    show = [k for k in ("rev", "cogs", "opex") if M["have"][k]] + (["new"] if M["mode"] == "split" else []) + ["ebit", "tax", "nop", "da", "nwc", "cap", "fcf", "per", "pvif", "pv"]
    lines = [{"k": k, "name": DCF_TOP[k], "v": V[k], "t": V.get(k + "_t")} for k in show]
    return {"need": [], "say": say, "years": I["years"], "unit": M["unit"], "mode": M["mode"], "lines": lines,
            "sum": {"cum": V["cum"], "tv": V["tv"], "ev": V["ev"], "noa": I["noa"], "ibd": I["ibd"], "eq": V["eq"], "shares": I["shares"], "ps": V["ps"],
                    "wacc": w, "g": I["g"]},
            "alt": {"nop": V["a_nop"], "fcf": V["a_fcf"], "fcf_t": V["a_fcf_t"], "ev": V["a_ev"], "ps": V["a_ps"], "diff": V["a_diff"]},
            "capex": {"plan": sum(inv), "da": sum(V["da"])},
            "sens": {"w": V["sens_w"], "g": V["sens_g"], "ps": V["sens"]}}


DCF_TOP = {"rev": "매출액 (Rev)", "cogs": "매출원가 (COGS)", "opex": "판매관리비 (Operating Expenses)", "new": "(−) 신규 투자분 감가상각비",
           "ebit": "영업이익 (EBIT)", "tax": "법인세 (Income Tax)", "nop": "세후영업이익 (NOPLAT)", "da": "(+) 감가상각비 (D&A)",
           "nwc": "(+) 순운전자본 변동 (Δ NWC)", "cap": "(−) 투자액 (Capex)", "fcf": "잉여현금흐름 (FCF)", "per": "할인기간 (Discount Period)",
           "pvif": "현가계수 (PVIF)", "pv": "현재가치 (PV of FCF)"}
DCF_ROW = {"rev": 7, "cogs": 8, "opex": 9, "new": 10, "ebit": 11, "tax": 12, "nop": 13, "da": 14, "nwc": 15, "cap": 16, "fcf": 17, "per": 18, "pvif": 19, "pv": 20}
DCF_IN0, DCF_RATE = 55, 65
DCF_SCH0 = 69


def _dcf_sheet(B, target, I, M, V, wref, say, why):
    """DCF 시트 — 위는 수식(입력값 묶음과 WACC 시트를 가리킴), 아래 '입력값'이 넣은 값. M이 None이면 넣은 값 없이 양식만 싣는다."""
    X = B.st
    s_t, s_b, s_note = X(font=T_T), X(font=T_B), X(font=T_NOTE)
    s_head, s_fy = X(font=T_B, fill=L_HEAD, border=1, h="center", wrap=True), X(F_FY, T_B, L_HEAD, 1, "center")
    s_lab, s_labb, s_sec = X(border=1), X(font=T_B, border=1), X(font=T_W, fill=L_DARK)
    s_num, s_numb = X(F_ACC, border=1), X(F_ACC, T_B, border=1)
    s_in, s_in_p, s_in_int, s_in_d2, s_in_life = X(F_ACC, T_IN, border=1), X(F_P2, T_IN, border=1), X(F_INT, T_IN, border=1), X(F_D2, T_IN, border=1), X(F_GEN, T_IN, border=1, h="center")
    s_d2, s_d4, s_p2, s_link = X(F_D2, border=1), X(F_D4, border=1), X(F_P2, border=1), X(F_P2, T_G, border=1)
    s_key_l, s_key = X(font=T_B, fill=L_KEY, border=1), X(F_INT, T_B, L_KEY, 1)
    s_ps = X(F_INT, border=1)
    n, R = I["n"], DCF_ROW
    c0, cT = 3, 3 + I["n"]
    a, z, T = col(c0), col(cT - 1), col(cT)
    yc = [col(c0 + j) for j in range(n)]
    blank = M is None
    have = (M or {}).get("have") or {}
    IN = {k: DCF_IN0 + i for i, (k, _) in enumerate(DCF_LINES)}
    r_cum, r_tv, r_ev, r_noa, r_ibd, r_eq, r_unit, r_sh, r_ps, r_w, r_g = 23, 24, 25, 26, 27, 28, 29, 30, 31, 33, 34
    r_an, r_af, r_ap, r_aev, r_aps, r_ad = 37, 38, 39, 40, 41, 42
    r_s0 = 45
    W, G, RT = f"$C${r_w}", f"$C${r_g}", f"$C${DCF_RATE}"
    S = B.sheet("DCF")
    S.widths = {1: 3, 2: 40, **{c: 15 for c in range(c0, max(cT, c0 + 5) + 1)}}
    S.set(1, 2, f"[{target}]" if target else "", s_b)
    S.set(2, 2, "Discounted Cash Flow", s_t)
    S.set(3, 2, "파란 글자 = 넣은 값 · 검은 글자 = 수식 · 초록 글자 = WACC 시트의 칸. 위 표는 아래 '입력값' 묶음을 가리킵니다.", s_note)
    if why:
        S.set(4, 2, why, s_note)
    S.set(5, cT, f"(단위: {M['unit']})" if not blank else "(단위: 아래 '금액 단위' 칸)", s_note)

    def put(r, c, v, sty, f=None):
        S.set(r, c, v, sty, f=f)
    put(6, 2, "FCFF", s_head)
    for j in range(n):
        put(6, c0 + j, I["years"][j], s_fy)
    put(6, cT, "Terminal Value", s_head)
    for k, r in R.items():
        bold = k in ("ebit", "nop", "fcf", "pv")
        put(r, 2, DCF_TOP[k], s_labb if bold else s_lab)
        sty = {"per": s_d2, "pvif": s_d4}.get(k, s_numb if bold else s_num)
        for j, x in enumerate(yc):
            p = yc[j - 1] if j else None
            if k in ("rev", "cogs", "opex"):
                f = f"{x}{IN[k]}" if blank or have.get(k) else None
            elif k == "new":
                f = f"{x}{DCF_SCH0 + 3}"
            elif k == "ebit":
                f = f"IF(ISNUMBER({x}{IN['ebit']}),{x}{IN['ebit']},{x}{R['rev']}-{x}{R['cogs']}-{x}{R['opex']})-{x}{R['new']}"
            elif k == "tax":
                f = f"IF(ISNUMBER({x}{IN['tax']}),{x}{IN['tax']},MAX(0,{x}{R['ebit']}*N({RT})))"
            elif k == "nop":
                f = f"{x}{R['ebit']}-{x}{R['tax']}"
            elif k == "da":
                f = f"{x}{IN['da']}+{x}{R['new']}"
            elif k == "nwc":
                f = f"{x}{IN['nwc']}"
            elif k == "cap":
                f = f"-SUM({x}{IN['inv1']}:{x}{IN['inv3']})"
            elif k == "fcf":
                f = f"SUM({x}{R['nop']}:{x}{R['cap']})"
            elif k == "per":
                f = f"{p}{r}+1" if p else None
            elif k == "pvif":
                f = f"1/(1+{W})^{x}{R['per']}"
            else:
                f = f"{x}{R['fcf']}*{x}{R['pvif']}"
            if k == "per" and not p:
                put(r, c0, V[k][j], s_in_d2)
            elif f is None:
                put(r, c0 + j, None, sty)
            else:
                put(r, c0 + j, V[k][j], sty, f)
        if k in ("rev", "cogs", "opex", "new", "ebit", "tax", "da"):
            if k in ("rev", "cogs", "opex") and not (blank or have.get(k)):
                put(r, cT, None, sty)
            else:
                put(r, cT, V[k + "_t"], sty, f"{z}{r}*(1+{G})")
        elif k == "nop":
            put(r, cT, V["nop_t"], sty, f"{T}{R['ebit']}-{T}{R['tax']}")
        elif k == "cap":
            put(r, cT, V["cap_t"], sty, f"-{T}{R['da']}")
        elif k == "fcf":
            put(r, cT, V["fcf_t"], sty, f"SUM({T}{R['nop']}:{T}{R['cap']})")
        elif k == "pvif":
            put(r, cT, V["pvif_t"], sty, f"{z}{r}")
        elif k == "pv":
            put(r, cT, V["pv_t"], sty, f'IF(({W}-{G})>0,{T}{R["fcf"]}*{T}{R["pvif"]}/({W}-{G}),"WACC≤g")')
        else:
            put(r, cT, None, sty)
    put(R["cap"], cT + 1, "◀ 영구기간은 투자액 = 감가상각비", s_note)
    put(R["nwc"], cT + 1, "◀ 영구기간 운전자본 변동은 두지 않음", s_note)
    put(R["per"], cT + 1, "◀ 기말 기준 (첫 해 = 1)", s_note)

    def line(r, label, v, sty, f=None, note="", key=False):
        put(r, 2, label, s_key_l if key else s_lab)
        put(r, 3, v, s_key if key else sty, f)
        if note:
            put(r, 4, "◀ " + note, s_note)
    put(22, 2, "주식가치 (Equity Value)", s_sec)
    put(22, 3, None, s_sec)
    line(r_cum, "추정기간 현재가치 합계 (Cumulative PV)", V["cum"], s_num, f"SUM({a}{R['pv']}:{z}{R['pv']})")
    line(r_tv, "영구가치의 현재가치 (PV of Terminal Value)", V["tv"], s_num, f"N({T}{R['pv']})", "영구기간 FCF × 현가계수 ÷ (WACC − 영구성장률)")
    line(r_ev, "영업가치 (Enterprise Value)", V["ev"], s_numb, f"C{r_cum}+C{r_tv}")
    line(r_noa, "(+) 비영업자산 (NOA)", I["noa"], s_in)
    line(r_ibd, "(−) 이자부부채 (IBD)", I["ibd"], s_in)
    line(r_eq, "주식가치 (Equity Value)", V["eq"], s_numb, f"C{r_ev}+C{r_noa}-C{r_ibd}")
    line(r_unit, "금액 단위 (1 = 원 · 1,000 = 천원)", I["unit"], s_in_int)
    line(r_sh, "총 주식 수", I["shares"], s_in_int)
    line(r_ps, "주당 가치 (원)", V["ps"], s_ps, f'IF(N(C{r_sh})>0,C{r_eq}*N(C{r_unit})/C{r_sh},"")', key=True)
    line(r_w, "적용 WACC", V["w"], s_link, wref, "WACC 시트")
    line(r_g, "적용 영구성장률", I["g"], s_in_p)

    put(36, 2, "견줄 값 — 추정기간에도 투자액 = 감가상각비로 둘 때 (투자계획을 반영하지 않은 계산)", s_b)
    put(r_an, 2, "세후영업이익 (회사 추정 그대로)", s_lab)
    put(r_af, 2, "잉여현금흐름 (감가상각비와 투자액이 서로 지워짐)", s_lab)
    put(r_ap, 2, "현재가치", s_lab)
    for j, x in enumerate(yc):
        e0 = f"({x}{R['ebit']}+{x}{R['new']})"
        put(r_an, c0 + j, V["a_nop"][j], s_num, f"{e0}-IF(ISNUMBER({x}{IN['tax']}),{x}{IN['tax']},MAX(0,{e0}*N({RT})))")
        put(r_af, c0 + j, V["a_fcf"][j], s_num, f"{x}{r_an}+{x}{R['nwc']}")
        put(r_ap, c0 + j, V["a_pv"][j], s_num, f"{x}{r_af}*{x}{R['pvif']}")
    put(r_an, cT, V["a_nop_t"], s_num, f"{z}{r_an}*(1+{G})")
    put(r_af, cT, V["a_fcf_t"], s_num, f"{T}{r_an}")
    put(r_ap, cT, V["a_pv_t"], s_num, f'IF(({W}-{G})>0,{T}{r_af}*{T}{R["pvif"]}/({W}-{G}),"WACC≤g")')
    line(r_aev, "영업가치 (견줄 값)", V["a_ev"], s_num, f"SUM({a}{r_ap}:{z}{r_ap})+N({T}{r_ap})")
    line(r_aps, "주당 가치 (원 · 견줄 값)", V["a_ps"], s_ps, f'IF(N(C{r_sh})>0,(C{r_aev}+C{r_noa}-C{r_ibd})*N(C{r_unit})/C{r_sh},"")')
    line(r_ad, "차이 (투자계획 반영 − 견줄 값)", V["a_diff"], s_ps, f'IF(AND(ISNUMBER(C{r_ps}),ISNUMBER(C{r_aps})),C{r_ps}-C{r_aps},"")')

    put(r_s0 - 1, 2, "민감도 — 주당 가치 (원). 세로 = WACC, 가로 = 영구성장률 (영구기간 FCF = 마지막 해 세후영업이익 × (1 + 영구성장률))", s_b)
    put(r_s0, 2, "WACC ＼ 영구성장률", s_head)

    def bump(base, b):
        return base if not b else f"{base}{'+' if b > 0 else '-'}{abs(b):g}"
    for i, b in enumerate(DCF_BUMP):
        put(r_s0, 3 + i, V["sens_g"][i], X(F_P2, T_B, L_HEAD, 1, "center"), bump(G, b))
        put(r_s0 + 1 + i, 2, V["sens_w"][i], X(F_P2, T_B, L_HEAD, 1, "center"), bump(W, b))
    for i in range(len(DCF_BUMP)):
        rr = r_s0 + 1 + i
        for jx in range(len(DCF_BUMP)):
            cc = col(3 + jx)
            ww, gg = f"$B{rr}", f"{cc}${r_s0}"
            body = "+".join(f"${x}${R['fcf']}/(1+{ww})^${x}${R['per']}" for x in yc)
            f = (f'IF(AND(N($C${r_sh})>0,({ww}-{gg})>0),({body}+${z}${R["nop"]}*(1+{gg})/(1+{ww})^${z}${R["per"]}/({ww}-{gg})'
                 f'+$C${r_noa}-$C${r_ibd})*N($C${r_unit})/$C${r_sh},"")')
            put(rr, 3 + jx, V["sens"][i][jx], s_key if DCF_BUMP[i] == 0 and DCF_BUMP[jx] == 0 else s_ps, f)

    put(DCF_IN0 - 2, 2, "입력값 — 회사 추정 자료에서 옮긴 값", s_sec)
    for c in range(3, cT + 1):
        put(DCF_IN0 - 2, c, None, s_sec)
    put(DCF_IN0 - 1, 2, "항목", s_head)
    for j, x in enumerate(yc):
        put(DCF_IN0 - 1, c0 + j, I["years"][j] if I["years"][j] is not None else "", s_fy, f'IF(ISNUMBER({x}6),{x}6,"")')
    put(DCF_IN0 - 1, cT, "내용연수(년)", s_head)
    mode = (M or {}).get("mode")
    names = dict(DCF_LINES)
    names["da"] = {"asis": "감가상각비 (회사 추정 그대로)", "split": "감가상각비 — 기존 자산분"}.get(mode, "감가상각비")
    names["nwc"] = "순운전자본 변동 (현금흐름 부호 — 음수 = 돈이 나감)"
    names["ebit"] = "영업이익 (넣으면 위 세 줄 대신 이 줄을 씀)"
    names["tax"] = "법인세 (비우면 아래 세율로 계산)"
    for k in DCF_INV:
        names[k] += " (나가는 돈을 양수로)"
    for k, _ in DCF_LINES:
        put(IN[k], 2, names[k], s_lab)
        for j in range(n):
            put(IN[k], c0 + j, I["rows"][k][j], s_in)
        put(IN[k], cT, I["life"].get(k) if k in DCF_INV else None, s_in_life if k in DCF_INV else s_lab)
    put(DCF_RATE, 2, "세율 (법인세 줄을 비웠을 때 영업이익에 곱함)", s_lab)
    put(DCF_RATE, 3, I["rate"], s_in_p)

    put(DCF_SCH0 - 2, 2, "신규 투자분 감가상각비 — 투자액 ÷ 내용연수 (취득한 해는 반년치, 그 뒤 해마다 1년치)", s_b)
    put(DCF_SCH0 - 1, 2, "투자 줄", s_head)
    for j, x in enumerate(yc):
        put(DCF_SCH0 - 1, c0 + j, I["years"][j] if I["years"][j] is not None else "", s_fy, f'IF(ISNUMBER({x}6),{x}6,"")')
    for i, k in enumerate(DCF_INV):
        rr, L = DCF_SCH0 + i, f"${T}{IN[k]}"
        put(rr, 2, dict(DCF_LINES)[k], s_lab)
        for j in range(n):
            terms = "+".join(f"{yc[q]}{IN[k]}*MAX(0,MIN({j - q + 1},{L}+0.5)-{max(j - q, 0.5):g})" for q in range(j + 1))
            put(rr, c0 + j, V["new_" + k][j], s_num, f"IF(N({L})>0,({terms})/{L},0)")
    put(DCF_SCH0 + 3, 2, "합계", s_labb)
    for j, x in enumerate(yc):
        put(DCF_SCH0 + 3, c0 + j, V["new"][j], s_numb, f"SUM({x}{DCF_SCH0}:{x}{DCF_SCH0 + 2})")
    put(DCF_SCH0 + 4, 2, "내용연수 칸(입력값 묶음의 오른쪽 끝)에 값이 있는 투자 줄만 계산합니다. 이 합계를 영업이익에서 빼고(비용) 감가상각비에 더합니다 — "
        "회사 감가상각비에 신규 투자분이 이미 들어 있으면 내용연수 칸을 비워 둡니다.", s_note)
    if say:
        put(DCF_SCH0 + 6, 2, "확인할 것", s_b)
        for i, t in enumerate(say[:12]):
            put(DCF_SCH0 + 7 + i, 2, "· " + t, s_note)
    return S


_NUMFMT = {164: "#,##0,,", 165: "0.000", 166: "0.0%", 167: "0.00%", 168: "0.000%", 169: "yyyy\\-mm\\-dd", 170: "0.000000",
           171: '#,##0;\\-#,##0;"-"', 172: "0.0000", 173: "0.00", 174: '"FY"0'}
F_GEN, F_INT, F_MIL, F_B3, F_P1, F_P2, F_P3, F_DATE, F_B6 = 0, 3, 164, 165, 166, 167, 168, 169, 170
F_ACC, F_D4, F_D2, F_FY = 171, 172, 173, 174
_FONTS = ['<sz val="10"/>', '<b/><sz val="10"/>', '<b/><sz val="13"/>', '<sz val="10"/><color rgb="FF0000FF"/>', '<sz val="9"/><color rgb="FF6B6B63"/>',
          '<b/><sz val="10"/><color rgb="FFFFFFFF"/>', '<sz val="10"/><color rgb="FF008000"/>']
T_N, T_B, T_T, T_IN, T_NOTE, T_W, T_G = range(7)
_FILLS = [None, None, "FFEDEDE8", "FFFFF2CC", "FF222320", "FFEEF7C4"]
L_NONE, L_HEAD, L_PICK, L_DARK, L_KEY = 0, 2, 3, 4, 5


class _Book:
    def __init__(self):
        self.xf, self.sheets = [(0, T_N, 0, 0, None, False)], []

    def st(self, fmt=F_GEN, font=T_N, fill=L_NONE, border=0, h=None, wrap=False):
        key = (fmt, font, fill, border, h, wrap)
        if key not in self.xf:
            self.xf.append(key)
        return self.xf.index(key)

    def sheet(self, name):
        s = _Ws(name)
        self.sheets.append(s)
        return s

    def styles(self):
        font = '<name val="맑은 고딕"/><family val="3"/><charset val="129"/>'

        def xf(fmt, fo, fi, bo, h, wrap):
            al = ' vertical="center"' + (f' horizontal="{h}"' if h else "") + (' wrapText="1"' if wrap else "")
            return (f'<xf numFmtId="{fmt}" fontId="{fo}" fillId="{fi}" borderId="{bo}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" '
                    f'applyBorder="1" applyAlignment="1"><alignment{al}/></xf>')
        thin = "".join(f'<{k} style="thin"><color rgb="FFBFBFB8"/></{k}>' for k in ("left", "right", "top", "bottom"))
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<numFmts count="{len(_NUMFMT)}">' + "".join(f'<numFmt numFmtId="{k}" formatCode="{_esc(v)}"/>' for k, v in _NUMFMT.items()) + "</numFmts>"
                f'<fonts count="{len(_FONTS)}">' + "".join(f"<font>{f}{font}</font>" for f in _FONTS) + "</fonts>"
                f'<fills count="{len(_FILLS)}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
                + "".join(f'<fill><patternFill patternType="solid"><fgColor rgb="{c}"/><bgColor indexed="64"/></patternFill></fill>' for c in _FILLS[2:])
                + f'</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>{thin}<diagonal/></border></borders>'
                '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                f'<cellXfs count="{len(self.xf)}">' + "".join(xf(*x) for x in self.xf) + "</cellXfs>"
                '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')

    def bytes(self):
        n = len(self.sheets)
        ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
              '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
              '<Default Extension="xml" ContentType="application/xml"/>'
              '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
              '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
              + "".join(f'<Override PartName="/xl/worksheets/sheet{k + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                        for k in range(n)) + "</Types>")
        ns = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        rels = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships {ns}>'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
              + "".join(f'<sheet name="{_esc(s.name)}" sheetId="{k + 1}" r:id="rId{k + 1}"/>' for k, s in enumerate(self.sheets))
              + '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
        wrels = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships {ns}>'
                 + "".join(f'<Relationship Id="rId{k + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{k + 1}.xml"/>'
                           for k in range(n))
                 + f'<Relationship Id="rId{n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            z.writestr("[Content_Types].xml", ct)
            z.writestr("_rels/.rels", rels)
            z.writestr("xl/workbook.xml", wb)
            z.writestr("xl/_rels/workbook.xml.rels", wrels)
            z.writestr("xl/styles.xml", self.styles())
            for k, s in enumerate(self.sheets):
                z.writestr(f"xl/worksheets/sheet{k + 1}.xml", s.xml(k == 0))
        return buf.getvalue()


def _esc(s):
    s = re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(s))[:32767]
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def col(c):
    """1부터 센 열 번호 → 열 이름 (1 → A, 27 → AA)."""
    s = ""
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def ref(r, c, sheet=None, fix=False):
    a = f"${col(c)}${r}" if fix else f"{col(c)}{r}"
    return f"{sheet}!{a}" if sheet else a


class _Ws:
    """칸 = {(행, 열): (값, 수식, 모양)} — 수식 칸은 계산해 둔 값을 같이 적는다(다른 프로그램이 값을 읽을 수 있게)."""

    def __init__(self, name):
        self.name, self.cells, self.widths, self.heights = name, {}, {}, {}

    def set(self, r, c, v, s=0, f=None):
        self.cells[(r, c)] = (v, f, s)

    def xml(self, first):
        sel = ' tabSelected="1"' if first else ""
        out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               f'<sheetViews><sheetView workbookViewId="0" showGridLines="0"{sel}/></sheetViews><sheetFormatPr defaultRowHeight="16.5"/>']
        if self.widths:
            out.append("<cols>" + "".join(f'<col min="{c}" max="{c}" width="{w}" customWidth="1"/>' for c, w in sorted(self.widths.items())) + "</cols>")
        out.append("<sheetData>")
        rows = {}
        for (r, c), v in self.cells.items():
            rows.setdefault(r, []).append((c, v))
        for r in sorted(rows):
            ht = f' ht="{self.heights[r]}" customHeight="1"' if r in self.heights else ""
            out.append(f'<row r="{r}"{ht}>')
            for c, (v, f, s) in sorted(rows[r], key=lambda t: t[0]):
                a = f"{col(c)}{r}"
                if isinstance(v, dt.date):
                    v = (v - dt.date(1899, 12, 30)).days
                if isinstance(v, bool):
                    v = int(v)
                fx = f"<f>{_esc(f)}</f>" if f else ""
                if isinstance(v, (int, float)) and math.isfinite(v):
                    out.append(f'<c r="{a}" s="{s}">{fx}<v>{v!r}</v></c>')
                elif v is None or v == "" or isinstance(v, float):
                    out.append(f'<c r="{a}" s="{s}">{fx}</c>')
                elif f:
                    out.append(f'<c r="{a}" s="{s}" t="str">{fx}<v>{_esc(v)}</v></c>')
                else:
                    out.append(f'<c r="{a}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{_esc(v)}</t></is></c>')
            out.append("</row>")
        out.append('</sheetData><pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
                   '<pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>')
        return "".join(out)


def xlsx(st):
    """화면 상태 → (엑셀 bytes, 파일 이름). 빠진 칸이 있으면 만들지 않고 어느 칸인지 알린다."""
    R = calc(st)
    if R["need"] or not R["steps"]:
        raise ValueError("엑셀을 만들지 못했습니다 — 아직 채우지 않은 칸: " + " / ".join(R["need"][:6]))
    d = _date(st.get("date"))
    target = str(st.get("target") or "").strip()[:40]
    notes = {k: str((st.get("notes") or {}).get(k) or "").strip()[:200] for k in ("rf", "mrp", "srp", "csr", "kd", "tax")}
    peers = [p for p in R["peers"] if "error" not in p]
    data = {p["q"]: _PEERS[(p["q"], d)] for p in peers}
    n, S, O = len(peers), R["steps"], R["opts"]
    B = _Book()
    X = B.st
    s_t, s_b, s_note = X(font=T_T), X(font=T_B), X(font=T_NOTE)
    s_head = X(font=T_B, fill=L_HEAD, border=1, h="center", wrap=True)
    s_txt, s_txtc = X(border=1), X(border=1, h="center")
    s_int, s_mil, s_b3, s_b6 = X(F_INT, border=1), X(F_MIL, border=1), X(F_B3, border=1), X(F_B6, border=1)
    s_p1, s_p2, s_date = X(F_P1, border=1), X(F_P2, border=1), X(F_DATE, border=1, h="center")
    s_in_int, s_in_p1, s_in_p2, s_in_p3, s_in_b6 = X(F_INT, T_IN, border=1), X(F_P1, T_IN, border=1), X(F_P2, T_IN, border=1), X(F_P3, T_IN, border=1), X(F_B6, T_IN, border=1)
    s_amt, s_pick, s_nm, s_nmpick = X(F_INT), X(F_INT, fill=L_PICK), X(), X(fill=L_PICK)
    s_key_l, s_key = X(font=T_B, fill=L_KEY, border=1), X(F_P2, T_B, L_KEY, 1)
    s_lab, s_sec = X(border=1), X(font=T_W, fill=L_DARK)

    P = B.sheet("Proxy")
    P.widths = {1: 3}
    P.set(1, 2, f"[{target}]" if target else "", s_b)
    P.set(2, 2, "Peer Group", s_t)
    P.set(3, 2, f"평가기준일 {d.isoformat()} · 파란 글자 = 직접 넣은 값 · 노란 칸 = 이자부부채로 더한 계정", s_note)
    P.set(5, 2, "1. Peer Group 선정", s_b)
    for j, h in enumerate(("Company", "Code", "재무제표")):
        P.set(7, 2 + j, h, s_head)
    row_name = {}
    for i, p in enumerate(peers):
        r = 8 + i
        row_name[p["q"]] = r
        P.set(r, 2, p["name"], s_txt)
        P.set(r, 3, p["code"], s_txtc)
        P.set(r, 4, f"{p['fs']['div']} · {p['fs']['report']} (결산일 {p['fs']['stlm']})", s_txt)
    r0 = 8 + n + 2
    P.set(r0, 2, "2. Peer Group F/S", s_b)
    P.set(r0 + 1, 2, "DART 정기보고서 재무제표(전체 계정) — 줄 순서는 DART 재무제표 조회가 주는 순서입니다", s_note)
    debt_ref, pre_ref, tx_ref = {}, {}, {}
    last = r0 + 3
    for i, p in enumerate(peers):
        D = data[p["q"]]
        c0 = 2 + 5 * i
        for k, w in enumerate((30, 18, 18, 18, 14)):
            P.widths[c0 + k] = w
        r = r0 + 3
        P.set(r, c0, i + 1, s_b)
        P.set(r + 1, c0, p["name"], s_b, f=ref(row_name[p["q"]], 2, fix=True))
        P.set(r + 2, c0 + 1, f"{D['fs']['div']} 재무상태표", s_b)
        P.set(r + 3, c0 + 3, "(단위 : 원)", s_note)
        for k, nm in enumerate(D["fs"]["names"]):
            P.set(r + 4, c0 + 1 + k, nm, s_head)
        P.set(r + 4, c0, "계정", s_head)
        r += 5
        picked = set(p["pick"])
        cells = []
        for x in D["bs"]:
            on = x["i"] in picked
            P.set(r, c0, ("" if x["head"] else "  ") + x["nm"], s_nmpick if on else (s_b if x["head"] else s_nm))
            for k in range(3):
                P.set(r, c0 + 1 + k, x["a"][k], s_pick if (on and k == 0) else s_amt)
            if on:
                cells.append(ref(r, c0 + 1, "Proxy"))
            r += 1
        debt_ref[p["q"]] = cells
        r += 1
        P.set(r, c0 + 1, f"{D['fs']['div']} {D['fs']['pl_name']}", s_b)
        r += 1
        for k, nm in enumerate(D["fs"]["names"]):
            P.set(r, c0 + 1 + k, nm, s_head)
        P.set(r, c0, "계정", s_head)
        r += 1
        for k2, x in enumerate(D["pl"]):
            P.set(r, c0, x["nm"], s_nm)
            for k in range(3):
                P.set(r, c0 + 1 + k, x["a"][k], s_amt)
            if k2 == D["pre"]:
                pre_ref[p["q"]] = ref(r, c0 + 1)
            if k2 == D["tx"]:
                tx_ref[p["q"]] = ref(r, c0 + 1)
            r += 1
        last = max(last, r)
    r = last + 2
    P.set(r, 2, "3. Peer Group 주가 및 시가총액", s_b)
    P.set(r + 1, 2, "종가: 네이버 금융 일별 시세(평가기준일 또는 그 앞 거래일) · 주식수: DART 정기보고서 '주식의 총수' 보통주 · 시가총액 = 종가 × 유통주식수", s_note)
    for j, h in enumerate(("Company", "일자", "종가", "발행주식수", "자기주식수", "유통주식수", "시가총액")):
        P.set(r + 3, 2 + j, h, s_head)
    mcap_ref = {}
    for i, p in enumerate(peers):
        D, rr = data[p["q"]], r + 4 + i
        sh = D["shares"]
        P.set(rr, 2, p["name"], s_txt, f=ref(row_name[p["q"]], 2, fix=True))
        P.set(rr, 3, "직접 넣음" if p["edit"].get("price") else dt.date.fromisoformat(D["price"]["date"]), s_txtc if p["edit"].get("price") else s_date)
        P.set(rr, 4, p["price"], s_in_int if p["edit"].get("price") else s_int)
        P.set(rr, 5, sh["issued"], s_int)
        P.set(rr, 6, sh["treasury"], s_int)
        if p["edit"].get("out") or sh["treasury"] is None or sh["out"] != sh["issued"] - sh["treasury"]:
            P.set(rr, 7, p["out"], s_in_int if p["edit"].get("out") else s_int)
        else:
            P.set(rr, 7, p["out"], s_int, f=f"{ref(rr, 5)}-{ref(rr, 6)}")
        P.set(rr, 8, p["mcap"], s_int, f=f"{ref(rr, 4)}*{ref(rr, 7)}")
        mcap_ref[p["q"]] = ref(rr, 8, "Proxy")
    r += 4 + n + 2
    P.set(r, 2, "4. Peer Group Tax Rate", s_b)
    P.set(r + 1, 2, TAX_SRC, s_note)
    for j, h in enumerate(("과세표준", "상한(원)", "세율")):
        P.set(r + 3, 2 + j, h, s_head)
    tb = r + 4
    lab = ("2억 이하", "2억 초과 200억 이하", "200억 초과 3,000억 이하", "3,000억 초과")
    for k, (top, rate) in enumerate(TAX_TABLE):
        P.set(tb + k, 2, lab[k], s_txt)
        P.set(tb + k, 3, top, s_int)
        P.set(tb + k, 4, rate, s_p1)
    r = tb + len(TAX_TABLE) + 1
    for j, h in enumerate(("Company", "법인세비용차감전순이익", "법정세율\n(지방세 미포함)", "법정세율\n(지방세 포함)", "유효세율\n(법인세비용 ÷ 세전이익)")):
        P.set(r, 2 + j, h, s_head)
    P.heights[r] = 33
    tax_ref = {}
    for i, p in enumerate(peers):
        D, rr = data[p["q"]], r + 1 + i
        P.set(rr, 2, p["name"], s_txt, f=ref(row_name[p["q"]], 2, fix=True))
        pre = pre_ref.get(p["q"])
        P.set(rr, 3, D["pretax"], s_int, f=pre)
        if p["edit"].get("tax") or D["tax"]["rate"] is None or not pre:
            P.set(rr, 4, "직접 넣음", s_txtc)
            P.set(rr, 5, p["tax"], s_in_p1)
        else:
            lim = [ref(tb + k, 3, fix=True) for k in range(3)]
            rt = [ref(tb + k, 4, fix=True) for k in range(4)]
            a = ref(rr, 3)
            P.set(rr, 4, p["tax"] / LOCAL, s_p1, f=f"IF({a}<={lim[0]},{rt[0]},IF({a}<={lim[1]},{rt[1]},IF({a}<={lim[2]},{rt[2]},{rt[3]})))")
            P.set(rr, 5, p["tax"], s_p1, f=f"{ref(rr, 4)}*{LOCAL:g}")
        tx = tx_ref.get(p["q"])
        if tx and pre and D["pretax"]:
            P.set(rr, 6, D["pl"][D["tx"]]["a"][0] / D["pretax"] if D["pl"][D["tx"]]["a"][0] is not None else None, s_p1, f=f"{tx}/{pre}")
        tax_ref[p["q"]] = ref(rr, 5, "Proxy")
    r += 1 + n + 2
    P.set(r, 2, "5. Peer Group 베타", s_b)
    P.set(r + 1, 2, ("한국공인회계사회 베타 조회 값을 붙여 넣은 것" if O["beta_src"] == "한공회" else
                     f"대시보드 계산 — 네이버 종가 · 코스피 지수 · 주간 단순수익률(주 마지막 거래일) · 2년 {N2}주 · 5년 {N5}주 · 조정베타 = 실질베타 × 2/3 + 1/3"), s_note)
    for j, h in enumerate(("Company", "Code", "기준일자", "주기", "2년베타\n실질베타", "2년베타\n조정베타", "2년베타\n포인트수", "5년베타\n실질베타", "5년베타\n조정베타", "5년베타\n포인트수", "출처")):
        P.set(r + 3, 2 + j, h, s_head)
    P.heights[r + 3] = 33
    b_ref = {}
    for i, p in enumerate(peers):
        rr = r + 4 + i
        inp = O["beta_src"] == "한공회"
        P.set(rr, 2, p["name"], s_txt, f=ref(row_name[p["q"]], 2, fix=True))
        P.set(rr, 3, p["code"], s_txtc)
        P.set(rr, 4, p["beta_end"], s_txtc)
        P.set(rr, 5, "Weekly", s_txtc)
        sb = s_in_b6 if inp else s_b6
        P.set(rr, 6, p["raw2"], sb)
        P.set(rr, 8, p["n2"], s_int)
        P.set(rr, 9, p["raw5"], sb)
        P.set(rr, 11, p["n5"], s_int)
        for cc, raw, adj in ((7, p["raw2"], p["b2"]), (10, p["raw5"], p["b5"])):
            if inp or raw is None or adj is None:
                P.set(rr, cc, adj, sb)
            else:
                P.set(rr, cc, adj, s_b6, f=f"{ref(rr, cc - 1)}*2/3+1/3")
        P.set(rr, 12, "한공회 베타 조회" if inp else "대시보드 계산", s_txtc)
        b_ref[p["q"]] = (ref(rr, 7, "Proxy"), ref(rr, 10, "Proxy"))

    W = B.sheet("WACC")
    W.widths = {1: 3, 2: 26, 3: 12, 4: 13, 5: 13, 6: 11, 7: 11, 8: 10, 9: 11, 10: 11, 11: 11, 12: 11}
    W.set(1, 2, f"[{target}]" if target else "", s_b)
    W.set(2, 2, "가중평균자본비용(WACC)", s_t)
    W.set(4, 2, "평가기준일", s_lab)
    W.set(4, 4, d, s_date)
    W.set(6, 12, "단위: 백만원", s_note)
    for j, h in enumerate(("유사기업", "", "이자부부채", "시장가치", "부채/\n시장가치", "부채/\n총자본", "법인세율", "2년주간\n차입\n조정베타", "2년주간\n비차입\n조정베타",
                           "5년주간\n차입\n조정베타", "5년주간\n비차입\n조정베타")):
        W.set(7, 2 + j, h, s_head)
    W.heights[7] = 48
    a, z = 8, 8 + n - 1
    for i, p in enumerate(peers):
        rr = a + i
        W.set(rr, 2, p["name"], s_txt, f=ref(row_name[p["q"]], 2, "Proxy", fix=False))
        W.set(rr, 3, None, s_txt)
        if debt_ref[p["q"]]:
            W.set(rr, 4, p["debt"], s_mil, f="+".join(debt_ref[p["q"]]))
        else:
            W.set(rr, 4, 0, s_mil)
        W.set(rr, 5, p["mcap"], s_mil, f=mcap_ref[p["q"]])
        W.set(rr, 6, p["de"], s_p1, f=f"D{rr}/E{rr}")
        W.set(rr, 7, p["dv"], s_p1, f=f"D{rr}/(D{rr}+E{rr})")
        W.set(rr, 8, p["tax"], s_p1, f=tax_ref[p["q"]])
        for cc, key, br in ((9, "2", b_ref[p["q"]][0]), (11, "5", b_ref[p["q"]][1])):
            if p["b" + key] is None:
                W.set(rr, cc, None, s_b3)
                W.set(rr, cc + 1, None, s_b3)
            else:
                W.set(rr, cc, p["b" + key], s_b3, f=br)
                W.set(rr, cc + 1, p["u" + key], s_b3, f=f"{col(cc)}{rr}/(1+(F{rr}*(1-H{rr})))")
    rows_stat = {}
    for k, (name, fn) in enumerate((("mean", "AVERAGE"), ("median", "MEDIAN"))):
        rr = z + 1 + k
        rows_stat[name] = rr
        W.set(rr, 2, None, s_txt)
        W.set(rr, 3, STAT[name][0], s_txtc)
        W.set(rr, 4, None, s_txt)
        W.set(rr, 5, None, s_txt)
        for cc, key, sty in ((6, "de", s_p1), (7, "dv", s_p1), (8, "tax", s_p1), (9, "b2", s_b3), (10, "u2", s_b3), (11, "b5", s_b3), (12, "u5", s_b3)):
            v = R["agg"][name][key]
            W.set(rr, cc, v, sty, f=f"{fn}({col(cc)}{a}:{col(cc)}{z})" if v is not None else None)
    r = z + 4
    ucol = "L" if O["period"] == "5" else "J"

    def line(rr, label, v, sty, f=None, note="", key=False):
        W.set(rr, 2, label, s_key_l if key else s_lab)
        W.set(rr, 3, None, s_key_l if key else s_lab)
        W.set(rr, 4, v, s_key if key else sty, f=f)
        if note:
            W.set(rr, 5, "▶ " + note, s_note)
    W.set(r, 2, "1. 자본비용 (Ke)", s_sec)
    W.set(r, 3, None, s_sec)
    W.set(r, 4, None, s_sec)
    rf, mrp, bu, de, tx, bl, srp, ke = r + 1, r + 2, r + 3, r + 4, r + 5, r + 6, r + 7, r + 9
    csr = r + 8
    line(rf, "무위험 수익률 (Rf)", S["rf"], s_in_p3, note=notes["rf"])
    line(mrp, "시장 위험 프리미엄 (MRP)", S["mrp"], s_in_p2, note=notes["mrp"])
    line(bu, f"유사기업 비차입베타 {R['labels']['beta_stat']}", S["bu"], s_b3, f=f"{ucol}{rows_stat[O['beta_stat']]}",
         note=f"{R['labels']['period']} 비차입 조정베타 {R['labels']['beta_stat']}")
    line(de, "목표 부채/시장가치 비율", S["de"], s_p1, f=f"F{rows_stat[O['de_stat']]}", note=f"유사기업 부채/시장가치 {R['labels']['de_stat']}")
    line(tx, "법인세율", S["tax"], s_in_p1, note=notes["tax"])
    line(bl, "차입조정베타", S["bl"], s_b3, f=f"D{bu}*(1+(1-D{tx})*D{de})", note="비차입베타 × (1 + (1 − 법인세율) × 목표 부채/시장가치)")
    line(srp, "기업규모에 따른 프리미엄 (SRP)", S["srp"], s_in_p2, note=notes["srp"])
    line(csr, "회사특수위험", S["csr"], s_in_p2, note=notes["csr"] or ("넣지 않음" if not S["csr"] else ""))
    line(ke, "자본비용 (Ke)", S["ke"], s_p2, f=f"D{rf}+D{mrp}*D{bl}+D{srp}+D{csr}", note="Rf + MRP × 차입조정베타 + SRP + 회사특수위험")
    r = ke + 2
    W.set(r, 2, "2. 부채비용 (Kd)", s_sec)
    W.set(r, 3, None, s_sec)
    W.set(r, 4, None, s_sec)
    kd, kt, kda, we, wd, wacc = r + 1, r + 2, r + 3, r + 4, r + 5, r + 6
    line(kd, "세전 부채비용", S["kd"], s_in_p2, note=notes["kd"])
    line(kt, "세율", S["tax"], s_p1, f=f"D{tx}")
    line(kda, "세후 부채비용", S["kd_after"], s_p2, f=f"D{kd}*(1-D{kt})")
    line(we, "자본비용 비중", S["we"], s_p1, f=f"1-D{wd}")
    line(wd, "부채비용 비중", S["wd"], s_p1, f=f"D{de}/(1+D{de})", note="목표 부채/시장가치 ÷ (1 + 목표 부채/시장가치)")
    line(wacc, "가중평균자본비용 (WACC)", S["wacc"], s_p2, f=f"D{ke}*D{we}+D{kda}*D{wd}", key=True)
    r = wacc + 2
    W.set(r, 2, "파란 글자 = 직접 넣은 값. 유사기업 표의 칸은 Proxy 시트의 칸을 가리킵니다.", s_note)
    if R["say"]:
        W.set(r + 1, 2, "확인할 것", s_b)
        for k, t in enumerate(R["say"][:20]):
            W.set(r + 2 + k, 2, "· " + t, s_note)
    dc = R.get("dcf")
    if dc and not dc["need"]:
        I, _, _, M = _dcf_read(st.get("dcf"))
        why, said = "", dc["say"]
    else:
        I, M, said = _dcf_blank(), None, []
        why = ("DCF 입력값에 빠진 칸이 있어 양식만 실었습니다 — " + " / ".join(dc["need"][:4]) if dc
               else "DCF 입력값을 넣지 않아 양식만 실었습니다 — 아래 '입력값' 묶음에 넣으면 계산됩니다.")
    Dc = _dcf_sheet(B, target, I, M, _dcf_vals(I, S["wacc"]), f"WACC!$D${wacc}", said, why)
    B.sheets = [Dc, W, P]
    name = f"{target + '_' if target else ''}{'DCF_' if M else ''}WACC_{d.strftime('%y%m%d')}.xlsx"
    return B.bytes(), re.sub(r'[\\/:*?"<>|]', "_", name)


def criteria():
    return dict(
        checked=CHECKED,
        checks=[
            dict(name="재무제표", how="DART 정기보고서 재무제표(연결, 없으면 별도) — 평가기준일 이전에 결산일이 온 가장 최근 보고서(사업 · 3분기 · 반기 · 1분기)",
                 diff="그 보고서가 아직 없으면 한 단계 앞 보고서를 쓰고 그렇게 썼다고 알림"),
            dict(name="이자부부채", how="재무상태표 부채 묶음에서 이름에 차입금 · 사채 · 리스부채 · 유동성장기부채가 든 계정의 당기 금액 합계. 계정마다 넣고 뺄 수 있음",
                 diff="전환우선주부채 · 파생상품부채 · 기타금융부채처럼 이름만으로 정하지 못하는 계정은 더하지 않고 '확인 필요'로 알림. 소계와 세부 계정이 함께 있으면 한쪽만 고를 것"),
            dict(name="시가총액", how="종가(네이버 일별 시세, 평가기준일 또는 그 앞 거래일) × 유통주식수(DART '주식의 총수' 보통주 발행주식수 − 자기주식수)",
                 diff="주식수는 보고서 결산일 것이라 평가기준일의 거래소 상장주식수와 다를 수 있음 — 다르면 유통주식수 칸에 직접 넣음. "
                      "평가기준일 뒤에 액면분할 · 무상증자가 있었던 종목은 소급 조정된 종가가 나오므로 그날 종가를 직접 넣을 것"),
            dict(name="유사기업 세율", how="사업보고서의 법인세비용차감전순이익이 든 과세표준 구간의 법인세율(9 · 19 · 21 · 24%) × 1.1(지방소득세)",
                 diff="분기 · 반기보고서를 쓴 회사, 사업연도 개시일이 2023.1.1.~2025.12.31. 밖인 회사, 세전이익을 찾지 못한 회사는 넣지 않고 세율 칸을 비워 알림"),
            dict(name="베타", how=f"주 마지막 거래일 종가의 단순수익률로 코스피 지수에 대해 계산 — 2년 {N2}주 · 5년 {N5}주(평가기준일 이전 마지막 금요일까지). "
                                 "조정베타 = 실질베타 × 2/3 + 1/3. 한국공인회계사회 베타 조회 표를 붙여 넣으면 그 값을 씀",
                 diff="수익률 개수가 모자라면(상장한 지 얼마 안 된 종목 · 거래정지) 값을 내지 않음. 2년 베타는 한공회 값과 소수 여섯째 자리까지 같았고, "
                      "5년 베타는 소수 둘째~셋째 자리에서 달랐음(시험 4종목, 까닭은 확인하지 못함) — 보고용은 한공회 값을 붙여 넣을 것"),
            dict(name="WACC", how="비차입베타 = 조정베타 ÷ (1 + 부채/시가총액 × (1 − 세율)) → 유사기업 평균(또는 중앙값) → 차입베타 = 비차입베타 × (1 + (1 − 대상회사 세율) × 목표 부채/시가총액) "
                                 "→ 자기자본비용 = Rf + MRP × 차입베타 + SRP + 회사특수위험 → WACC = Ke × 자기자본 비중 + Kd × (1 − 세율) × 부채 비중",
                 diff="무위험이자율 · 시장위험프리미엄 · 규모프리미엄 · 세전 부채비용 · 대상회사 세율은 넣은 값만 씀 — 비어 있으면 계산하지 않고 어느 칸인지 알림"),
        ],
        dcf=dict(
            how=["잉여현금흐름 = 세후영업이익 + 감가상각비 + 순운전자본 변동(현금흐름 부호) − 투자액",
                 "투자액: 추정기간은 넣은 투자계획(유형 · 무형 · 그 밖의 투자 줄의 합), 영구기간만 투자액 = 감가상각비",
                 "감가상각비 줄은 둘 중 하나를 고름 — '회사 추정 그대로'(신규 투자분 상각이 이미 들어 있을 때) 또는 '기존 자산분만'(신규 투자분은 투자액 ÷ 내용연수로 다시 계산 · "
                 "취득한 해는 반년치 · 그만큼 영업이익에서도 뺌)",
                 "영구가치 = 마지막 해 값 × (1 + 영구성장률)로 만든 영구기간 FCF × 마지막 해 현가계수 ÷ (WACC − 영구성장률). 할인기간은 기말 기준 1, 2, 3 …(엑셀의 첫 칸을 고치면 바뀜)",
                 "주식가치 = 영업가치 + 비영업자산 − 이자부부채, 주당 가치 = 주식가치 × 금액 단위 ÷ 총 주식 수. 견줄 값으로 '추정기간에도 투자액 = 감가상각비'일 때의 주당 가치를 나란히 보여 줌"],
            stop=["투자액 줄이 비어 있으면 감가상각비로 대신 채우지 않고 멈춤", "금액 단위 · 순운전자본 줄의 부호 · 감가상각비 줄의 뜻은 고르지 않으면 계산하지 않음",
                  "줄 가운데 빈 해가 있으면 어느 해인지 알리고 멈춤 (0으로 채우지 않음)", "영업이익 줄이 매출액 − 매출원가 − 판매관리비와 다르면 멈춤",
                  "DCF 입력값에 빠진 칸이 있어도 WACC는 그대로 계산하고, 엑셀의 DCF 시트는 양식만 실음"]),
        read=["숫자 칸(종가 · 유통주식수 · 세율)에 값을 넣으면 받은 값 대신 그 값을 쓰고, 엑셀에는 파란 글자로 적습니다. 지우면 받은 값으로 돌아갑니다.",
              "엑셀의 WACC 시트 칸은 Proxy 시트의 칸을 가리키는 수식입니다 — Proxy 시트의 노란 칸이 이자부부채로 더한 계정입니다.",
              "엑셀은 DCF · WACC · Proxy 세 시트입니다. DCF 입력값을 넣지 않으면 DCF 시트는 수식이 든 양식만 실리고, 넣으면 세 시트가 다 채워집니다.",
              "한공회 베타는 조회 화면의 표를 줄째로(조회일자부터 5년베타 포인트수까지) 복사해 붙여 넣습니다. 한 곳이라도 붙여 넣으면 모든 유사기업에 그 표의 값을 씁니다."],
        skip=["비상장 유사기업 · 해외 상장사 (DART · 국내 시세가 없음)", "무위험이자율 · 신용등급별 회사채 수익률 조회 (직접 넣음)",
              "비지배지분 · 우선주를 시가총액에 더하기", "대상회사 추정 재무제표 만들기 (매출 · 비용 추정은 받은 값을 넣음)", "전환 · 희석 주식수 계산 (총 주식 수는 넣은 값)",
              "영구기간의 운전자본 변동 · 기중 현금흐름 가정(할인기간 0.5, 1.5 …)"],
        src=TAX_SRC,
    )


def route(method, path, q, body):
    if path == "/api/wacc/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/wacc/calc":
        return 200, calc(st), JSON, None
    if path == "/api/wacc/xlsx":
        data, name = xlsx(st)
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
