"""가치 비교 — 비교회사의 시장 배수로 대상 회사의 지분가치 범위를 내고, 직접 넣은 가치 범위(DCF 등)와 한 그림에 놓는다 (탭 ㉖).

비교회사마다: 기준일 종가 × 보통주 발행주식 수 = 시가총액. 순이익·자본·매출·영업이익은 DART 주요계정(연결, 없으면 별도)에서,
순차입금은 같은 보고서 원문의 재무상태표에서 읽는다 (차입금·사채 줄의 합 − 현금성 자산·단기금융상품). EBITDA는 DART 주요계정에 없으므로 직접 넣은 회사만 쓴다.
실적은 기준일까지 나온 보고서만 쓴다: '최근 12개월' = 사업연도 + 올해 누적 − 작년 같은 기간 누적, '사업연도' = 가장 최근 사업보고서.

배수마다 비교회사의 사분위 범위(또는 최소~최대)를 대상 회사의 숫자에 곱해 지분가치 범위를 낸다. EV 배수는 순차입금을 뺀다.
적자·자본잠식이라 뜻이 없는 배수, 숫자가 빠진 배수는 비워 두고 까닭을 적는다. 빠진 숫자를 다른 값으로 채우지 않는다.
대상 회사의 배수는 비교회사 통계에 넣지 않는다. 어느 범위를 믿을지·어떤 비교회사를 고를지는 이 화면이 정하지 않는다.
"""
import datetime as dt
import json
import re
import statistics
from urllib.parse import quote

import balance
import compare
import dart
import kfin
import listing
import market
import repay
import screen
import subseq

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX = 14
MULT = [("per", "PER", "cap", "ni", "순이익"), ("pbr", "PBR", "cap", "equity", "자본총계"), ("psr", "PSR", "cap", "rev", "매출액"),
        ("eve", "EV/영업이익", "ev", "op", "영업이익"), ("evs", "EV/매출", "ev", "rev", "매출액"), ("evd", "EV/EBITDA", "ev", "ebitda", "EBITDA")]
NEED = ("rev", "op", "ni", "equity")
TYPED = {"rev": "매출액", "op": "영업이익", "ebitda": "EBITDA", "ni": "당기순이익", "equity": "자본총계", "net": "순차입금", "shares": "주식 수"}
_REPRT = [("11014", 9, "3분기"), ("11012", 6, "반기"), ("11013", 3, "1분기")]
_FINDEBT = re.compile(r"금융부채")


def price(co, at):
    """기준일(그날이 휴장이면 그 앞) 종가. 야후 값은 그 뒤의 분할·병합까지 소급해 조정돼 있다."""
    code = (co.get("stock_code") or "").strip()
    if not code:
        return None, "상장 종목이 아님"
    try:
        res, suffix = market.yahoo_chart(code, co.get("corp_cls") or "K", at, months=2)
        rows = market.chart_rows(res, at)
    except Exception as ex:
        return None, f"주가를 받지 못함 ({type(ex).__name__})"
    now = dt.datetime.now(dart._KST)
    if rows and rows[0][0] == now.date().isoformat() and now.time() < dt.time(15, 40):
        rows = rows[1:]
    if not rows:
        return None, "기준일 앞 두 달 시세가 없음"
    return {"date": rows[0][0], "close": rows[0][1], "url": f"https://finance.yahoo.com/quote/{code}.{suffix}/history",
            "old": (dt.date.fromisoformat(at) - dt.date.fromisoformat(rows[0][0])).days > 7}, None


def stock_rows(corp_code, year, reprt):
    """주식의 총수 → {common, pref, rc} (보통주 줄이 없으면 None)"""
    rows = screen._memo(("mul_shr", corp_code, year, reprt), lambda: dart._json("stockTotqySttus.json", corp_code=corp_code, bsns_year=str(year), reprt_code=reprt).get("list") or [], ttl=3 * 3600)
    com = pref = None
    for r in rows:
        se, v = re.sub(r"\s", "", r.get("se") or ""), dart.num(r.get("istc_totqy"))
        if v and re.match(r"보통주", se):
            com = com or v
        elif v and "우선주" in se:
            pref = (pref or 0) + v
    return {"common": com, "pref": pref, "rc": rows[0].get("rcept_no")} if com else None


def _on(rc, at):
    """접수번호의 날짜가 기준일까지인가."""
    return bool(rc) and rc[:8] <= at.replace("-", "")


def annual(corp_code, at):
    """기준일까지 나온 가장 최근 사업보고서의 주요계정 → (fs, 해) 또는 (None, None)"""
    d = dt.date.fromisoformat(at)
    for back in (0, 1):
        sr = kfin.series(corp_code, calls=1, at=d.replace(year=d.year - back, day=min(d.day, 28)))
        fs = "CFS" if sr["CFS"] else "OFS"
        if sr[fs] and _on(sr[fs][-1]["rc"], at):
            return fs, dict(sr[fs][-1], year=sr["year"])
    return None, None


def interim(corp_code, y, fs, at):
    """사업연도 y 다음 해의 분기·반기보고서 가운데 기준일까지 나온 가장 최근 것 → {end, rc, name, reprt, year, cum, prev, equity} 또는 None"""
    for reprt, months, name in _REPRT:
        end = market.edate(y["end"], months)
        if end.isoformat() >= at:
            continue
        rows = screen._memo(("mul_int", corp_code, y["year"] + 1, reprt),
                            lambda: dart._json("fnlttSinglAcnt.json", corp_code=corp_code, bsns_year=str(y["year"] + 1), reprt_code=reprt).get("list") or [], ttl=3 * 3600)
        mine = [r for r in rows if r.get("fs_div") == fs]
        if not mine or not _on(mine[0].get("rcept_no"), at):
            continue
        out = {"end": kfin._days(next((r.get("thstrm_dt") for r in mine if r.get("sj_div") == "BS"), ""))[1], "rc": mine[0]["rcept_no"], "name": name, "reprt": reprt, "year": y["year"] + 1, "cum": {}, "prev": {}, "raw": {}}
        out["end"] = out["end"].isoformat() if out["end"] else end.isoformat()
        for key, _n, kind, names, _l in kfin.KEYS:
            r = next((r for r in mine if (r.get("sj_div") == "BS") == (kind == "BS") and kfin._sq(r.get("account_nm")) in names), None)
            if not r:
                continue
            pick = lambda a, b: next((v for v in (dart.num(r.get(a)), dart.num(r.get(b))) if v is not None), None)
            out["raw"][key] = r.get("account_nm")
            out["cum"][key] = dart.num(r.get("thstrm_amount")) if kind == "BS" else pick("thstrm_add_amount", "thstrm_amount")
            out["prev"][key] = None if kind == "BS" else pick("frmtrm_add_amount", "frmtrm_amount")
        return out
    return None


def fin(corp_code, at, basis):
    """→ {fs, end, kind, vals, how: {열쇠: 식 글}, ev: {열쇠: 근거}, rc, cur} 또는 None. basis: ltm 최근 12개월 · fy 사업연도"""
    fs, y = annual(corp_code, at)
    if not y:
        return None
    o = {"fs": fs, "end": y["end"], "kind": "사업연도", "vals": {k: y["vals"].get(k) for k in NEED}, "how": {}, "ev": {k: [kfin.ev(y, fs, k)] for k in NEED}, "rc": y["rc"], "cur": y["cur"], "year": y["year"], "reprt": "11011", "note": None}
    if basis != "ltm":
        return o
    q = interim(corp_code, y, fs, at)
    if not q:
        return o
    sec = kfin.SEC[fs]

    def ev(k, *vs):
        lab = [q["raw"][k]] + [x for kk, *_, labels in kfin.KEYS if kk == k for x in labels if x != q["raw"][k]]
        return listing._ev(q["rc"], f"{q['name']}보고서 {kfin.FS[fs]}재무제표 ({q['end'][:7]})", *[listing._mark(lab, *listing._amounts(v), sec=sec) for v in vs if v is not None])
    lost = []
    for k in ("rev", "op", "ni"):
        a, c, p = y["vals"].get(k), q["cum"].get(k), q["prev"].get(k)
        if None in (a, c, p):
            lost.append(TYPED[k])
            o["vals"][k] = None
            continue
        o["vals"][k] = a + c - p
        o["how"][k] = [a, c, p]
        o["ev"][k] = [kfin.ev(y, fs, k), ev(k, c, p)]
    if q["cum"].get("equity") is not None:
        o["vals"]["equity"], o["ev"]["equity"] = q["cum"]["equity"], [ev("equity", q["cum"]["equity"])]
    else:
        lost.append("자본총계")
        o["vals"]["equity"] = None
    o.update(end=q["end"], kind="최근 12개월", rc=q["rc"], year=q["year"], reprt=q["reprt"], fy=y["end"], q=q["name"])
    if lost:
        o["note"] = f"{q['name']}보고서 주요계정에 없는 칸: {', '.join(lost)}"
    return o


def whole(t):
    """재무상태표의 부채 줄을 빠짐없이 읽었는가 — 줄의 합이 부채총계와 맞는지로 본다 (요약재무정보 표나 덜 읽힌 표를 거른다)."""
    rows = [r for r in t["rows"] if r["section"] == "부채" and r["cur"]]
    tot = next((r["cur"] for r in rows if re.match(r"\W*부채(?:총계|합계)", r["norm"])), None)
    leaf = [r for r in rows if not re.fullmatch(r"\W*(?:비?유동부채|부채(?:총계|합계)?)(?:합계|총계)?\W*", r["norm"])]
    leaf = balance._drop_children(t["rows"], leaf)
    return bool(tot and leaf) and abs(sum(r["cur"] for r in leaf) - tot) <= max(3, abs(tot) * 1e-3)


def net_debt(rc, fs):
    """보고서 원문의 재무상태표 → 순차입금 {v, plus, minus, lease, ev} 또는 {why}"""
    want = "연결" if fs == "CFS" else "별도"
    ts = [t for t in balance.balance_tables(rc) if t["k"] and t["scope"] == want]
    if not ts:
        return {"why": f"{want} 재무상태표를 읽지 못함"}
    t = next((t for t in sorted(ts, key=lambda t: -len(t["rows"])) if whole(t)), None)
    if not t:
        return {"why": f"{want} 재무상태표의 부채 줄을 더한 값이 부채총계와 맞지 않음 — 빠진 줄이 있을 수 있어 쓰지 않음"}
    rows, k = t["rows"], t["k"]
    line = lambda r: {"label": r["norm"], "v": r["cur"] * k, "raw": repay._written(r["cur"])}
    deb = [r for r in rows if r["section"] == "부채" and r["cur"] and repay._DEBT.search(r["norm"]) and not repay._DEBT_NOT.search(r["norm"]) and not re.search(r"비지배|합계$|계$", r["norm"])]
    deb = balance._drop_children(rows, deb)
    cash = [r for r in rows if r["section"] == "자산" and r["cur"] and (repay._CASH.search(r["norm"]) or (repay._NEAR.search(r["norm"]) and "장기" not in r["norm"]))]
    cash = balance._drop_children(rows, cash)
    lease = [r for r in rows if r["section"] == "부채" and r["cur"] and "리스" in r["norm"]]
    if not any(repay._CASH.search(r["norm"]) for r in cash):
        return {"why": "재무상태표에서 현금및현금성자산 줄을 찾지 못함"}
    if not deb:
        mix = [r["norm"] for r in rows if r["section"] == "부채" and r["cur"] and _FINDEBT.search(r["norm"]) and not re.search(r"파생|공정가치|리스", r["norm"])]
        if mix:
            return {"why": f"차입금 줄이 따로 없고 '{mix[0]}'에 합쳐 적혀 있음"}
    plus, minus = [line(r) for r in deb], [line(r) for r in cash]
    other = repay._lines(t)["fin"]
    return {"v": sum(x["v"] for x in plus) - sum(x["v"] for x in minus), "plus": plus, "minus": minus, "fin": sum(x["v"] for x in other), "finname": repay._labels(other), "lease": sum(r["cur"] * k for r in balance._drop_children(rows, lease)),
            "ev": listing._ev(rc, f"보고서 원문 — {want} 재무상태표", *[listing._mark(x["label"], x["raw"], sec=kfin.SEC[fs]) for x in plus + minus])}


def shares(corp_code, f, at):
    """기준일에 쓸 보통주 수 → {n, asof, written, pref, ev, more} 또는 {why}. 보고서 뒤의 분할·병합·무상증자는 주식 수를 주가와 같은 단위로 바꾼다."""
    tries = [(f["year"], f["reprt"], f["end"])]
    if f.get("fy"):
        tries = [(f["year"], rp, market.edate(f["fy"], m).isoformat()) for rp, m, _n in _REPRT if m <= dict((a, b) for a, b, _c in _REPRT)[f["reprt"]]] + [(f["year"] - 1, "11011", f["fy"])]
    got, asof = None, f["end"]
    for y, rp, end in tries:
        got, asof = stock_rows(corp_code, y, rp), end
        if got:
            break
    if not got:
        return {"why": "정기보고서의 주식의 총수에서 보통주 수를 받지 못함"}
    today = kfin.today().isoformat()
    items, whole = screen._memo(("mul_items", corp_code, asof, today), lambda: subseq.filings(corp_code, (dt.date.fromisoformat(asof) + dt.timedelta(days=1)).isoformat(), today), ttl=1800)
    div = 1.0
    if any(re.search(r"주식병합결정|주식분할결정|무상증자결정|감자결정", re.sub(r"\s", "", d.get("report_nm") or "")) and dart.own(d.get("report_nm") or "") for d in items):
        div = dart.price_divisor_after(dart.corporate_actions(corp_code, items[::-1]), asof, today)[0]
    more = sum(1 for d in items if d["rcept_dt"] <= at.replace("-", "") and dart.own(d.get("report_nm") or "") and listing._NEW_SHARES.search(re.sub(r"\s", "", d.get("report_nm") or "")))
    return {"n": got["common"] / div, "asof": asof, "written": got["common"], "pref": got["pref"], "more": more, "part": not whole,
            "ev": listing._ev(got["rc"], f"정기보고서 ({asof[:7]}) — 주식의 총수", listing._mark(["발행주식의 총수", "발행주식총수", "유통주식수"], f"{got['common']:,.0f}"))}


def read(corp_code, at, basis):
    """회사 하나 → 화면·계산이 쓰는 숫자 묶음 (30분 기억)."""
    return screen._memo(("mul_one", corp_code, at, basis), lambda: _read(corp_code, at, basis), ttl=1800)


def _read(corp_code, at, basis):
    co = kfin.corp(corp_code)
    o = {"corp": {"corp_code": corp_code, "corp_name": co.get("corp_name"), "stock_code": (co.get("stock_code") or "").strip() or None}, "notes": [], "price": None, "shares": None, "cap": None, "fin": None, "net": None, "netwhy": None}
    p, why = price(co, at)
    f = fin(corp_code, at, basis)
    if p:
        o["price"] = p
        if p["old"]:
            o["notes"].append(f"마지막 종가가 {p['date']} — 거래정지 중일 수 있음")
    else:
        o["notes"].append(why)
    if not f:
        o["notes"].append("기준일까지 나온 사업보고서의 주요계정을 찾지 못함 (은행·증권·보험 같은 금융회사는 DART 주요계정이 비어 있는 일이 있음)")
        return o
    if f["cur"] != "KRW":
        o["notes"].append(f"재무제표 통화가 {f['cur']} — 주가(원)와 나눌 수 없어 배수를 내지 않음")
    o["fin"] = {k: f.get(k) for k in ("fs", "end", "kind", "vals", "how", "ev", "cur", "fy", "q")}
    if f["note"]:
        o["notes"].append(f["note"])
    s = shares(corp_code, f, at)
    if s.get("why"):
        o["notes"].append(s["why"])
    else:
        o["shares"] = s
        if abs(s["n"] - s["written"]) >= 1:
            o["notes"].append(f"보고서의 {s['written']:,.0f}주를 그 뒤 주식 분할·병합 등의 비율로 {s['n']:,.0f}주로 바꿈")
        if s["more"]:
            o["notes"].append(f"{s['asof']} 뒤 증자·전환 청구 공시 {s['more']}건 — 실제 주식 수가 더 많을 수 있음")
        if s["pref"]:
            o["notes"].append(f"우선주 {s['pref']:,.0f}주는 시가총액에 넣지 않음")
        if p and f["cur"] == "KRW":
            o["cap"] = p["close"] * s["n"]
    try:
        n = net_debt(f["rc"], f["fs"])
    except Exception as ex:
        n = {"why": f"보고서 원문을 읽지 못함 ({type(ex).__name__})"}
    if n.get("why"):
        o["netwhy"] = n["why"]
    else:
        o["net"] = n
        if n["fin"]:
            o["notes"].append(f"유동 금융자산 {n['fin'] / 1e8:,.0f}억원({n['finname']})은 순차입금에서 빼지 않음")
    return o


def base(c, typed=None):
    """읽은 숫자 위에 직접 넣은 숫자(원)를 얹는다 → {열쇠: 값}와 직접 넣은 열쇠들."""
    v = dict((c or {}).get("fin") and c["fin"]["cur"] == "KRW" and c["fin"]["vals"] or {})
    v["net"] = c["net"]["v"] if c and c.get("net") and c["fin"]["cur"] == "KRW" else None
    v["shares"] = c["shares"]["n"] if c and c.get("shares") else None
    v["ebitda"] = None
    mine = {k: x for k, x in (typed or {}).items() if k in TYPED and x is not None}
    v.update(mine)
    return v, sorted(mine)


def mults(cap, v):
    """시가총액·숫자 → {배수: {v, why, num, den}}"""
    out = {}
    ev = cap + v["net"] if cap is not None and v.get("net") is not None else None
    for k, _n, top, den, dn in MULT:
        a, b = (cap, v.get(den)) if top == "cap" else (ev, v.get(den))
        why = None
        if cap is None:
            why = "시가총액 없음"
        elif b is None:
            why = "EBITDA를 넣지 않음" if den == "ebitda" else f"{dn} 없음"
        elif a is None:
            why = "순차입금 없음"
        elif b <= 0:
            why = {"ni": "적자", "op": "영업적자", "equity": "자본잠식", "ebitda": "EBITDA가 0 이하"}.get(den, f"{dn}이 0 이하")
        elif a <= 0:
            why = "EV가 0 이하 (순현금이 시가총액보다 많음)"
        out[k] = {"v": None if why else a / b, "why": why, "num": a, "den": b}
    return out


def stat(xs):
    xs = sorted(x for x in xs if x is not None)
    if not xs:
        return {"n": 0, "lo": None, "q1": None, "med": None, "q3": None, "hi": None}
    q1, q3 = compare.quart(xs)
    return {"n": len(xs), "lo": xs[0], "q1": q1, "med": statistics.median(xs), "q3": q3, "hi": xs[-1]}


def values(st, v, band):
    """비교회사 통계 × 대상 회사 숫자 → 지분가치 줄들. band: q 사분위 · m 최소~최대"""
    out = []
    for k, name, top, den, dn in MULT:
        s, b = st[k], v.get(den)
        row = {"k": k, "name": name, "den": dn, "base": b, "n": s["n"], "lo": None, "mid": None, "hi": None, "why": None}
        a, z = (s["q1"], s["q3"]) if band == "q" else (s["lo"], s["hi"])
        row["mult"] = [a, s["med"], z]
        if not s["n"]:
            row["why"] = "배수를 낸 비교회사가 없음"
        elif b is None:
            row["why"] = f"대상 회사의 {dn} 없음"
        elif b <= 0:
            row["why"] = f"대상 회사의 {dn}이 0 이하"
        elif top == "ev" and v.get("net") is None:
            row["why"] = "대상 회사의 순차입금 없음"
        else:
            cut = v["net"] if top == "ev" else 0
            row["lo"], row["mid"], row["hi"] = (x * b - cut for x in (a, s["med"], z))
            if row["hi"] <= 0:
                row.update(lo=None, mid=None, hi=None, why="순차입금이 EV보다 많아 지분가치가 0 이하")
        out.append(row)
    return out


def _num(x, what, pos=False):
    if x in (None, ""):
        return None
    try:
        v = float(str(x).replace(",", ""))
    except ValueError:
        raise ValueError(f"{what}: 숫자가 아닙니다.")
    if v != v or abs(v) > 1e17:
        raise ValueError(f"{what}: 숫자 크기를 확인해 주세요.")
    if pos and v <= 0:
        raise ValueError(f"{what}: 0보다 커야 합니다.")
    return v


def ranges(xs):
    """직접 넣은 가치 범위 [{name, lo, hi}] (원) — 한쪽만 넣으면 멈춘다."""
    out = []
    for x in xs or []:
        name, lo, hi = str(x.get("name") or "").strip()[:40], _num(x.get("lo"), "가치 범위"), _num(x.get("hi"), "가치 범위")
        if not name and lo is None and hi is None:
            continue
        if not name:
            raise ValueError("직접 넣은 가치 범위에 이름을 적어 주세요.")
        if lo is None or hi is None:
            raise ValueError(f"'{name}' 범위의 낮은 값과 높은 값을 모두 넣어 주세요 (값이 하나면 같은 값을 두 칸에).")
        if lo > hi:
            raise ValueError(f"'{name}' 범위의 낮은 값이 높은 값보다 큽니다.")
        out.append({"name": name, "lo": lo, "hi": hi})
    return out


def table(st):
    at, basis = check_at(st)
    codes = list(dict.fromkeys(str(c) for c in st.get("codes") or []))
    me = str(st.get("me") or "")
    codes = [c for c in codes if c != me]
    if any(not re.fullmatch(r"\d{8}", c) for c in codes + ([me] if me else [])):
        raise ValueError("회사 코드 형식 오류")
    if not codes:
        raise ValueError("비교회사를 한 곳 이상 넣어 주세요.")
    if len(codes) > MAX:
        raise ValueError(f"비교회사는 {MAX}곳까지 넣을 수 있습니다.")
    band = "m" if st.get("band") == "m" else "q"
    peers = []
    for cc in codes:
        c = read(cc, at, basis)
        t = {k: _num(x, f"{c['corp']['corp_name']} {TYPED.get(k, k)}") for k, x in ((st.get("peer") or {}).get(cc) or {}).items() if k in ("ebitda", "net")}
        v, mine = base(c, t)
        peers.append(dict(c, use=v, typed=mine, m=mults(c["cap"], v)))
    t = {k: _num(x, f"대상 회사 {TYPED[k]}", pos=k == "shares") for k, x in (st.get("typed") or {}).items() if k in TYPED}
    c = read(me, at, basis) if me else None
    v, mine = base(c, t)
    stats = {k: stat([p["m"][k]["v"] for p in peers]) for k, *_ in MULT}
    rows = values(stats, v, band)
    notes = []
    fs = {p["fin"]["fs"] for p in peers if p["fin"]}
    if len(fs) > 1:
        notes.append("연결과 별도가 섞여 있습니다: 별도 — " + ", ".join(p["corp"]["corp_name"] for p in peers if p["fin"] and p["fin"]["fs"] == "OFS"))
    ends = {p["fin"]["end"] for p in peers + ([c] if c else []) if p["fin"]}
    if len(ends) > 1:
        notes.append(f"실적 기준일이 다릅니다: {' · '.join(sorted(ends))}")
    if band == "q" and len(peers) < 4:
        notes.append("비교회사가 네 곳보다 적어 사분위 범위의 뜻이 약합니다 — 회사별 배수를 직접 보세요.")
    return {"at": at, "basis": basis, "band": band, "peers": peers, "me": c, "use": v, "typed": mine, "stat": stats, "rows": rows, "own": ranges(st.get("ranges")), "notes": notes,
            "mine": mults(c["cap"], v) if c else None, "mult": [{"k": k, "name": n, "den": d} for k, n, _t, _d, d in MULT]}


def check_at(st):
    today = kfin.today()
    s = str(st.get("at") or "").strip()
    try:
        d = dt.date.fromisoformat(s) if s else today
    except ValueError:
        raise ValueError("기준일 형식 오류 (예: 2025-12-31)")
    if d > today:
        raise ValueError("기준일이 오늘보다 뒤입니다.")
    if d < today.replace(year=today.year - 6, day=min(today.day, 28)):
        raise ValueError("기준일은 최근 6년 안에서 고르세요.")
    return d.isoformat(), "fy" if st.get("basis") == "fy" else "ltm"


def xlsx(t):
    from openpyxl.utils import get_column_letter as L
    X, peers, n = kfin.Sheets(), t["peers"], len(t["peers"])
    name = (t["me"] or {}).get("corp", {}).get("corp_name") or "대상회사"
    ws = X.sheet("가치 범위", [24, 14, 18, 12, 12, 12, 20, 20, 20, 14, 14, 14, 40], "B5")
    wp = X.sheet("비교회사", [26, 10, 12, 12, 16, 18, 12, 12] + [18] * 6 + [18] + [11] * 6 + [60], "B5")
    X.put(wp, "A1", "비교회사 배수", bold=True, size=14)
    X.text(wp, "A2", f"기준일 {t['at']} · 실적 {'최근 12개월' if t['basis'] == 'ltm' else '사업연도'} · 파란 글씨 = 시세·공시·직접 넣은 숫자(원), 검은 글씨 = 수식 · 보통주 시가총액")
    heads = ["회사", "종목코드", "종가일", "종가", "보통주 수", "시가총액", "연결·별도", "실적 기준", "매출액", "영업이익", "순이익", "자본총계", "순차입금", "EBITDA", "EV", *[m[1] for m in MULT], "알아 둘 것"]
    for j, h in enumerate(heads):
        X.put(wp, f"{L(j + 1)}4", h, head=True)
    col = {"rev": "I", "op": "J", "ni": "K", "equity": "L", "net": "M", "ebitda": "N"}
    for i, p in enumerate(peers):
        r = 5 + i
        X.text(wp, f"A{r}", p["corp"]["corp_name"])
        X.text(wp, f"B{r}", p["corp"]["stock_code"] or "")
        if p["price"]:
            X.put(wp, f"C{r}", p["price"]["date"])
            X.put(wp, f"D{r}", p["price"]["close"], "num", inp=True)
        if p["shares"]:
            X.put(wp, f"E{r}", p["shares"]["n"], "num", inp=True)
        if p["cap"] is not None:
            X.put(wp, f"F{r}", f"=D{r}*E{r}", "num")
        if p["fin"]:
            X.put(wp, f"G{r}", kfin.FS[p["fin"]["fs"]])
            X.put(wp, f"H{r}", p["fin"]["end"])
        for k, c in col.items():
            if p["use"].get(k) is not None:
                X.put(wp, f"{c}{r}", p["use"][k], "num", inp=True)
        if p["cap"] is not None and p["use"].get("net") is not None:
            X.put(wp, f"O{r}", f"=F{r}+M{r}", "num")
        for j, (k, _n, top, den, _d) in enumerate(MULT):
            c, m = L(16 + j), p["m"][k]
            if m["v"] is None:
                X.text(wp, f"{c}{r}", m["why"], color="9A600C", size=8, wrap=True)
            else:
                X.put(wp, f"{c}{r}", f"={'F' if top == 'cap' else 'O'}{r}/{col[den]}{r}", "x")
        X.text(wp, f"V{r}", " · ".join(p["notes"] + ([f"순차입금: {p['netwhy']}"] if p["netwhy"] and "net" not in p["typed"] else []) + ([f"직접 넣음: {', '.join(TYPED[k] for k in p['typed'])}"] if p["typed"] else [])), size=9, wrap=True)
    q = t["band"] == "q"
    X.put(ws, "A1", "지분가치 범위", bold=True, size=14)
    X.text(ws, "A2", f"{name} · 기준일 {t['at']} · 배수 범위는 비교회사의 {'사분위(Q1~Q3)' if q else '최소~최대'} · 지분가치 = 배수 × 대상 숫자 (EV 배수는 순차입금을 뺌) · 원")
    for j, h in enumerate(["방법", "대상 숫자", "금액", "낮은 배수", "중앙값", "높은 배수", "지분가치 낮음", "지분가치 중앙", "지분가치 높음", "주당 낮음", "주당 중앙", "주당 높음", "알아 둘 것"]):
        X.put(ws, f"{L(j + 1)}4", h, head=True)
    b = 8 + len(t["rows"]) + len(t["own"])
    put = {k: b + 1 + i for i, k in enumerate(TYPED)}
    X.put(ws, f"A{b}", "대상 회사 숫자", head=True)
    for k, r in put.items():
        X.put(ws, f"A{r}", TYPED[k] + (" (직접 넣음)" if k in t["typed"] else ""))
        if t["use"].get(k) is not None:
            X.put(ws, f"C{r}", t["use"][k], "num", inp=True)
    sh = f"$C${put['shares']}" if t["use"].get("shares") else None
    for i, w in enumerate(t["rows"]):
        r, c = 5 + i, L(16 + i)
        top, den = MULT[i][2], MULT[i][3]
        X.put(ws, f"A{r}", w["name"])
        X.put(ws, f"B{r}", w["den"])
        if w["base"] is not None:
            X.put(ws, f"C{r}", f"=C{put[den]}", "num")
        rng = f"비교회사!{c}$5:{c}${4 + n}"
        if w["n"]:
            for cc, f in zip("DEF", ((f"=QUARTILE({rng},1)" if q else f"=MIN({rng})") if w["n"] > 1 else f"=MEDIAN({rng})", f"=MEDIAN({rng})", (f"=QUARTILE({rng},3)" if q else f"=MAX({rng})") if w["n"] > 1 else f"=MEDIAN({rng})")):
                X.put(ws, f"{cc}{r}", f, "x")
        if w["why"]:
            X.text(ws, f"M{r}", w["why"], color="9A600C")
            continue
        for cc, m, s in zip("GHI", "DEF", "JKL"):
            X.put(ws, f"{cc}{r}", f"={m}{r}*C{r}" + (f"-$C${put['net']}" if top == "ev" else ""), "num")
            if sh:
                X.put(ws, f"{s}{r}", f"={cc}{r}/{sh}", "num")
        X.text(ws, f"M{r}", f"비교회사 {w['n']}곳", size=9)
    r = 5 + len(t["rows"])
    for w in t["own"]:
        X.text(ws, f"A{r}", w["name"])
        X.put(ws, f"B{r}", "직접 넣음")
        X.put(ws, f"G{r}", w["lo"], "num", inp=True)
        X.put(ws, f"I{r}", w["hi"], "num", inp=True)
        if sh:
            X.put(ws, f"J{r}", f"=G{r}/{sh}", "num")
            X.put(ws, f"L{r}", f"=I{r}/{sh}", "num")
        r += 1
    if t["me"] and t["me"]["cap"] is not None:
        X.put(ws, f"A{r}", "지금 시가총액")
        X.put(ws, f"H{r}", t["me"]["cap"], "num", inp=True)
        if sh:
            X.put(ws, f"K{r}", f"=H{r}/{sh}", "num")
    for i, x in enumerate(t["notes"] + criteria()["how"]):
        X.text(ws, f"A{b + 10 + i}", "· " + x, color="6B6C65", size=9)
    return X.bytes(), kfin.fname("가치비교", name, t["at"])


def criteria():
    return {"mult": [{"name": n, "f": ("시가총액" if t == "cap" else "EV (시가총액 + 순차입금)") + f" ÷ {d}", "say": {"per": "적자면 비움", "pbr": "자본잠식이면 비움", "psr": "이익이 없는 회사에도 나오지만 수익성 차이를 담지 못함", "eve": "영업적자면 비움",
                       "evs": "차입이 많은 회사끼리 견줄 때", "evd": "EBITDA를 직접 넣은 회사만"}[k]} for k, n, t, _d, d in MULT], "max": MAX,
            "how": ["시가총액 = 기준일 종가(야후 파이낸스) × 정기보고서의 보통주 발행주식 수. 자기주식을 빼지 않고, 우선주는 넣지 않습니다. 보고서 뒤의 분할·병합·무상증자는 비율로 맞춥니다.",
                    "최근 12개월 = 사업연도 + 올해 누적 − 작년 같은 기간 누적. 기준일까지 접수된 보고서만 씁니다. 자본총계와 순차입금은 가장 최근 보고서의 잔액입니다.",
                    "순차입금 = 재무상태표의 차입금·사채 줄 − 현금및현금성자산·단기금융상품 줄. 부채 줄을 모두 더한 값이 부채총계와 맞을 때만 씁니다. 리스부채는 넣지 않고 금액만 알립니다. 차입금을 '금융부채'에 합쳐 적은 회사는 읽지 못함으로 두니 직접 넣으세요.",
                    "순이익과 자본은 연결 전체 금액입니다 (비지배지분 포함) — 비지배지분이 큰 회사는 PER·PBR이 낮게 나옵니다.",
                    "배수 범위와 중앙값에 대상 회사는 넣지 않습니다. 사분위는 엑셀 QUARTILE.INC와 같은 방식입니다.",
                    "지분가치 = 배수 × 대상 회사 숫자, EV 배수는 여기서 대상 회사의 순차입금을 뺍니다. 유동성 할인·경영권 프리미엄은 넣지 않습니다."],
            "read": "회사마다 DART 기업개황·주요계정(사업보고서와 최근 분기보고서)·주식의 총수·공시 목록과 보고서 원문 1건, 야후 시세 1회 — 회사 한 곳에 6~9회 조회.",
            "skip": ["비교회사를 골라 주는 일", "일회성 손익을 떼어 낸 조정 순이익·조정 EBITDA", "감가상각비 자동 읽기 (주석 모양이 회사마다 달라 EBITDA는 직접 넣습니다)", "적정 주가나 투자 의견"]}


def route(method, path, q, body):
    if path == "/api/multiple/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/multiple/one":
        at, basis = check_at(st)
        c = read(str(st.get("corp_code") or ""), at, basis)
        return 200, {"corp": c["corp"]}, JSON, None
    if path == "/api/multiple/table":
        return 200, table(st), JSON, None
    if path == "/api/multiple/xlsx":
        data, name = xlsx(table(st))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
