"""상환 스케줄 — 차입 조건을 넣으면 회차별 상환표, 유효이자율 상각, 보고기간말마다의 이자비용·미지급이자·유동성 대체를 낸다 (탭 ㉗).

DART를 부르지 않는다. 빈 조건을 짐작해 채우지 않는다 — 빠진 칸이 있으면 멈추고 어느 칸인지 알린다.

이자 = 잔액 × 이율 × 기간. 잔액이나 이율이 바뀌는 날마다 줄을 나누므로 한 줄에는 이율이 하나다. 첫날을 넣고 마지막 날을 뺀다(한편넣기).
유효이자율은 '실제로 받은 돈(원금 − 부대비용·할인액) = 앞으로 낼 돈의 현재가치'가 되는 연 이율이다 (실제일수/365, 엑셀 XIRR과 같은 식).
부대비용이 없으면 유효이자율 상각을 하지 않고 계약 이자를 그대로 이자비용으로 쓴다.
"""
import datetime as dt
import json
import math
import re
from urllib.parse import quote

import kfin
import market

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAXROW = 1200
METHOD = {"bullet": "만기 일시상환", "equal": "원금 균등분할", "annuity": "원리금 균등분할", "typed": "상환표 직접 입력"}
BASIS = {"a365": "실제일수 ÷ 365", "act": "실제일수 ÷ 그해 일수 (윤년 366)", "a360": "실제일수 ÷ 360", "e360": "30일 ÷ 360일", "mon": "월할 (개월 수 ÷ 12)"}
FREQ = {"1": "매월", "3": "3개월", "6": "6개월", "12": "1년", "0": "만기에 한 번"}
ROUND = {"r": "원 미만 반올림", "d": "원 미만 버림", "n": "그대로 둠"}
NEED = {"amt": "원금", "start": "차입일", "end": "만기일", "rate": "이율", "freq": "이자 지급 주기", "basis": "일수 계산", "method": "상환 방식", "pday": "지급일", "fy": "결산월"}


def _num(x, what):
    s = str(x if x is not None else "").replace(",", "").replace("%", "").strip()
    if not s:
        return None
    try:
        v = float(s)
    except ValueError:
        raise ValueError(f"{what}: 숫자가 아닙니다.")
    if v != v or abs(v) > 1e16:
        raise ValueError(f"{what}: 숫자 크기를 확인해 주세요.")
    return v


def _date(x, what):
    s = re.sub(r"[./]", "-", str(x or "").strip().rstrip(".")).replace(" ", "")
    if not s:
        return None
    try:
        return dt.date(*map(int, s.split("-"))) if s.count("-") == 2 else dt.date.fromisoformat(s)
    except (ValueError, TypeError):
        raise ValueError(f"{what}: 날짜 형식을 확인해 주세요 (예: 2025-03-31).")


def lines(text, what, pct=False):
    """'날짜 숫자' 줄들 → [(날짜, 숫자)] 날짜 순"""
    out = []
    for i, ln in enumerate(str(text or "").splitlines(), 1):
        if not ln.strip():
            continue
        m = re.match(r"\s*(\d{4}\s*[-./]\s*\d{1,2}\s*[-./]\s*\d{1,2})\.?[\s,:]+(-?[\d,]+(?:\.\d+)?)\s*(%|원)?\s*$", ln)
        if not m:
            raise ValueError(f"{what} {i}번째 줄을 읽지 못했습니다: '{ln.strip()[:40]}' (예: {'2026-01-01 5.2' if pct else '2026-03-31 100,000,000'})")
        out.append((_date(m.group(1), what), _num(m.group(2), what)))
    out.sort()
    if len({d for d, _ in out}) != len(out):
        raise ValueError(f"{what}: 같은 날짜가 두 번 있습니다.")
    return out


def parse(st):
    """화면 값 → 조건. 빠진 칸이 있으면 모두 모아 알린다."""
    g = lambda k: str(st.get(k) if st.get(k) is not None else "").strip()
    lost = [n for k, n in NEED.items() if not g(k) and not (k == "pday" and g("freq") == "0")]
    if g("method") in ("equal",) and not g("pfreq"):
        lost.append("원금 상환 주기")
    if g("method") in ("equal", "annuity") and not g("grace"):
        lost.append("거치 기간 (없으면 0)")
    if g("method") == "typed" and not g("plan"):
        lost.append("날짜별 원금 상환액")
    if lost:
        raise ValueError("빈 칸이 있어 계산하지 않았습니다: " + ", ".join(lost))
    c = {"amt": _num(st["amt"], "원금"), "start": _date(st["start"], "차입일"), "end": _date(st["end"], "만기일"), "rate": _num(st["rate"], "이율") / 100, "basis": g("basis"), "method": g("method"), "pday": g("pday") or "same",
         "cost": _num(st.get("cost"), "부대비용·할인액") or 0.0, "balloon": _num(st.get("balloon"), "만기에 남겨 갚는 금액") or 0.0, "round": g("round") or "r", "first": _date(st.get("first"), "첫 이자 지급일"), "name": g("name")[:40]}
    for k, opts in (("basis", BASIS), ("method", METHOD), ("round", ROUND), ("pday", ("same", "eom"))):
        if c[k] not in opts:
            raise ValueError(f"{NEED.get(k, '끝수 처리')}: 고른 값을 확인해 주세요.")
    if g("freq") not in FREQ:
        raise ValueError("이자 지급 주기: 고른 값을 확인해 주세요.")
    c["freq"] = int(g("freq"))
    fy = _num(g("fy"), "결산월")
    if fy not in range(1, 13):
        raise ValueError("결산월은 1~12 가운데 하나입니다.")
    c["fy"] = int(fy)
    if c["amt"] <= 0:
        raise ValueError("원금은 0보다 커야 합니다.")
    if c["end"] <= c["start"]:
        raise ValueError("만기일이 차입일보다 뒤여야 합니다.")
    if c["end"] > market.edate(c["start"], 600):
        raise ValueError("만기가 50년을 넘습니다 — 날짜를 확인해 주세요.")
    if not 0 <= c["rate"] < 1:
        raise ValueError("이율은 0% 이상 100% 미만으로 넣어 주세요.")
    if not 0 <= c["cost"] < c["amt"]:
        raise ValueError("부대비용·할인액은 0 이상이고 원금보다 작아야 합니다.")
    if c["first"] and not c["start"] < c["first"] <= c["end"]:
        raise ValueError("첫 이자 지급일은 차입일 뒤, 만기일까지여야 합니다.")
    c["steps"] = lines(st.get("steps"), "이율 변경", pct=True)
    for d, v in c["steps"]:
        if not c["start"] < d < c["end"]:
            raise ValueError(f"이율 변경일 {d}은 차입일과 만기일 사이여야 합니다.")
        if not 0 <= v < 100:
            raise ValueError(f"{d} 이율을 확인해 주세요.")
    c["plan"] = []
    if c["method"] == "typed":
        c["plan"] = lines(st.get("plan"), "날짜별 원금 상환액")
        if any(not c["start"] < d <= c["end"] for d, _ in c["plan"]):
            raise ValueError("날짜별 원금 상환액: 차입일 뒤부터 만기일까지의 날짜만 넣을 수 있습니다.")
        if any(v <= 0 for _, v in c["plan"]):
            raise ValueError("날짜별 원금 상환액은 0보다 커야 합니다.")
        tot = sum(v for _, v in c["plan"])
        if abs(tot - c["amt"]) > 0.5:
            raise ValueError(f"날짜별 원금 상환액을 더하면 {tot:,.0f}원으로 원금 {c['amt']:,.0f}원과 {tot - c['amt']:+,.0f}원 다릅니다.")
    c["grace"], c["pfreq"] = 0, c["freq"]
    if c["method"] in ("equal", "annuity"):
        if not c["freq"]:
            raise ValueError("이자를 만기에 한 번 내는 조건에는 분할상환을 쓸 수 없습니다 — 상환표 직접 입력을 고르세요.")
        gr = _num(st["grace"], "거치 기간")
        if gr < 0 or gr != int(gr):
            raise ValueError("거치 기간은 0 이상의 개월 수로 넣어 주세요.")
        c["grace"] = int(gr)
        if not 0 <= c["balloon"] < c["amt"]:
            raise ValueError("만기에 남겨 갚는 금액은 0 이상이고 원금보다 작아야 합니다.")
        if c["method"] == "equal":
            c["pfreq"] = int(_num(st["pfreq"], "원금 상환 주기"))
            if c["pfreq"] <= 0 or c["pfreq"] % c["freq"]:
                raise ValueError("원금 상환 주기는 이자 지급 주기의 배수여야 합니다 (예: 이자 매월 · 원금 3개월).")
    else:
        c["balloon"] = 0.0
    return c


def eom(d):
    return market.edate(d.replace(day=1), 1) - dt.timedelta(days=1)


def grid(c):
    """이자 지급일들 (마지막은 만기일). 첫 지급일을 비우면 차입일에서 주기만큼 뒤."""
    if not c["freq"]:
        return [c["end"]]
    first = c["first"] or market.edate(c["start"], c["freq"])
    anchor = first if c["first"] else c["start"]
    k0 = 0 if c["first"] else 1
    out = []
    for k in range(k0, MAXROW + 2):
        d = market.edate(anchor, k * c["freq"])
        d = eom(d) if c["pday"] == "eom" else d
        if d >= c["end"]:
            break
        if d > c["start"]:
            out.append(d)
    return out + [c["end"]]


def _leap(y):
    return y % 4 == 0 and (y % 100 != 0 or y % 400 == 0)


def whole_months(a, b):
    """a→b가 딱 떨어지는 개월 수면 그 수, 아니면 None (말일끼리도 딱 떨어지는 것으로 본다)"""
    n = (b.year - a.year) * 12 + b.month - a.month
    if n > 0 and (market.edate(a, n) == b or (a == eom(a) and b == eom(b)) or (b == eom(b) and a.day > b.day)):
        return n
    return None


def frac(a, b, basis, per=None):
    """a(넣음)~b(뺌)의 연 단위 기간 → (값, 엑셀 식). per = 이 줄이 들어 있는 이자 기간 (월할에서 씀). 식의 {D}는 일수 칸"""
    n = (b - a).days
    if basis == "a360":
        return n / 360, "{D}/360"
    if basis == "e360":
        k = (b.year - a.year) * 360 + (b.month - a.month) * 30 + min(b.day, 30) - min(a.day, 30)
        return k / 360, f"{k}/360"
    if basis == "act":
        parts, d = [], a
        while d < b:
            e = min(b, dt.date(d.year + 1, 1, 1))
            parts.append(((e - d).days, 366 if _leap(d.year) else 365))
            d = e
        merged = {}
        for k, y in parts:
            merged[y] = merged.get(y, 0) + k
        return sum(k / y for y, k in merged.items()), "+".join(f"{k}/{y}" for y, k in sorted(merged.items()))
    if basis == "mon" and per:
        m = whole_months(*per)
        if m:
            w = (per[1] - per[0]).days
            return (m / 12, f"{m}/12") if n == w else (m / 12 * n / w, f"{m}/12*{n}/{w}")
    return n / 365, "{D}/365"


def rnd(x, how):
    x = round(x, 4)
    return x if how == "n" else float(math.floor(x + 0.5)) if how == "r" else float(math.floor(x))


def schedule(c):
    """→ {rows, pay(원리금균등 회차 금액), n(분할 횟수)}. 줄 = 잔액·이율이 그대로인 기간"""
    pays = grid(c)
    rates = [(c["start"], c["rate"])] + [(d, v / 100) for d, v in c["steps"]]
    rate = lambda d: next(v for s, v in reversed(rates) if s <= d)
    plan = dict(c["plan"])
    pdates = []
    if c["method"] in ("equal", "annuity"):
        after = [d for d in pays if d > (market.edate(c["start"], c["grace"]) if c["grace"] else c["start"])]
        every = c["pfreq"] // c["freq"]
        pdates = [d for i, d in enumerate(after, 1) if i % every == 0 or d == c["end"]]
        if not pdates:
            raise ValueError("거치 기간이 만기까지라 원금을 나눠 갚을 날이 없습니다.")
    marks = sorted({*pays, *plan, *(d for d, _ in c["steps"]), c["end"]})
    if len(marks) > MAXROW:
        raise ValueError(f"줄이 {MAXROW}개를 넘습니다 — 만기와 주기를 확인해 주세요.")
    rows, a, j = [], c["start"], 0
    for b in marks:
        while pays[j] < b:
            j += 1
        per = (pays[j - 1] if j else c["start"], pays[j])
        f, fx = frac(a, b, c["basis"], per)
        rows.append({"a": a, "b": b, "days": (b - a).days, "frac": f, "fx": fx, "rate": rate(a), "pays": b in pays, "pd": b in pdates})
        a = b
    pay = None
    if c["method"] == "annuity":
        df, tot, g, i = 1.0, 0.0, 0.0, pays.index(pdates[0])
        base = pays[i - 1] if i else c["start"]
        for r in rows:
            if r["a"] < base:
                continue
            g += r["rate"] * r["frac"]
            if r["pays"]:
                df, g = df / (1 + g), 0.0
                tot += df
                r["df"] = df
        pay = rnd((c["amt"] - c["balloon"] * df) / tot, c["round"])
    each = rnd((c["amt"] - c["balloon"]) / len(pdates), c["round"]) if c["method"] == "equal" else None
    bal, acc, k = c["amt"], 0.0, 0
    for r in rows:
        r["open"], r["int"] = bal, bal * r["rate"] * r["frac"]
        acc += r["int"]
        r["paid"], r["prin"] = None, 0.0
        if r["pays"]:
            k += 1
            r["no"], r["paid"], acc = k, rnd(acc, c["round"]), 0.0
        if r["b"] == c["end"]:
            r["prin"] = bal
        elif r["b"] in plan:
            r["prin"] = plan[r["b"]]
        elif r["pd"]:
            r["prin"] = each if each is not None else pay - r["paid"]
            if r["prin"] < 0:
                raise ValueError(f"{r['b']}에 낼 금액이 이자보다 작아 원금이 늘어납니다 — 이율 변경을 확인해 주세요.")
        bal -= r["prin"]
        if bal < -0.5:
            raise ValueError(f"{r['b']}에 갚는 원금이 남은 잔액보다 많습니다.")
        r["close"] = max(0.0, bal) if abs(bal) < 1e-6 else bal
    return {"rows": rows, "pay": pay, "each": each, "n": len(pdates) or len(plan) or 1}


def flows(c, rows):
    return [(r["b"], (r["paid"] or 0.0) + r["prin"]) for r in rows if r["paid"] is not None or r["prin"]]


def eir(c, rows):
    """실수령액 = Σ 지급액 ÷ (1+r)^(일수/365)인 r"""
    cf, got = flows(c, rows), c["amt"] - c["cost"]
    f = lambda r: sum(v / (1 + r) ** ((d - c["start"]).days / 365) for d, v in cf) - got
    lo, hi = -0.5, 1.0
    while f(hi) > 0:
        hi *= 2
        if hi > 1e6:
            raise ValueError("유효이자율을 구하지 못했습니다 — 부대비용과 만기를 확인해 주세요.")
    for _ in range(200):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if f(mid) > 0 else (lo, mid)
    return (lo + hi) / 2


def amort(c, rows, r):
    """유효이자율 상각 줄 [{d, days, open, int, pay, close, bal}]"""
    out, ca, last = [], c["amt"] - c["cost"], c["start"]
    bal = {x["b"]: x["close"] for x in rows}
    for d, v in flows(c, rows):
        i = ca * ((1 + r) ** ((d - last).days / 365) - 1)
        out.append({"d": d, "days": (d - last).days, "open": ca, "int": i, "pay": v, "close": ca + i - v, "bal": bal[d]})
        ca, last = ca + i - v, d
    return out


def year_ends(c):
    y = dt.date(c["start"].year, c["fy"], 1)
    d = eom(y)
    if d < c["start"]:
        d = eom(market.edate(y, 12))
    out = []
    while True:
        out.append(d)
        if d >= c["end"]:
            return out
        d = eom(market.edate(d.replace(day=1), 12))


def accrued(c, rows, d):
    """d까지 쌓였으나 아직 안 낸 이자(끝수 처리 전)와 그 조각 → (값, [(줄 번호, 전부 여부, 식)])"""
    tot, parts = 0.0, []
    for i, r in enumerate(rows):
        if r["b"] <= d:
            if r["paid"] is not None:
                tot, parts = 0.0, []
            else:
                tot += r["int"]
                parts.append((i, True, None))
            continue
        if r["a"] < d:
            per = None
            if c["basis"] == "mon":
                a0 = next((x["b"] for x in reversed(rows[:i]) if x["paid"] is not None), c["start"])
                per = (a0, next(x["b"] for x in rows[i:] if x["paid"] is not None))
            f, fx = frac(r["a"], d, c["basis"], per)
            tot += r["open"] * r["rate"] * f
            parts.append((i, False, fx.replace("{D}", str((d - r["a"]).days))))
        break
    return tot, parts


def periods(c, rows, r, am):
    out, prev = [], {"accr": 0.0, "disc": c["cost"], "d": None}
    for d in year_ends(c):
        mine = [x for x in rows if x["b"] <= d and (prev["d"] is None or x["b"] > prev["d"])]
        done = [x for x in rows if x["b"] <= d]
        bal = done[-1]["close"] if done else c["amt"]
        a, parts = accrued(c, rows, d)
        o = {"d": d, "bal": bal, "accr": rnd(a, c["round"]), "parts": parts, "paid": sum(x["paid"] or 0 for x in mine), "prin": sum(x["prin"] for x in mine), "first": prev["d"] is None}
        o["disc"] = 0.0
        if r is not None and bal:
            at = next((x for x in reversed(am) if x["d"] <= d), None)
            ca, last = (at["close"], at["d"]) if at else (c["amt"] - c["cost"], c["start"])
            o["disc"] = rnd(bal + o["accr"] - ca * (1 + r) ** ((d - last).days / 365), "n" if c["round"] == "n" else "r")
        o["con"] = o["paid"] + o["accr"] - prev["accr"]
        o["am"] = prev["disc"] - o["disc"]
        o["exp"], o["ca"] = o["con"] + o["am"], bal - o["disc"]
        nxt = eom(market.edate(d.replace(day=1), 12))
        o["cur"] = sum(x["prin"] for x in rows if d < x["b"] <= nxt)
        o["non"] = bal - o["cur"]
        o["entry"] = entries(c, o, prev["accr"])
        out.append(o)
        prev = {"accr": o["accr"], "disc": o["disc"], "d": d}
    return out


def entries(c, o, accr0):
    """그 해의 분개 [(제목, [(차/대, 계정, 금액)])] — 한 해치를 묶은 금액"""
    long = c["end"] > market.edate(c["start"], 12)
    acc, out = "장기차입금" if long else "단기차입금", []
    if o["first"]:
        out.append(["차입", [["차", "현금", c["amt"] - c["cost"]], ["차", "차입금 할인차금", c["cost"]], ["대", acc, c["amt"]]]])
    da = o["accr"] - accr0
    out.append(["이자", [["차", "이자비용", o["exp"]], ["차", "미지급이자", max(0.0, -da)], ["대", "현금", o["paid"]], ["대", "차입금 할인차금", o["am"]], ["대", "미지급이자", max(0.0, da)]]])
    if o["prin"]:
        out.append(["원금 상환", [["차", "유동성장기차입금" if long and not o["first"] else acc, o["prin"]], ["대", "현금", o["prin"]]]])
    if long and o["cur"]:
        out.append(["유동성 대체", [["차", acc, o["cur"]], ["대", "유동성장기차입금", o["cur"]]]])
    return [[t, [x for x in ls if abs(x[2]) > 1e-9]] for t, ls in out if any(abs(x[2]) > 1e-9 for x in ls)]


BOOK = [("exp", "이자비용"), ("accr", "미지급이자"), ("ca", "차입금 장부금액"), ("cur", "유동성 대체 금액")]


def run(st):
    c = parse(st)
    s = schedule(c)
    rows = s["rows"]
    r = eir(c, rows) if c["cost"] else None
    am = amort(c, rows, r) if r is not None else []
    fy = periods(c, rows, r, am)
    for o in fy:
        b = (st.get("book") or {}).get(o["d"].isoformat()) or {}
        o["book"] = {}
        for k, n in BOOK:
            v = _num(b.get(k), f"{o['d']} 회사 {n}")
            if v is not None:
                o["book"][k] = [v, v - o[k]]
    warn = []
    wk = sum(1 for x in rows if x["paid"] is not None and x["b"].weekday() >= 5)
    if wk:
        warn.append(f"지급일이 토·일요일인 회차가 {wk}번 있습니다 — 영업일로 옮기지 않고 적힌 날짜로 계산했습니다.")
    if c["steps"] and r is not None:
        warn.append("이율 변경은 처음부터 계약에 정해진 것으로 보고 유효이자율을 하나로 구했습니다. 시장금리를 따라 바뀌는 이율이면 바뀔 때마다 유효이자율을 다시 구해야 합니다 (K-IFRS 1109 문단 B5.4.5).")
    if c["basis"] == "mon" and any("{D}" in x["fx"] for x in rows):
        warn.append("개월 수로 딱 떨어지지 않는 기간은 월할 대신 실제일수 ÷ 365로 계산했습니다.")
    odd = rows[-1]["prin"] - s["each"] - c["balloon"] if c["method"] == "equal" else 0
    if abs(odd) >= 0.5:
        warn.append(f"나누어떨어지지 않는 끝수 {odd:+,.0f}원은 마지막 회차에 붙였습니다.")
    tot = {"int": sum(x["paid"] or 0 for x in rows), "prin": sum(x["prin"] for x in rows), "exp": sum(o["exp"] for o in fy), "am": sum(o["am"] for o in fy)}
    return {"c": c, "rows": rows, "pay": s["pay"], "each": s["each"], "n": s["n"], "eir": r, "am": am, "fy": fy, "tot": tot, "warn": warn}


def view(res):
    iso = lambda x: x.isoformat() if isinstance(x, dt.date) else x
    clean = lambda o: {k: clean(v) for k, v in o.items() if k not in ("parts", "fx", "pd", "pays", "df")} if isinstance(o, dict) else [clean(v) for v in o] if isinstance(o, (list, tuple)) else iso(o)
    out = clean(res)
    out["words"] = {"method": METHOD[res["c"]["method"]], "basis": BASIS[res["c"]["basis"]], "freq": FREQ[str(res["c"]["freq"])], "round": ROUND[res["c"]["round"]]}
    return out


def xlsx(res):
    X, c, rows = kfin.Sheets(), res["c"], res["rows"]
    n, top = len(rows), 5
    wc, ws = X.sheet("조건", [30, 22, 60]), X.sheet("상환표", [7, 12, 12, 8, 12, 10, 18, 18, 16, 18, 18, 18, 14], "A5")
    R = lambda x, how=c["round"]: {"r": f"ROUND({x},0)", "d": f"ROUNDDOWN(ROUND({x},4),0)", "n": x}[how]
    X.put(wc, "A1", "차입 조건", bold=True, size=14)
    X.text(wc, "A2", "파란 글씨 = 넣은 값. 날짜와 기간은 값이고, 금액은 상환표·유효이자·보고기간 시트의 수식이 계산합니다.", color="6B6C65", size=9)
    cells = [("원금", c["amt"], "num"), ("부대비용·할인액", c["cost"], "num"), ("실제로 받은 돈", "=B4-B5", "num"), ("이율 (처음)", c["rate"], "pct4"), ("만기에 남겨 갚는 금액", c["balloon"], "num"), ("차입일", c["start"], "date"), ("만기일", c["end"], "date"),
             ("이자 지급 주기", FREQ[str(c["freq"])], ""), ("일수 계산", BASIS[c["basis"]], ""), ("상환 방식", METHOD[c["method"]], ""), ("분할 횟수", res["n"], "num"), ("끝수 처리", ROUND[c["round"]], ""), ("결산월", c["fy"], "")]
    for i, (k, v, f) in enumerate(cells):
        X.put(wc, f"A{4 + i}", k)
        X.put(wc, f"B{4 + i}", v, f, inp=not str(v).startswith("="))
    base, stepref = 4 + len(cells) + 1, {}
    if c["steps"]:
        X.put(wc, f"A{base}", "이율 변경일", head=True)
        X.put(wc, f"B{base}", "이율", head=True)
        for i, (d, v) in enumerate(c["steps"]):
            X.put(wc, f"A{base + 1 + i}", d, "date", inp=True)
            X.put(wc, f"B{base + 1 + i}", v / 100, "pct4", inp=True)
            stepref[d] = f"조건!$B${base + 1 + i}"
        base += len(c["steps"]) + 2
    for i, w in enumerate(res["warn"]):
        X.text(wc, f"A{base + i}", "· " + w, color="9A600C", size=9)

    X.put(ws, "A1", "회차별 상환표", bold=True, size=14)
    heads = ["회차", "시작일", "끝날(지급일)", "일수", "기간(연)", "이율", "기초 잔액", "이자 발생", "이자 지급", "원금 상환", "지급 합계", "기말 잔액"] + (["할인계수"] if c["method"] == "annuity" else [])
    for j, h in enumerate(heads):
        X.put(ws, f"{'ABCDEFGHIJKLM'[j]}4", h, head=True)
    pay = None
    if c["method"] == "annuity":
        X.put(ws, "I2", "회차 금액", bold=True)
        pay = "$K$2"
        dfs = [i for i, r in enumerate(rows) if "df" in r]
        X.put(ws, "K2", "=" + R(f"(조건!B4-조건!B8*M{top + dfs[-1]})/SUM(M{top}:M{top + n - 1})"), "num", bold=True)
    sec, dprev = [], None
    for i, r in enumerate(rows):
        q = top + i
        X.put(ws, f"A{q}", r.get("no"))
        X.put(ws, f"B{q}", r["a"], "date")
        X.put(ws, f"C{q}", r["b"], "date")
        X.put(ws, f"D{q}", f"=C{q}-B{q}", "0")
        X.put(ws, f"E{q}", "=" + r["fx"].replace("{D}", f"D{q}"), "0.000000")
        X.put(ws, f"F{q}", "=" + next((ref for d, ref in reversed(stepref.items()) if d <= r["a"]), "조건!$B$7"), "pct4")
        X.put(ws, f"G{q}", f"=L{q - 1}" if i else "=조건!B4", "num")
        X.put(ws, f"H{q}", f"=G{q}*F{q}*E{q}", "num2")
        sec.append(q)
        if r["paid"] is not None:
            X.put(ws, f"I{q}", "=" + R(f"SUM(H{sec[0]}:H{q})"), "num")
            if "df" in r:
                X.put(ws, f"M{q}", f"={f'M{dprev}' if dprev else 1}/(1+" + "+".join(f"F{z}*E{z}" for z in sec) + ")", "0.00000000")
                dprev = q
            sec = []
        if i == n - 1:
            X.put(ws, f"J{q}", f"=G{q}", "num")
        elif r["prin"]:
            X.put(ws, f"J{q}", {"equal": "=" + R("(조건!B4-조건!B8)/조건!B14"), "annuity": f"={pay}-I{q}"}.get(c["method"], r["prin"]), "num", inp=c["method"] == "typed")
        X.put(ws, f"K{q}", f"=I{q}+J{q}", "num")
        X.put(ws, f"L{q}", f"=G{q}-J{q}", "num")
    z = top + n
    X.put(ws, f"A{z}", "계", bold=True)
    for col in "HIJK":
        X.put(ws, f"{col}{z}", f"=SUM({col}{top}:{col}{z - 1})", "num", bold=True)

    am = res["am"]
    if am:
        we = X.sheet("유효이자", [12, 20, 8, 20, 18, 18, 20, 20, 18], "A7")
        X.put(we, "A1", "유효이자율 상각", bold=True, size=14)
        X.put(we, "A2", "유효이자율 (연)")
        X.put(we, "B2", f"=XIRR(B6:B{6 + len(am)},A6:A{6 + len(am)})", "0.000000%", bold=True)
        X.text(we, "A3", "받은 돈 = 낼 돈의 현재가치가 되는 이율 (실제일수 ÷ 365). 엑셀 XIRR은 소수 여덟째 자리까지 맞추므로 원금이 크면 마지막 줄에 몇 원이 남을 수 있습니다.", color="6B6C65", size=9)
        for j, h in enumerate(["날짜", "현금흐름", "일수", "기초 장부금액", "유효이자", "지급액", "기말 장부금액", "원금 잔액", "할인차금 잔액"]):
            X.put(we, f"{'ABCDEFGHI'[j]}5", h, head=True)
        X.put(we, "A6", c["start"], "date")
        X.put(we, "B6", "=조건!B6", "num")
        X.put(we, "G6", "=B6", "num")
        X.put(we, "H6", "=조건!B4", "num")
        X.put(we, "I6", "=H6-G6", "num")
        at = {r["b"]: top + i for i, r in enumerate(rows)}
        for i, a in enumerate(am):
            q = 7 + i
            X.put(we, f"A{q}", a["d"], "date")
            X.put(we, f"B{q}", f"=-F{q}", "num")
            X.put(we, f"C{q}", f"=A{q}-A{q - 1}", "0")
            X.put(we, f"D{q}", f"=G{q - 1}", "num")
            X.put(we, f"E{q}", f"=D{q}*((1+$B$2)^(C{q}/365)-1)", "num")
            X.put(we, f"F{q}", f"=상환표!K{at[a['d']]}", "num")
            X.put(we, f"G{q}", f"=D{q}+E{q}-F{q}", "num")
            X.put(we, f"H{q}", f"=상환표!L{at[a['d']]}", "num")
            X.put(we, f"I{q}", f"=H{q}-G{q}", "num")

    wp = X.sheet("보고기간", [13] + [18] * 10, "B5")
    X.put(wp, "A1", "보고기간말마다의 금액", bold=True, size=14)
    X.text(wp, "A2", "이자비용 = 계약 이자 + 할인차금 상각 · 유동 = 보고기간말 뒤 12개월 안에 갚을 원금 (할인차금은 나누지 않음)", color="6B6C65", size=9)
    for j, h in enumerate(["보고기간말", "이자비용", "계약 이자", "할인차금 상각", "이자 지급", "기말 미지급이자", "원금 잔액", "할인차금 잔액", "장부금액", "유동 (1년 안)", "비유동"]):
        X.put(wp, f"{'ABCDEFGHIJK'[j]}4", h, head=True)
    prev = None
    for i, o in enumerate(res["fy"]):
        q, d = 5 + i, o["d"]
        nxt = eom(market.edate(d.replace(day=1), 12))
        pick = lambda lo, hi: [top + k for k, r in enumerate(rows) if (lo is None or r["b"] > lo) and r["b"] <= hi]
        mine, late, done = pick(prev, d), pick(d, nxt), pick(None, d)
        span = lambda col, ks: f"=SUM(상환표!{col}{ks[0]}:{col}{ks[-1]})" if ks else 0
        X.put(wp, f"A{q}", d, "date")
        X.put(wp, f"E{q}", span("I", mine), "num")
        ps = "+".join(f"상환표!H{top + k}" if full else f"상환표!G{top + k}*상환표!F{top + k}*{fx}" for k, full, fx in o["parts"])
        X.put(wp, f"F{q}", "=" + R(ps) if ps else 0, "num")
        X.put(wp, f"G{q}", f"=상환표!L{done[-1]}" if done else "=조건!B4", "num")
        if am and o["bal"]:
            k = max((7 + m for m, a in enumerate(am) if a["d"] <= d), default=6)
            last = am[k - 7]["d"] if k > 6 else c["start"]
            X.put(wp, f"H{q}", "=" + R(f"G{q}+F{q}-유효이자!G{k}*(1+유효이자!$B$2)^({(d - last).days}/365)", "n" if c["round"] == "n" else "r"), "num")
        else:
            X.put(wp, f"H{q}", 0, "num")
        X.put(wp, f"C{q}", f"=E{q}+F{q}" + (f"-F{q - 1}" if i else ""), "num")
        X.put(wp, f"D{q}", f"={f'H{q - 1}' if i else '조건!B5'}-H{q}", "num")
        X.put(wp, f"B{q}", f"=C{q}+D{q}", "num")
        X.put(wp, f"I{q}", f"=G{q}-H{q}", "num")
        X.put(wp, f"J{q}", span("J", late), "num")
        X.put(wp, f"K{q}", f"=G{q}-J{q}", "num")
        prev = d
    z = 5 + len(res["fy"])
    X.put(wp, f"A{z}", "계", bold=True)
    for col in "BCDE":
        X.put(wp, f"{col}{z}", f"=SUM({col}5:{col}{z - 1})", "num", bold=True)
    X.put(wp, f"A{z + 1}", "검산")
    X.put(wp, f"B{z + 1}", f"=B{z}-상환표!I{top + n}-조건!B5", "num")
    X.text(wp, f"C{z + 1}", "이자비용 합계 − (낸 이자 합계 + 부대비용) = 0", size=9, color="6B6C65")
    q = z + 4
    if any(o["book"] for o in res["fy"]):
        X.put(wp, f"A{q - 1}", "회사 장부와 대조", bold=True, size=12)
        for j, h in enumerate(["보고기간말", "항목", "회사", "계산", "차이 (회사 − 계산)"]):
            X.put(wp, f"{'ABCDE'[j]}{q}", h, head=True)
        for i, o in enumerate(res["fy"]):
            for k, nm in BOOK:
                if k in o["book"]:
                    q += 1
                    X.put(wp, f"A{q}", o["d"], "date")
                    X.put(wp, f"B{q}", nm)
                    X.put(wp, f"C{q}", o["book"][k][0], "num", inp=True)
                    X.put(wp, f"D{q}", f"={dict(exp='B', accr='F', ca='I', cur='J')[k]}{5 + i}", "num")
                    X.put(wp, f"E{q}", f"=C{q}-D{q}", "num")
    wj = X.sheet("분개", [13, 14, 6, 24, 20, 20])
    X.put(wj, "A1", "보고기간별 분개", bold=True, size=14)
    for j, h in enumerate(["보고기간말", "거래", "", "계정", "차변", "대변"]):
        X.put(wj, f"{'ABCDEF'[j]}3", h, head=True)
    q = 3
    for o in res["fy"]:
        for t, ls in o["entry"]:
            for side, a, v in ls:
                q += 1
                X.put(wj, f"A{q}", o["d"], "date")
                X.put(wj, f"B{q}", t)
                X.put(wj, f"C{q}", side)
                X.put(wj, f"D{q}", a)
                X.put(wj, f"{'E' if side == '차' else 'F'}{q}", v, "num")
    X.put(wj, f"D{q + 1}", "계", bold=True)
    X.put(wj, f"E{q + 1}", f"=SUM(E4:E{q})", "num", bold=True)
    X.put(wj, f"F{q + 1}", f"=SUM(F4:F{q})", "num", bold=True)
    return X.bytes(), kfin.fname("상환스케줄", c["name"], c["start"].isoformat())


def criteria():
    return {"method": [{"name": METHOD[k], "say": s} for k, s in (("bullet", "이자만 내다가 만기에 원금 전부"), ("equal", "거치가 끝난 뒤 첫 지급일부터 (원금 − 만기에 남겨 갚는 금액) ÷ 횟수. 나누어떨어지지 않는 끝수는 마지막 회차에"),
                       ("annuity", "매회 원금과 이자의 합이 같도록 계산. 실제일수로 이자를 내도 회차 금액은 같고 마지막 회차만 끝수가 다름"), ("typed", "날짜와 원금을 붙여 넣음 — 중도상환이 있었던 차입금은 이 방식으로"))],
            "basis": [{"name": BASIS[k], "say": s} for k, s in (("a365", "국내 원화 대출에서 흔한 방식"), ("act", "윤년에 걸친 날만 366으로 나눔"), ("a360", "외화 차입에서 흔한 방식"), ("e360", "한 달을 30일로 봄 (31일은 30일로)"), ("mon", "개월 수로 딱 떨어지지 않는 기간은 실제일수 ÷ 365"))],
            "how": ["이자 기간은 첫날을 넣고 마지막 날을 뺍니다. 지급일이 휴일이어도 옮기지 않습니다.",
                    "유효이자율은 실제로 받은 돈과 앞으로 낼 돈의 현재가치를 같게 하는 연 이율입니다 (K-IFRS 1109 부록 A '유효이자율', 문단 B5.4.1~B5.4.5). 부대비용·할인액을 비우면 상각하지 않습니다.",
                    "보고기간 이자비용 = 낸 이자 + 기말 미지급이자 − 기초 미지급이자 + 할인차금 상각.",
                    "유동성 대체는 보고기간말 뒤 12개월 안에 갚기로 한 원금입니다 (K-IFRS 1001 문단 69). 약정 위반이나 만기 연장 권리는 보지 않으니 문단 72A~76에 따라 따로 확인하세요.",
                    "할인차금을 유동·비유동으로 나누지 않습니다."],
            "skip": ["영업일 조정", "이자를 먼저 내는 조건 (선급이자·할인어음)", "상환할증금·전환권이 있는 사채 (탭 ①·⑧에서 평가)", "차입 조건 변경 때 10% 검사", "차입원가 자본화", "차입 조건을 문서에서 읽는 일"]}


def route(method, path, q, body):
    if path == "/api/loan/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/loan/run":
        return 200, view(run(st)), JSON, None
    if path == "/api/loan/xlsx":
        data, name = xlsx(run(st))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
