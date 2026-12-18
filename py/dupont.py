"""㉑ 재무비율·듀퐁 — 자기자본이익률(ROE)이 왜 움직였는지를 세 요인으로 나눠 본다.

  ROE = 당기순이익 ÷ 자본총계 = (당기순이익 ÷ 매출액) × (매출액 ÷ 자산총계) × (자산총계 ÷ 자본총계)
                              =      순이익률          ×      총자산회전율      ×     재무레버리지
한 해 사이의 ROE 변화는 세 요인의 몫으로 나눈다. 어느 요인부터 바꾸느냐에 따라 몫이 달라지므로 여섯 가지 순서의 평균을 쓴다
— 순서에 좌우되지 않고, 세 몫을 더하면 ROE 변화와 정확히 같다.
순이익률은 다시 세금 부담(순이익 ÷ 세전이익)·이자 등 영업 밖 부담(세전이익 ÷ 영업이익)·영업이익률로 나눈다 (세 이익이 모두 0보다 클 때만).

숫자는 DART 주요계정(사업보고서)의 금액이고, 없는 계정은 채우지 않는다. 비율의 좋고 나쁨은 판정하지 않는다.
"""

import json
import re
from itertools import combinations
from math import factorial
from urllib.parse import quote

import kfin

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

RATIOS = [
    ("roe", "자기자본이익률 (ROE)", "당기순이익 ÷ 자본총계", "%", "주주 몫 1원으로 번 순이익"),
    ("npm", "순이익률", "당기순이익 ÷ 매출액", "%", "매출 1원에서 남은 순이익"),
    ("tat", "총자산회전율", "매출액 ÷ 자산총계", "회", "자산 1원으로 올린 매출"),
    ("lev", "재무레버리지", "자산총계 ÷ 자본총계", "배", "자기자본의 몇 배를 자산으로 굴리는가"),
    ("opm", "영업이익률", "영업이익 ÷ 매출액", "%", ""),
    ("ib", "이자 등 영업 밖 부담", "법인세차감전 순이익 ÷ 영업이익", "%", "100%보다 작으면 영업 밖에서 깎인 것"),
    ("tb", "세금 부담", "당기순이익 ÷ 법인세차감전 순이익", "%", "100%에서 멀수록 세금이 많이 나간 것"),
    ("roa", "총자산이익률 (ROA)", "당기순이익 ÷ 자산총계", "%", ""),
    ("grow", "매출 증가율", "매출액 ÷ 앞 해 매출액 − 1", "%", ""),
    ("debt", "부채비율", "부채총계 ÷ 자본총계", "%", "기말 잔액"),
    ("cur", "유동비율", "유동자산 ÷ 유동부채", "%", "기말 잔액"),
    ("eqr", "자기자본비율", "자본총계 ÷ 자산총계", "%", "기말 잔액"),
]
RN = {k: n for k, n, *_ in RATIOS}
FACTORS = ("npm", "tat", "lev")
USES = {"roe": ("ni", "equity"), "npm": ("ni", "rev"), "tat": ("rev", "assets"), "lev": ("assets", "equity"), "opm": ("op", "rev"), "ib": ("pbt", "op"),
        "tb": ("ni", "pbt"), "roa": ("ni", "assets"), "grow": ("rev",), "debt": ("liab", "equity"), "cur": ("ca", "cl"), "eqr": ("equity", "assets")}


def split(a, b):
    """곱(a1×a2×…)이 곱(b1×b2×…)으로 변한 크기를 요인마다 나눈다 — 바꾸는 순서를 모두 세어 평균한 몫. 더하면 변화와 같다."""
    n, out = len(a), []

    def prod(on):
        p = 1.0
        for k in range(n):
            p *= b[k] if k in on else a[k]
        return p
    for i in range(n):
        rest, got = [k for k in range(n) if k != i], 0.0
        for r in range(n):
            w = factorial(r) * factorial(n - r - 1) / factorial(n)
            for s in combinations(rest, r):
                got += w * (prod(set(s) | {i}) - prod(set(s)))
        out.append(got)
    return out


def _m(v):
    """식에 적을 금액 — 백만원 (작은 회사도 자리가 남게 소수 첫째 자리까지, 큰 금액은 정수)."""
    x = v / 1e6
    return f"{x:,.0f}" if abs(x) >= 1000 else f"{x:,.1f}"


def ratios(rows, avg=True):
    """해마다(오래된 → 최근) 비율. 칸 = {v, f: 숫자를 넣은 식, why: 계산하지 않은 까닭}. avg면 손익을 앞 해·올해 잔액의 평균으로 나눈다."""
    out = []
    for i, y in enumerate(rows):
        v = y["vals"]
        prev = rows[i - 1] if i and kfin.follows(rows[i - 1], y) else None
        short = y["months"] is not None and y["months"] != 12
        cells = {}

        def stock(key):
            """잔액 → (값, 식 글, 까닭)"""
            now = v[key]
            if now is None:
                return None, "", f"{kfin.NAME[key]} 없음"
            if not avg:
                return now, _m(now), None
            if not prev or prev["vals"][key] is None:
                return None, "", "앞 해 잔액이 없어 평균을 낼 수 없음"
            return (now + prev["vals"][key]) / 2, f"({_m(prev['vals'][key])} + {_m(now)}) ÷ 2", None

        def put(key, a, b, fa, fb, why=None, pos=True):
            if why:
                cells[key] = {"v": None, "f": "", "why": why}
            elif b == 0 or (pos and b < 0):
                cells[key] = {"v": None, "f": f"{fa} ÷ {fb}", "why": f"나누는 {('금액이 0' if b == 0 else '금액이 0보다 작음')}"}
            else:
                cells[key] = {"v": a / b, "f": f"{fa} ÷ {'[' + fb + ']' if ' ' in fb else fb}", "why": None}

        def flow(key):
            return (v[key], _m(v[key]), None) if v[key] is not None else (None, "", f"{kfin.NAME[key]} 없음")

        A, EQ = stock("assets"), stock("equity")
        NI, RV, OP, PB = flow("ni"), flow("rev"), flow("op"), flow("pbt")
        capital = EQ[0] is not None and EQ[0] <= 0
        eqwhy = "자본총계가 0 이하(자본잠식)라 뜻이 없음" if capital else EQ[2]
        put("roe", NI[0], EQ[0], NI[1], EQ[1], NI[2] or eqwhy)
        put("npm", NI[0], RV[0], NI[1], RV[1], NI[2] or RV[2])
        put("tat", RV[0], A[0], RV[1], A[1], RV[2] or A[2])
        put("lev", A[0], EQ[0], A[1] if " " not in A[1] else f"[{A[1]}]", EQ[1], A[2] or eqwhy)
        put("opm", OP[0], RV[0], OP[1], RV[1], OP[2] or RV[2])
        bad = next((f"{n}이 0 이하라 나눠 볼 수 없음" for x, n in ((OP, "영업이익"), (PB, "법인세차감전 순이익"), (NI, "당기순이익")) if x[0] is not None and x[0] <= 0), None)
        put("ib", PB[0], OP[0], PB[1], OP[1], PB[2] or OP[2] or bad)
        put("tb", NI[0], PB[0], NI[1], PB[1], NI[2] or PB[2] or bad)
        put("roa", NI[0], A[0], NI[1], A[1], NI[2] or A[2])
        pr = prev["vals"]["rev"] if prev else None
        gw = RV[2] or ("앞 해 매출액이 없음" if pr is None else None) or ("열두 달이 아닌 해라 견주지 않음" if short or (prev["months"] not in (None, 12)) else None)
        put("grow", RV[0], pr, RV[1], "" if pr is None else _m(pr), gw)
        if cells["grow"]["v"] is not None:
            cells["grow"]["v"] -= 1
            cells["grow"]["f"] += " − 1"
        for key, a, b in (("debt", "liab", "equity"), ("cur", "ca", "cl"), ("eqr", "equity", "assets")):
            why = next((f"{kfin.NAME[k]} 없음" for k in (a, b) if v[k] is None), None)
            if key == "debt" and not why and v["equity"] <= 0:
                why = "자본총계가 0 이하(자본잠식)라 뜻이 없음"
            put(key, v[a], v[b], _m(v[a]) if v[a] is not None else "", _m(v[b]) if v[b] is not None else "", why)
        out.append({"end": y["end"], "months": y["months"], "short": short, "cells": cells})
    for i, y in enumerate(out):
        p = out[i - 1] if i and kfin.follows(rows[i - 1], rows[i]) else None
        y["split"], y["deep"] = None, None
        a = p and [p["cells"][k]["v"] for k in FACTORS]
        b = [y["cells"][k]["v"] for k in FACTORS]
        if p and None not in a and None not in b and p["cells"]["roe"]["v"] is not None and y["cells"]["roe"]["v"] is not None:
            parts = split(a, b)
            y["split"] = {"from": p["cells"]["roe"]["v"], "to": y["cells"]["roe"]["v"], "parts": dict(zip(FACTORS, parts))}
            five = ("tb", "ib", "opm", "tat", "lev")
            a5, b5 = [p["cells"][k]["v"] for k in five], [y["cells"][k]["v"] for k in five]
            if None not in a5 and None not in b5:
                y["deep"] = dict(zip(five, split(a5, b5)))
    return out


def say(rs):
    """가장 최근 변화 한 문장 — 사실만 적는다."""
    y = rs[-1] if rs else None
    if not y or not y["split"]:
        return None
    s, p = y["split"], y["split"]["parts"]
    d = s["to"] - s["from"]
    big = max(p, key=lambda k: abs(p[k]))
    pp = lambda v: "0.0%p" if abs(v) < 0.0005 else f"{v * 100:+.1f}%p".replace("-", "−")
    txt = " · ".join(f"{RN[k].split(' ')[0]} {pp(p[k])}" for k in FACTORS)
    return (f"ROE {s['from'] * 100:.1f}% → {s['to'] * 100:.1f}% ({pp(d)}) = {txt}. 가장 크게 움직인 요인은 {RN[big]}입니다.")


def build(sr, keep=5):
    """주요계정 여러 해 → 화면에 줄 결과 (연결·별도 × 평균·기말)."""
    out = {"corp": sr["corp"], "fs": {}, "ratios": [dict(zip(("k", "name", "f", "unit", "say"), r)) for r in RATIOS], "notes": []}
    for fs in ("CFS", "OFS"):
        rows = sr[fs]
        if not rows:
            continue
        views = {}
        for mode in ("avg", "end"):
            rs = ratios(rows, mode == "avg")
            views[mode] = {"years": rs[-keep:], "say": say(rs)}
        shown = rows[-keep:]
        base = [{"k": k, "name": n, "vals": [y["vals"][k] for y in shown], "evs": [kfin.ev(y, fs, k) for y in shown]} for k, n, *_ in kfin.KEYS]
        evs = [{r[0]: kfin.ev(y, fs, *USES[r[0]]) for r in RATIOS} for y in shown]
        out["fs"][fs] = {"name": kfin.FS[fs], "ends": [y["end"] for y in shown], "months": [y["months"] for y in shown], "cur": shown[-1]["cur"], "base": base, "evs": evs, "views": views,
                         "all": [{"end": y["end"], "months": y["months"], "vals": y["vals"]} for y in rows]}
        odd = [y["end"][:7] for y in shown if y["months"] not in (None, 12)]
        if odd:
            out["notes"].append(f"{kfin.FS[fs]}: {', '.join(odd)} 결산은 열두 달이 아닙니다 — 한 해로 환산하지 않았으니 회전율과 이익률을 견줄 때 조심하세요.")
        lost = [n for k, n, *_ in kfin.KEYS if all(y["vals"][k] is None for y in shown)]
        if lost:
            out["notes"].append(f"{kfin.FS[fs]}: DART 주요계정에 {', '.join(lost)} 줄이 없습니다 — 그 계정이 드는 비율은 비워 두었습니다"
                                + (" (은행·보험·증권사는 매출액 줄이 없는 일이 많습니다)." if "매출액" in lost else "."))
        if shown[-1]["cur"] != "KRW":
            out["notes"].append(f"{kfin.FS[fs]}: 금액 통화가 {shown[-1]['cur']}입니다.")
    if not out["fs"]:
        out["notes"].append("최근 두 해 사업보고서의 주요계정을 DART에서 찾지 못했습니다 — 사업보고서를 내지 않는 회사이거나, 아직 공시 전이거나, DART가 주요계정을 주지 않는 금융회사(은행·증권·보험 등)일 수 있습니다.")
    return out


def xlsx(res, fs, mode):
    from openpyxl.utils import get_column_letter as L
    F = res["fs"].get(fs)
    if not F:
        raise ValueError("내려받을 결과가 없습니다.")
    rows = F["all"]
    X = kfin.Sheets()
    ws = X.sheet("듀퐁", [30, 40] + [16] * len(rows), "C5")
    X.put(ws, "A1", "재무비율·듀퐁 분해", bold=True, size=14)
    X.text(ws, "A2", f"{res['corp']['corp_name']} · {F['name']}재무제표 · {'평균 잔액(앞 해와 올해의 평균)' if mode == 'avg' else '기말 잔액'} 기준 · 파란 글씨는 DART 주요계정 금액({F['cur']}), 검은 글씨는 수식")
    for j, h in enumerate(["항목", "식"] + [y["end"] for y in rows]):
        X.put(ws, f"{L(j + 1)}4", h, head=True)
    at, r = {}, 5
    for k, n, *_ in kfin.KEYS:
        at[k] = r
        X.put(ws, f"A{r}", n)
        for j, y in enumerate(rows):
            if y["vals"][k] is not None:
                X.put(ws, f"{L(j + 3)}{r}", y["vals"][k], "num", inp=True)
        r += 1
    r += 1
    ra = {}

    def stock(k, j):
        c = L(j + 3)
        return f"AVERAGE({L(j + 2)}{at[k]},{c}{at[k]})" if mode == "avg" else f"{c}{at[k]}"
    src = ratios([dict(y, rc=None, raw={}) for y in rows], mode == "avg")
    for k, n, f, unit, _ in RATIOS:
        ra[k] = r
        X.put(ws, f"A{r}", n, bold=k == "roe")
        X.put(ws, f"B{r}", f, color="6B6C65")
        for j in range(len(rows)):
            cell = src[j]["cells"][k]
            c = L(j + 3)
            if cell["v"] is None:
                X.put(ws, f"{c}{r}", cell["why"], color="9A600C", size=8, wrap=True)
                continue
            e = {"roe": lambda: f"={c}{at['ni']}/{stock('equity', j)}", "npm": lambda: f"={c}{at['ni']}/{c}{at['rev']}", "tat": lambda: f"={c}{at['rev']}/{stock('assets', j)}",
                 "lev": lambda: f"={stock('assets', j)}/{stock('equity', j)}", "opm": lambda: f"={c}{at['op']}/{c}{at['rev']}", "ib": lambda: f"={c}{at['pbt']}/{c}{at['op']}",
                 "tb": lambda: f"={c}{at['ni']}/{c}{at['pbt']}", "roa": lambda: f"={c}{at['ni']}/{stock('assets', j)}", "grow": lambda: f"={c}{at['rev']}/{L(j + 2)}{at['rev']}-1",
                 "debt": lambda: f"={c}{at['liab']}/{c}{at['equity']}", "cur": lambda: f"={c}{at['ca']}/{c}{at['cl']}", "eqr": lambda: f"={c}{at['equity']}/{c}{at['assets']}"}[k]()
            X.put(ws, f"{c}{r}", e, "pct2" if unit == "%" else "num2", bold=k == "roe")
        r += 1
    r += 1
    X.put(ws, f"A{r}", "앞 해와 견준 ROE 변화", bold=True)
    X.put(ws, f"B{r}", "세 요인의 몫 = 바꾸는 순서 여섯 가지의 평균", color="6B6C65")
    r0 = r + 1
    for q, (k, n) in enumerate((("d", "ROE 변화"), ("npm", "순이익률 몫"), ("tat", "총자산회전율 몫"), ("lev", "재무레버리지 몫"), ("chk", "맞춤 (몫의 합 − 변화)"))):
        X.put(ws, f"A{r0 + q}", n)
        for j in range(1, len(rows)):
            if not src[j]["split"]:
                continue
            p, c = L(j + 2), L(j + 3)
            if k == "d":
                e = f"={c}{ra['roe']}-{p}{ra['roe']}"
            elif k == "chk":
                e = f"=ROUND(SUM({c}{r0 + 1}:{c}{r0 + 3})-{c}{r0},10)"
            else:
                a, b = [ra[x] for x in FACTORS if x != k]
                d = f"({c}{ra[k]}-{p}{ra[k]})"
                e = f"={d}*(({p}{a}*{p}{b}+{c}{a}*{c}{b})/3+({p}{a}*{c}{b}+{c}{a}*{p}{b})/6)"
            X.put(ws, f"{c}{r0 + q}", e, "pct2")
    r = r0 + 6
    for s in criteria()["how"]:
        X.put(ws, f"A{r}", "· " + s, color="6B6C65", size=9)
        r += 1
    return X.bytes(), kfin.fname("재무비율_듀퐁", res["corp"]["corp_name"], F["name"])


def criteria():
    return {
        "ratios": [dict(zip(("k", "name", "f", "unit", "say"), r)) for r in RATIOS],
        "how": ["ROE = 순이익률 × 총자산회전율 × 재무레버리지. 매출과 자산이 위아래로 지워져 당기순이익 ÷ 자본총계가 됩니다.",
                "평균 잔액 기준은 자산·자본에 앞 해와 올해 기말의 평균을 씁니다 (손익은 한 해 동안의 금액이라서). 기말 잔액 기준으로 바꿔 볼 수 있습니다.",
                "ROE 변화의 몫은 세 요인을 바꾸는 순서 여섯 가지의 평균입니다 — 어느 요인을 먼저 바꿔도 같은 답이 나오고, 세 몫을 더하면 변화와 정확히 같습니다.",
                "당기순이익과 자본총계는 비지배지분을 포함한 총액입니다 (DART 주요계정에 지배주주 몫이 따로 없음). 회사가 공시하는 ROE와 다를 수 있습니다.",
                "자본총계가 0 이하이면 ROE·레버리지·부채비율을, 세 이익 가운데 하나라도 0 이하이면 세금·이자 부담 나누기를 계산하지 않습니다.",
                "같은 해가 두 보고서에 있으면 나중 보고서의 금액을 씁니다 (재작성됐다면 재작성 뒤 금액).",
                "DART 자료에 한 계정이 빠진 해는 그다음 사업보고서에 전기로 실린 같은 해 금액을 옮깁니다. 거기에도 없으면 비워 둡니다."],
        "read": "DART 주요계정 — 회사마다 사업보고서 두 개(최근 것과 세 해 앞의 것), 조회 2~4회. [근거]를 누르면 사업보고서 원문에서 그 금액을 찾아 칠합니다.",
        "skip": ["비율이 좋은지 나쁜지의 판정 (업종·회사 사정에 따라 다름 — 다른 회사와 견주려면 ㉒ 동종 회사 비교)",
                 "일회성 손익을 뺀 순이익, 지배주주 몫 ROE", "분기·반기 실적 (사업보고서만 봅니다)"],
    }


def run(corp_code):
    return build(kfin.series(corp_code))


def route(method, path, q, body):
    if path == "/api/dupont/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    cc = str(st.get("corp_code") or "")
    if not re.fullmatch(r"\d{8}", cc):
        raise ValueError("회사를 먼저 찾아 주세요.")
    if path == "/api/dupont/run":
        return 200, run(cc), JSON, None
    if path == "/api/dupont/xlsx":
        data, name = xlsx(run(cc), "OFS" if st.get("fs") == "OFS" else "CFS", "end" if st.get("mode") == "end" else "avg")
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
