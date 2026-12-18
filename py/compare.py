"""㉒ 동종 회사 비교 — 여러 회사의 비율을 나란히 놓고 대상 회사가 무리의 어디에 있는지 본다 (분석적 절차의 기대값 자리).

  · 회사마다 DART 주요계정(사업보고서 하나 = 세 해)을 읽어 ㉑과 같은 식으로 비율을 낸다. 비교회사는 사용자가 고른다 — 이 화면이 정하지 않는다.
  · 대상 회사의 비율을 나머지 회사들의 중앙값·범위와 견준다. 중앙값과 사분위수에는 대상 회사를 넣지 않는다.
  · '크게 벗어남' = 나머지 회사들의 사분위 범위(Q3−Q1)의 1.5배를 양쪽으로 더한 울타리 밖 (비교회사가 네 곳 이상일 때만).
    '범위 밖' = 나머지 회사들의 가장 작은 값보다 작거나 가장 큰 값보다 큼. 둘 다 이상하다는 판정이 아니라 물어볼 자리를 고르는 표시다.
  · 변화 보기는 앞 해 비율과의 차이를 같은 방식으로 견준다.
"""

import json
import re
import statistics
from urllib.parse import quote

import dupont
import kfin

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX = 15
FENCE = 1.5
MIN_FENCE = 4
SHOW = ["grow", "opm", "npm", "roe", "roa", "tat", "debt", "cur"]
META = {r[0]: dict(zip(("k", "name", "f", "unit", "say"), r)) for r in dupont.RATIOS}


def one(corp_code, fs="auto"):
    """한 회사 → {corp, fs, rows: 오래된 해 → 최근 해} 또는 {corp, why}. fs: auto(연결, 없으면 별도) · CFS · OFS"""
    sr = kfin.series(corp_code, calls=1)
    pick = fs if fs in ("CFS", "OFS") else ("CFS" if sr["CFS"] else "OFS")
    rows = sr[pick]
    if not rows:
        other = kfin.FS["OFS" if pick == "CFS" else "CFS"] if sr["CFS"] or sr["OFS"] else None
        return {"corp": sr["corp"], "why": f"{kfin.FS[pick]}재무제표가 없음 ({other}만 있음)" if other else "최근 두 해 사업보고서의 주요계정을 DART에서 찾지 못함"}
    return {"corp": sr["corp"], "fs": pick, "rows": rows}


def quart(xs):
    """사분위수 — 엑셀 QUARTILE.INC와 같은 방식."""
    if len(xs) < 2:
        return (xs[0], xs[0]) if xs else (None, None)
    q = statistics.quantiles(xs, n=4, method="inclusive")
    return q[0], q[2]


def place(v, others):
    """대상 값 v와 나머지 값들 → {med, lo, hi, q1, q3, n, rank, flag, side}"""
    xs = sorted(x for x in others if x is not None)
    out = {"n": len(xs), "med": None, "lo": None, "hi": None, "q1": None, "q3": None, "rank": None, "flag": None, "side": None}
    if not xs:
        return out
    q1, q3 = quart(xs)
    out.update(med=statistics.median(xs), lo=xs[0], hi=xs[-1], q1=q1, q3=q3)
    if v is None:
        return out
    out["rank"] = 1 + sum(x > v for x in xs)
    tiny = 1e-12 * max(1.0, abs(v), abs(xs[0]), abs(xs[-1]))
    out["side"] = "high" if v > xs[-1] + tiny else "low" if v < xs[0] - tiny else None
    w = FENCE * (q3 - q1)
    if out["side"] and len(xs) >= MIN_FENCE and (v > q3 + w + tiny or v < q1 - w - tiny):
        out["flag"] = "far"
    elif out["side"] and len(xs) > 1:
        out["flag"] = "out"
    return out


def table(cos, avg=True, back=0):
    """회사들(첫 회사가 대상) → 표. back=1이면 한 해 전 기준."""
    good, gone = [], []
    for n, c in enumerate(cos):
        why = c.get("why") or ("그 해의 자료가 없음" if len(c["rows"]) - 1 - back < 0 else None)
        if why and not n:
            raise ValueError(f"대상 회사 {c['corp']['corp_name']}: {why}")
        if why:
            gone.append({"corp": c["corp"], "why": why})
            continue
        rs, rows = dupont.ratios(c["rows"], avg), c["rows"]
        i = len(rs) - 1 - back
        prev = rs[i - 1] if i and kfin.follows(rows[i - 1], rows[i]) else None
        cells, diff = {}, {}
        for k in SHOW:
            a, p = rs[i]["cells"][k], prev["cells"][k] if prev else None
            cells[k] = dict(a, ev=kfin.ev(rows[i], c["fs"], *dupont.USES[k]))
            both = a["v"] is not None and p is not None and p["v"] is not None
            diff[k] = {"v": a["v"] - p["v"] if both else None, "why": None if both else (a["why"] or (p and p["why"]) or "앞 해 비율이 없음"),
                       "f": "" if not both else f"{a['v'] * 100:.1f}% − {p['v'] * 100:.1f}%" if META[k]["unit"] == "%" else f"{a['v']:.2f} − {p['v']:.2f}"}
        good.append({"corp": c["corp"], "fs": kfin.FS[c["fs"]], "end": rows[i]["end"], "months": rows[i]["months"], "cur": rows[i]["cur"],
                     "size": {"rev": rows[i]["vals"]["rev"], "assets": rows[i]["vals"]["assets"]}, "cells": cells, "diff": diff})
    out = {"ratios": [META[k] for k in SHOW], "cos": good, "gone": gone, "notes": [], "stat": {"cells": {}, "diff": {}}}
    for view in ("cells", "diff"):
        for k in SHOW:
            vs = [c[view][k]["v"] for c in good]
            out["stat"][view][k] = place(vs[0], vs[1:])
            for j, c in enumerate(good):
                c[view][k]["flag"] = place(vs[j], vs[:j] + vs[j + 1:])["flag"] == "far"
    t = good[0]
    off = [c for c in good if c["end"][5:] != t["end"][5:]]
    if off:
        out["notes"].append("결산일이 대상 회사와 다른 회사: " + ", ".join(f"{c['corp']['corp_name']} {c['end']}" for c in off) + ".")
    late = [c for c in good if c["end"][:4] != t["end"][:4]]
    if late:
        out["notes"].append("결산 연도가 대상 회사와 다른 회사: " + ", ".join(f"{c['corp']['corp_name']} {c['end']}" for c in late) + " — 같은 해끼리 견준 것이 아닙니다.")
    mix = [c for c in good if c["fs"] != t["fs"]]
    if mix:
        out["notes"].append("연결과 별도가 섞여 있습니다: " + ", ".join(f"{c['corp']['corp_name']} {c['fs']}" for c in mix) + f" (대상 회사는 {t['fs']}).")
    d0 = re.sub(r"\D", "", str(t["corp"].get("induty_code") or ""))[:2]
    far = [c["corp"]["corp_name"] for c in good[1:] if d0 and re.sub(r"\D", "", str(c["corp"].get("induty_code") or ""))[:2] != d0]
    if far:
        out["notes"].append(f"DART 업종 코드의 중분류가 대상 회사({d0})와 다른 회사: {', '.join(far)} — 견줄 만한 회사인지 확인하세요.")
    odd = [c["corp"]["corp_name"] for c in good if c["months"] not in (None, 12)]
    if odd:
        out["notes"].append(f"사업연도가 열두 달이 아닌 회사: {', '.join(odd)} — 한 해로 환산하지 않았습니다.")
    if len({c["cur"] for c in good}) > 1:
        out["notes"].append("금액 통화가 다른 회사가 있습니다 — 비율은 견줄 수 있지만 매출·자산 크기는 견줄 수 없습니다.")
    n = len(good) - 1
    if n < MIN_FENCE:
        out["notes"].append(f"비교회사가 {n}곳이라 '크게 벗어남'은 가리지 않습니다 ({MIN_FENCE}곳 이상 필요) — 범위 안팎만 봅니다.")
    return out


def xlsx(cos, avg=True, back=0):
    from openpyxl.utils import get_column_letter as L
    t = table(cos, avg, back)
    use = [c for c in cos if not c.get("why") and len(c["rows"]) - 1 - back >= 0]
    X, n = kfin.Sheets(), len(use)
    keys = [k for k, *_ in kfin.KEYS]
    ws = X.sheet("견줌", [26, 34, 14, 14, 14, 14, 14, 14, 8, 8, 16], "A5")
    wr = X.sheet("비율", [26, 12] + [14] * len(SHOW), "C5")
    wm = X.sheet("금액", [26, 10, 8, 12] + [17] * (len(keys) * 2), "E5")
    X.put(wm, "A1", "DART 주요계정 금액", bold=True, size=14)
    X.put(wm, "A2", "파란 글씨 = 공시 금액 (원 단위, 통화가 다르면 알림에 적음). 없는 계정은 빈칸입니다.", color="6B6C65")
    for j, h in enumerate(["회사", "종목코드", "기준", "결산일"]):
        X.put(wm, f"{L(j + 1)}4", h, head=True)
    col = {}
    for j, k in enumerate(keys):
        for q, w in enumerate(("올해", "앞 해")):
            c = col[(k, q)] = L(5 + j * 2 + q)
            X.put(wm, f"{c}4", f"{kfin.NAME[k]} {w}", head=True)
    X.put(wr, "A1", "비율", bold=True, size=14)
    X.put(wr, "A2", "자산·자본은 " + ("앞 해와 올해 기말의 평균" if avg else "올해 기말") + " (부채비율·유동비율은 기말). 계산하지 않은 칸은 까닭을 적었습니다.", color="6B6C65")
    X.put(wr, "A4", "회사", head=True)
    X.put(wr, "B4", "결산일", head=True)
    for j, k in enumerate(SHOW):
        X.put(wr, f"{L(j + 3)}4", META[k]["name"], head=True)
    for i, c in enumerate(use):
        r, rows = 5 + i, c["rows"]
        at = len(rows) - 1 - back
        y = rows[at]
        p = rows[at - 1] if at and kfin.follows(rows[at - 1], y) else None
        X.text(wm, f"A{r}", c["corp"]["corp_name"], bold=i == 0)
        X.text(wm, f"B{r}", c["corp"]["stock_code"] or "")
        X.put(wm, f"C{r}", kfin.FS[c["fs"]])
        X.put(wm, f"D{r}", y["end"])
        for k in keys:
            for q, src in enumerate((y, p)):
                if src and src["vals"][k] is not None:
                    X.put(wm, f"{col[(k, q)]}{r}", src["vals"][k], "num", inp=True)
        X.put(wr, f"A{r}", f"=금액!A{r}", bold=i == 0)
        X.put(wr, f"B{r}", f"=금액!D{r}")

        def m(k, q=0):
            return f"금액!{col[(k, q)]}{r}"

        def s(k):
            return f"AVERAGE({m(k, 1)},{m(k)})" if avg else m(k)
        F = {"grow": f"={m('rev')}/{m('rev', 1)}-1", "opm": f"={m('op')}/{m('rev')}", "npm": f"={m('ni')}/{m('rev')}", "roe": f"={m('ni')}/{s('equity')}",
             "roa": f"={m('ni')}/{s('assets')}", "tat": f"={m('rev')}/{s('assets')}", "debt": f"={m('liab')}/{m('equity')}", "cur": f"={m('ca')}/{m('cl')}"}
        for j, k in enumerate(SHOW):
            cell = t["cos"][i]["cells"][k]
            if cell["v"] is None:
                X.put(wr, f"{L(j + 3)}{r}", cell["why"], color="9A600C", size=8, wrap=True)
            else:
                X.put(wr, f"{L(j + 3)}{r}", F[k], "pct" if META[k]["unit"] == "%" else "num2", bold=i == 0)
    X.put(ws, "A1", "대상 회사와 비교회사 견줌", bold=True, size=14)
    X.text(ws, "A2", f"대상: {use[0]['corp']['corp_name']} · 비교회사 {n - 1}곳 · 중앙값과 사분위수에 대상 회사는 넣지 않음 · 울타리 = Q1 − {FENCE}×(Q3−Q1) ~ Q3 + {FENCE}×(Q3−Q1)")
    for j, h in enumerate(["비율", "식", "대상 회사", "중앙값", "가장 작음", "Q1", "Q3", "가장 큼", "곳 수", "순위", "표시"]):
        X.put(ws, f"{L(j + 1)}4", h, head=True)
    for j, k in enumerate(SHOW):
        r, c, fmt = 5 + j, L(j + 3), "pct" if META[k]["unit"] == "%" else "num2"
        rng, me = f"비율!${c}$6:${c}${max(4 + n, 6)}", f"비율!{c}5"
        X.put(ws, f"A{r}", META[k]["name"])
        X.put(ws, f"B{r}", META[k]["f"], color="6B6C65")
        X.put(ws, f"C{r}", f"={me}", fmt, bold=True)
        if t["stat"]["cells"][k]["n"]:
            for q, e in zip("DEFGH", (f"=MEDIAN({rng})", f"=MIN({rng})", f"=QUARTILE({rng},1)", f"=QUARTILE({rng},3)", f"=MAX({rng})")):
                X.put(ws, f"{q}{r}", e, fmt)
            X.put(ws, f"I{r}", f"=COUNT({rng})")
            if t["cos"][0]["cells"][k]["v"] is not None:
                X.put(ws, f"J{r}", f'=1+COUNTIF({rng},">"&C{r})')
                X.put(ws, f"K{r}", f'=IF(AND(I{r}>1,OR(C{r}>H{r}+1E-12,C{r}<E{r}-1E-12)),IF(AND(I{r}>={MIN_FENCE},OR(C{r}>G{r}+{FENCE}*(G{r}-F{r})+1E-12,C{r}<F{r}-{FENCE}*(G{r}-F{r})-1E-12)),"크게 벗어남","범위 밖"),"")')
    r = 6 + len(SHOW)
    for x in t["notes"] + [f"{g['corp']['corp_name']}: 넣지 않음 — {g['why']}" for g in t["gone"]] + criteria()["how"]:
        X.text(ws, f"A{r}", "· " + x, color="6B6C65", size=9)
        r += 1
    return X.bytes(), kfin.fname("동종회사비교", use[0]["corp"]["corp_name"], t["cos"][0]["end"][:7])


def criteria():
    return {"ratios": [META[k] for k in SHOW], "max": MAX,
            "how": ["맨 앞에 넣은 회사가 대상 회사입니다. 중앙값·사분위수·범위는 나머지 회사들로만 냅니다.",
                    f"'크게 벗어남' = 나머지 회사들의 사분위 범위(Q3−Q1)의 {FENCE}배를 양쪽에 더한 울타리 밖 (비교회사 {MIN_FENCE}곳 이상일 때만). '범위 밖' = 나머지 회사들의 최솟값보다 작거나 최댓값보다 큼.",
                    "이 문턱은 통계에서 널리 쓰는 어림 기준이며 감사기준서가 정한 숫자가 아닙니다 — 조사할 차이금액은 감사팀이 따로 정합니다.",
                    "연결재무제표가 있으면 연결, 없으면 별도를 씁니다 (별도만 보기로 바꿀 수 있음). 섞이면 알립니다.",
                    "회사마다 가장 최근 사업보고서를 씁니다. 결산일·결산 연도·업종 코드가 다르면 알립니다."],
            "read": "DART 기업개황과 주요계정(사업보고서 하나 = 세 해) — 회사마다 2회 조회.",
            "skip": ["비교회사를 골라 주는 일 (DART에는 업종별 회사 목록이 없음 — 회사가 사업보고서에 적은 경쟁사나 평가보고서의 유사기업을 넣으세요)",
                     "업종마다 다른 지표 (수주잔고·가동률·점포당 매출처럼 주요계정에 없는 것)", "회계정책 차이(개발비 자산화·리스·재고 평가방법)를 맞추는 조정"]}


def _codes(st):
    cs = list(dict.fromkeys(str(c) for c in st.get("codes") or []))
    if any(not re.fullmatch(r"\d{8}", c) for c in cs):
        raise ValueError("회사 코드 형식 오류")
    if len(cs) < 2:
        raise ValueError("대상 회사와 비교회사를 합해 두 곳 이상 넣어 주세요.")
    if len(cs) > MAX:
        raise ValueError(f"한 번에 {MAX}곳까지 견줄 수 있습니다.")
    return cs


def route(method, path, q, body):
    if path == "/api/compare/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    fs = st.get("fs") or "auto"
    if path == "/api/compare/one":
        cc = str(st.get("corp_code") or "")
        if not re.fullmatch(r"\d{8}", cc):
            raise ValueError("회사 코드 형식 오류")
        c = one(cc, fs)
        return 200, {"corp": c["corp"], "why": c.get("why")}, JSON, None
    if path not in ("/api/compare/table", "/api/compare/xlsx"):
        return 404, {"error": "not found"}, JSON, None
    cos = [one(c, fs) for c in _codes(st)]
    avg, back = st.get("mode") != "end", 1 if st.get("back") else 0
    if path == "/api/compare/table":
        return 200, table(cos, avg, back), JSON, None
    data, name = xlsx(cos, avg, back)
    return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
