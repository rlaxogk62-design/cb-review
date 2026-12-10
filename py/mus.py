"""표본감사(MUS) 계산 — 법인 MUS 엑셀(v6)의 MUS 시트 수식과 매크로 세 개(표본수·표본추출·모집단평가)를 옮긴 것.

넣는 것: 모집단 금액 목록, 계획 값(PM·고유위험·통제의존·분석적절차·기타추가증거·β·기대오류 비율), 시드, 뽑힌 건의 확인금액.
돌려주는 것: TM·조정 β·표본수·간격·뽑힌 행·표본 합계·평가(UEL·결론).

- 표준 라이브러리만 쓴다(웹 Pyodide에서도 같은 파일이 돈다). 감마 분포는 직접 계산한다(엑셀 GAMMA.DIST·GAMMA.INV).
- 바깥을 부르지 않고, 받은 값을 저장하지 않는다. 난수는 new_seed() 한 곳에서만 쓴다.
- rule="fixed"(기본)는 엑셀의 알려진 결함을 고친 규칙, rule="excel"은 엑셀과 같은 규칙(엑셀 대조용). 다른 곳은 FIXES.
- 엑셀 칸은 MUS!C11처럼 적었다. 매크로는 Module1 PoissonSample, Module2 표본수_Click·표본목록_생성·모집단평가_Click.
"""
import hashlib
import math
import random
from decimal import ROUND_HALF_UP, ROUND_UP, Decimal

VERSION = "mus-1"

IR = ("유의적", "높음", "낮음")
CRS = ("미의존", "의존")
SAP = ("미수행", "수행")
OFE = ("활용불가능", "활용가능")
BETA = (0.05, 0.10)
RATIO = (0.0, 0.05, 0.10, 0.125, 0.15, 0.20)
CHOICES = {"ir": IR, "crs": CRS, "sap": SAP, "ofe": OFE, "beta": BETA, "ratio": RATIO}
LABEL = {"pm": "PM(수행중요성)", "ir": "고유위험수준", "crs": "통제의존여부", "sap": "실증적 분석적절차 수행여부",
         "ofe": "기타추가증거", "beta": "부당수용위험 β", "ratio": "TM 대비 기대오류 비율"}
CELL = {"account": "MUS!B5", "pm": "MUS!C5", "ir": "MUS!D5", "crs": "MUS!E5", "sap": "MUS!F5", "ofe": "MUS!G5",
        "beta": "MUS!D13", "ratio": "MUS!E12"}
DEFAULTS = {"ir": "유의적", "crs": "미의존", "sap": "미수행", "ofe": "활용불가능", "beta": 0.05, "ratio": 0.20}
N_CAP = 20000
RF_DIGITS = 7
NO_DIFF, OVER = -20000, -10000
EXCEL_ROWS = 10

FIXES = (
    ("추출 조건", "엑셀: 간격 ≥ From 그리고 간격 ≤ To(추출!C2). 간격이 정수가 아니면 중간부터 한 건도 안 뽑힐 수 있음",
     "To ≥ 간격으로 고름. 간격이 정수면 엑셀과 같은 표본"),
    ("음수·0원 행", "엑셀: 그대로 누적(음수는 누적을 되돌리고 모집단 합계를 줄임)",
     "모집단에서 떼어 '제외'로 따로 보여 줌"),
    ("과소계상", "엑셀: 확인금액이 장부금액보다 크면 음수 오류율로 UEL을 줄임",
     "UEL에 넣지 않고 따로 보여 줌"),
    ("오류 건수", "엑셀: 평가표가 10줄(MUS!C26:D35)", "건수 제한 없음"),
    ("정렬", "엑셀: [모집단평가] 버튼을 눌러야 오류율이 큰 순서로 RF 증분을 붙임", "넣는 즉시 정렬"),
    ("시드", "엑셀: [표본수]를 누를 때마다 시드를 새로 뽑아 표본 목록과 어긋날 수 있음",
     "표본을 정하는 값(금액들·간격)이 그대로면 시드와 표본을 유지하고, 바뀌면 새로 뽑아 기록"),
)


def _d15(x):
    """엑셀이 수를 다루는 자리(유효숫자 15자리)의 십진 표기."""
    return Decimal(format(float(x), ".15g"))


def xround(x, digits=0):
    """엑셀 ROUND — 유효숫자 15자리로 본 값을 0.5에서 0과 먼 쪽으로 반올림 (엑셀 ROUND(2.675,2) = 2.68과 같은 방식)."""
    return float(_d15(x).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP))


def roundup0(x):
    """엑셀 ROUNDUP(x, 0) — 유효숫자 15자리로 본 값을 0과 먼 쪽으로 올림."""
    return float(_d15(x).to_integral_value(rounding=ROUND_UP))


def gamma_p(a, x):
    """정규화 하위 불완전 감마 P(a, x) = 엑셀 GAMMA.DIST(x, a, 1, TRUE) (= VBA GammaDist(x, a, 1, True))."""
    if x <= 0:
        return 0.0
    lead = math.exp(a * math.log(x) - x - math.lgamma(a))
    if x < a + 1:
        ap, term = a, 1.0 / a
        total = term
        for _ in range(100000):
            ap += 1
            term *= x / ap
            total += term
            if abs(term) <= abs(total) * 2.3e-16:
                break
        return total * lead
    tiny = 1e-300
    b = x + 1 - a
    c, d = 1 / tiny, 1 / b
    h = d
    for i in range(1, 100000):
        an = -i * (i - a)
        b += 2
        d = an * d + b
        d = tiny if abs(d) < tiny else d
        c = b + an / c
        c = tiny if abs(c) < tiny else c
        d = 1 / d
        step = d * c
        h *= step
        if abs(step - 1) <= 2.3e-16:
            break
    return 1.0 - lead * h


def gamma_inv(p, a):
    """엑셀 GAMMA.INV(p, a, 1) — P(a, x) = p 인 x. 모양 1이면 지수분포라 식으로 바로 낸다."""
    if not 0 < p < 1 or a <= 0:
        raise ValueError("GAMMA.INV 범위 밖")
    if a == 1:
        return -math.log1p(-p)
    lo, hi = 0.0, a + 1.0
    while gamma_p(a, hi) < p:
        lo, hi = hi, hi * 2
    x, lg = (lo + hi) / 2, math.lgamma(a)
    for _ in range(400):
        f = gamma_p(a, x) - p
        if f == 0:
            return x
        if f < 0:
            lo = x
        else:
            hi = x
        dens = math.exp((a - 1) * math.log(x) - x - lg)
        nx = x - f / dens if dens > 0 else (lo + hi) / 2
        if not lo < nx < hi:
            nx = (lo + hi) / 2
        if abs(nx - x) <= 4e-16 * x:
            return nx
        x = nx
    return x


def rf(beta_adj, k):
    """신뢰도계수 — MUS!G25:G35 = ROUND(GAMMA.INV(1-조정β, 1+k, 1), 7). k = 오류 순번(0 = 오류 없음)."""
    return xround(gamma_inv(1 - beta_adj, 1 + k), RF_DIGITS)


def rf_table(betas=(0.01, 0.05, 0.1, 0.15, 0.2, 0.25, 0.3, 0.37, 0.5), ks=range(21), digits=2):
    """Notes!E5:M25 — 과대계상 오류 건수 k(0~20) × β 의 신뢰계수 표 (소수 2자리)."""
    return {(b, k): xround(gamma_inv(1 - b, 1 + k), digits) for b in betas for k in ks}


def adr(ir, ofe):
    """허용가능적발위험 — MUS!K5 = IF(OFE="활용불가능",IR,IF(IR="유의적","높음",IF(IR="높음","낮음","min")))."""
    if ofe == "활용불가능":
        return ir
    return {"유의적": "높음", "높음": "낮음"}.get(ir, "min")


def tm_factor(adr_):
    """MUS!C11의 PM 배수: ADR 유의적 0.7 · 낮음 1.3 · min 3 · 그 밖(높음) 1."""
    return 0.7 if adr_ == "유의적" else 1.3 if adr_ == "낮음" else 3 if adr_ == "min" else 1


def tm(pm, adr_):
    """허용가능오류액 — MUS!C11 = IF(ADR="유의적",PM*0.7,IF(ADR="낮음",PM*1.3,IF(ADR="min",PM*3,PM)))."""
    f = tm_factor(adr_)
    return pm * f if f != 1 else pm


def e2(crs):
    """MUS!E2 = IF(crs="미의존",1,IF(crs="의존",2.5,1.5))."""
    return 1 if crs == "미의존" else 2.5 if crs == "의존" else 1.5


def f2(sap):
    """MUS!F2 = IF(SAP="미수행",0,IF(SAP="수행",2,1))."""
    return 0 if sap == "미수행" else 2 if sap == "수행" else 1


def adj_beta(beta, crs, sap):
    """조정 β — MUS!E13 = 베타*E2*((20/10)^0.5)^F2. 엑셀과 같은 순서로 곱한다."""
    return beta * e2(crs) * ((20 / 10) ** 0.5) ** f2(sap)


def sample_size(risk, pe, pt):
    """표본수 — VBA PoissonSample(risk, pE, pT) 그대로: 시작값 ROUNDUP(−ln(risk)/pT, 0)에서
    GAMMA.DIST(n·pT, 1 + pE·n, 1, TRUE) ≥ 1 − risk 가 될 때까지 1씩 늘린다(n ≤ 20,000인 동안).
    → (n, None) 또는 (None, 까닭). 까닭 'range'는 엑셀 #NUM, 'notfound'는 #N/A."""
    if risk <= 0 or risk >= 1 or pe < 0 or pe >= 1 or pt <= 0 or pt >= 1:
        return None, "range"
    n = roundup0(-math.log(risk) / pt)
    while gamma_p(1 + pe * n, n * pt) < 1 - risk and n <= N_CAP:
        n += 1
    if gamma_p(1 + pe * n, n * pt) >= 1 - risk:
        return int(n), None
    return None, "notfound"


def size_check(risk, pe, pt, n):
    """조서 검산용: n에서 조건을 만족하는지, n−1에서는 못 미치는지."""
    ok = gamma_p(1 + pe * n, n * pt) >= 1 - risk
    below = n <= 1 or gamma_p(1 + pe * (n - 1), (n - 1) * pt) < 1 - risk
    return ok, below


def population(amounts, rule="fixed"):
    """모집단 금액 목록 → 계산에 쓰는 행과 떼어 낸 행.
    amounts: 행마다 금액(숫자) 또는 None(읽지 못한 칸). 금액은 원 단위 정수만 받는다(소수가 있으면 멈춤).
    fixed: 음수·0원 행을 떼어 낸다. excel: 엑셀처럼 그대로 둔다(0원은 뽑히지 않고, 음수는 누적을 되돌림).
    count = 표본 대상 행 수(뽑기·PV에 쓰는 행), total = 넣은 행 수(떼어 낸 행 포함 — 엑셀 MUS!D10처럼 화면·조서의 모집단 건수)."""
    bad, frac, used, excluded = [], [], [], []
    for i, a in enumerate(amounts):
        if a is None or isinstance(a, bool) or not isinstance(a, (int, float)) or not math.isfinite(a):
            bad.append(i)
            continue
        if a != int(a):
            frac.append(i)
            continue
        a = int(a)
        if rule == "fixed" and a <= 0:
            excluded.append({"i": i, "amount": a, "why": "음수" if a < 0 else "0원"})
            continue
        used.append((i, a))
    pv = sum(a for _, a in used)
    return {"used": used, "excluded": excluded, "bad": bad, "frac": frac, "pv": pv, "count": len(used), "total": len(used) + len(excluded),
            "ex_count": len(excluded), "ex_sum": sum(x["amount"] for x in excluded)}


def draw_key(used, interval, rule):
    """표본을 정하는 값 묶음(금액 열의 값들·간격·규칙)의 지문 — 같으면 같은 시드로 같은 표본이 나온다."""
    h = hashlib.sha1()
    h.update(f"{rule}|{interval!r}|".encode())
    for i, a in used:
        h.update(f"{i}:{a},".encode())
    return h.hexdigest()[:16]


def seed_top(interval):
    """시드의 위쪽 끝 = 간격의 정수 부분 (엑셀 RandBetween(1, 간격))."""
    return int(math.floor(interval))


def new_seed(interval, rng=None):
    """새 시드 — 1 이상, 간격의 정수 부분 이하의 정수. 난수를 쓰는 곳은 여기 하나."""
    top = seed_top(interval)
    if top < 1:
        raise ValueError("간격이 1보다 작아 시드를 뽑을 수 없습니다.")
    return (rng or random.SystemRandom()).randint(1, top)


def select(used, interval, seed, rule="fixed"):
    """뽑힌 행 — 추출!A:C: From = 시드(첫 행)·앞 행이 뽑혔으면 1·아니면 앞 행 To + 1, To = From + 금액 − 1.
    excel: 간격이 From~To 안에 있으면 선택. fixed: To ≥ 간격이면 선택(간격이 정수면 같은 결과, 정수가 아니어도 끊기지 않음).
    → [(행 번호, 금액, From, To), …]"""
    out, f = [], seed
    for i, a in used:
        t = f + a - 1
        hit = t >= interval if rule == "fixed" else f <= interval <= t
        if hit:
            out.append((i, a, f, t))
            f = 1
        else:
            f = t + 1
    return out


def evaluate(items, interval, beta_adj, tm_, rule="fixed"):
    """감사 결과 평가 — MUS!E26:I37·C39와 [모집단평가] 버튼(오류율 내림차순 정렬).
    items: [{"i": 행 번호, "book": 장부금액, "audit": 확인금액}, …] (차이 없는 건이 섞여도 된다).
    E = 장부 − 확인, F = 차이 0이면 −20000·장부 > 간격이면 −10000·아니면 E ÷ 장부,
    I = 장부 > 간격이면 E · E = 0이면 0 · 아니면 간격 × F × (RF_k − RF_k−1). UEL = RF_0 × 간격 + ΣI. 결론: UEL < TM이면 수용.
    fixed는 차이 없는 건을 순위에서 빼고(엑셀에서도 맨 아래로 가 UEL에 영향 없음), 과소계상은 따로 모은다."""
    rows, under, nodiff = [], [], 0
    for it in items:
        c, d = it["book"], it["audit"]
        e = c - d
        if e == 0:
            key, kind = NO_DIFF, "차이없음"
        elif c > interval:
            key, kind = OVER, "간격초과"
        elif c == 0:
            key, kind = math.inf, "장부 0"
        else:
            key, kind = e / c, "오류율"
        r = dict(it, err=e, key=key, kind=kind)
        if rule == "fixed":
            if e < 0:
                r["kind"] = "과소계상"
                under.append(r)
                continue
            if e == 0:
                nodiff += 1
                continue
        rows.append(r)
    rows.sort(key=lambda r: -r["key"])
    rfs = [rf(beta_adj, k) for k in range(len(rows) + 1)]
    bp = rfs[0] * interval
    uel = bp
    for k, r in enumerate(rows, 1):
        inc = rfs[k] - rfs[k - 1]
        if r["book"] > interval:
            contrib = r["err"]
        elif r["err"] == 0 or r["kind"] == "장부 0":
            contrib = 0.0
        else:
            contrib = interval * r["key"] * inc
        r.update(rank=k, rf=rfs[k], inc=inc, contrib=contrib)
        uel += contrib
    return {"rows": rows, "under": under, "nodiff": nodiff, "rf": rfs, "bp": bp, "uel": uel, "accept": uel < tm_,
            "under_sum": sum(r["err"] for r in under), "over_limit": rule == "excel" and len(rows) > EXCEL_ROWS}


def conclusion(accept, tm_):
    """MUS!C39·C40 문장 (C43 = TEXT(C11,"#,##0"))."""
    t = f"{int(xround(tm_, 0)):,}"
    if accept:
        return "Accept the population as fairly stated", f"모집단은 {t}원보다는 과대계상되어 있지않음."
    return "Reject the population as materially misstated", f"모집단은 {t} 원 이상으로 과대계상되어 있음."


def check_inputs(inp):
    """계획 값 점검 → 못 쓰는 칸 [{field, msg}] (PM은 금액이라 기본값이 없다)."""
    errs = []
    pm = inp.get("pm")
    if pm is None or pm == "":
        errs.append({"field": "pm", "msg": "PM을 넣어 주세요."})
    elif isinstance(pm, bool) or not isinstance(pm, (int, float)) or not math.isfinite(pm) or pm <= 0:
        errs.append({"field": "pm", "msg": "PM은 0보다 큰 금액이어야 합니다."})
    for k, opts in CHOICES.items():
        if inp.get(k) not in opts:
            errs.append({"field": k, "msg": f"{LABEL[k]}을(를) 목록에서 골라 주세요."})
    return errs


def design(pv, inp):
    """계획 값과 모집단 합계 → TM·허용오류율·기대오류율·조정 β·표본수·간격 (MUS!K5·C11·D11·D12·E13·C15·C16).
    → (값들, 멈춤) — 멈춤이 있으면 그 아래 값은 넣지 않는다."""
    out = {}
    errs = check_inputs(inp)
    if errs:
        return out, dict(errs[0], all=errs)
    a_ = adr(inp["ir"], inp["ofe"])
    tm_ = tm(float(inp["pm"]), a_)
    pt = tm_ / pv
    pe = pt * inp["ratio"]
    ba = adj_beta(inp["beta"], inp["crs"], inp["sap"])
    out.update(adr=a_, tm=tm_, tm_factor=tm_factor(a_), pt=pt, pe=pe, em=pv * pe, e2=e2(inp["crs"]), f2=f2(inp["sap"]),
               adj_beta=ba, rf0=rf(ba, 0))
    if pt > 1:
        return out, {"field": "pm", "msg": "모집단금액이 TM보다 적은 경우 MUS적용은 적합하지 않습니다."}
    if pt == 1:
        return out, {"field": "pm", "msg": "TM이 모집단 금액과 같아 허용오류율이 100%입니다 — 표본수를 구할 수 없습니다(엑셀은 매크로가 오류로 멈춤)."}
    n, why = sample_size(ba, pe, pt)
    if n is None:
        if why == "notfound":
            return out, {"field": "ratio", "msg": "표본수를 20,001건 안에서 찾지 못했습니다(엑셀 #N/A) — 기대오류 비율이나 PM을 확인해 주세요."}
        return out, {"field": "beta", "msg": "조정 β·기대오류율·허용오류율이 표본수 함수의 범위(0~1) 밖입니다(엑셀 #NUM)."}
    ok_n, below = size_check(ba, pe, pt, n)
    out.update(n=n, interval=pv / n, n_ok=ok_n, n_below=below)
    return out, None


def _audits(audits, amt):
    """확인금액 → 평가에 넣을 건 (뽑힌 행만, 같은 행은 마지막 값). → (건 목록, 버린 건수)"""
    got, dropped = {}, 0
    for a in audits or ():
        i, v = a.get("i"), a.get("audit")
        if i in amt and isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(v):
            got[i] = v
        else:
            dropped += 1
    return [{"i": i, "book": amt[i], "audit": got[i]} for i in amt if i in got], dropped


def _finish(out, amt, audits, completed, rule):
    items, dropped = _audits(audits, amt)
    ev = evaluate(items, out["interval"], out["adj_beta"], out["tm"], rule)
    en, ko = conclusion(ev["accept"], out["tm"])
    missing = len(amt) - len(items)
    status = "최종" if completed and missing == 0 else ("입력 중" if items else "잠정")
    out.update(ok=True, eval=ev, uel=ev["uel"], accept=ev["accept"], conclusion_en=en, conclusion_ko=ko, status=status,
               audits_used=len(items), audits_dropped=dropped, audits_missing=missing,
               complete_blocked=bool(completed and missing))
    return out


def plan(amounts, inp, rule="fixed", seed=None, keep=None, audits=None, completed=False, rng=None):
    """모집단과 계획 값 → 표본 설계·추출·평가를 한 번에 (MUS 시트 위에서 아래까지).
    seed: 사람이 넣은 시드(있으면 그것). keep: (지문, 시드) — 표본을 정하는 값이 같으면 그 시드를 그대로 쓴다.
    audits: [{"i": 행 번호, "audit": 확인금액}, …] — 뽑힌 행만 평가에 들어간다.
    멈추는 곳이 있으면 stop = {field, msg}를 적고 그 아래 값은 비운다(옛 값을 남기지 않는다)."""
    if rule not in ("fixed", "excel"):
        raise ValueError("rule은 fixed 또는 excel")
    out = {"ok": False, "stop": None, "rule": rule, "version": VERSION}
    pop = population(amounts, rule)
    out["pop"] = {k: v for k, v in pop.items() if k != "used"}
    if pop["bad"]:
        out["stop"] = {"field": "amount", "msg": f"금액 열에서 숫자로 읽지 못한 칸이 {len(pop['bad']):,}개 있습니다."}
        return out
    if pop["frac"]:
        out["stop"] = {"field": "amount", "msg": f"원 단위 정수가 아닌 금액이 {len(pop['frac']):,}개 있습니다 — 소수가 있는 금액은 아직 받지 않습니다."}
        return out
    if pop["count"] == 0 or pop["pv"] <= 0:
        out["stop"] = {"field": "amount", "msg": "모집단 금액 합계가 0보다 커야 합니다."}
        return out
    pv = pop["pv"]
    d, stop = design(pv, inp)
    out.update(d)
    if stop:
        out["stop"] = stop
        return out
    interval = out["interval"]
    key = draw_key(pop["used"], interval, rule)
    out["key"] = key
    out["seed_top"] = seed_top(interval)
    if seed is not None:
        if isinstance(seed, bool) or not isinstance(seed, int) or not 1 <= seed <= seed_top(interval):
            out["stop"] = {"field": "seed", "msg": f"시드는 1 이상 {seed_top(interval):,} 이하의 정수여야 합니다(간격의 정수 부분)."}
            return out
        how = "직접 입력"
    elif keep and keep[0] == key and isinstance(keep[1], int) and 1 <= keep[1] <= seed_top(interval):
        seed, how = keep[1], "유지"
    else:
        seed, how = new_seed(interval, rng), "새로 뽑음"
    sel = select(pop["used"], interval, seed, rule)
    s_sum = sum(a for _, a, _, _ in sel)
    out.update(seed=seed, seed_how=how,
               sel=[{"i": i, "amount": a, "from": f, "to": t} for i, a, f, t in sel],
               sample_sum=s_sum, sample_count=len(sel), cov_amt=s_sum / pv, cov_cnt=len(sel) / pop["total"],
               big=sum(1 for _, a in pop["used"] if a >= interval))
    return _finish(out, {i: a for i, a, _, _ in sel}, audits, completed, rule)


def resume(rec, inp, audits=None, completed=False):
    """받은 조서로 이어서 하기(모집단 없이) — 기록의 PV·표본수·간격·시드·표본에 지금 계획 값을 대어 평가한다.
    rec: {"pv", "count", "total", "n", "interval", "seed", "key", "rule", "sel": [{"i", "amount"}, …]} (total이 없는 옛 조서는 count).
    계획 값이 바뀌어 표본수가 달라지면 멈춘다 — 표본을 다시 뽑으려면 모집단을 다시 넣어야 한다."""
    rule = rec.get("rule", "fixed")
    total = rec.get("total") or rec["count"]
    out = {"ok": False, "stop": None, "rule": rule, "version": VERSION, "resumed": True,
           "pop": {"pv": rec["pv"], "count": rec["count"], "total": total}}
    d, stop = design(rec["pv"], inp)
    out.update(d)
    if stop:
        out["stop"] = stop
        return out
    if d["n"] != rec["n"]:
        out.update(n_prev=rec["n"])
        out["stop"] = {"field": "inputs", "msg": f"변수가 바뀌어 표본수가 {rec['n']:,} → {d['n']:,}로 달라집니다. 이 표본은 바뀌기 전 변수로 뽑은 것입니다 — 되돌리거나, 모집단을 다시 넣어 새로 뽑아 주세요."}
        return out
    sel = rec["sel"]
    s_sum = sum(x["amount"] for x in sel)
    out.update(interval=rec["interval"], key=rec.get("key"), seed=rec["seed"], seed_how="조서에서", seed_top=seed_top(rec["interval"]),
               sel=[dict(x) for x in sel], sample_sum=s_sum, sample_count=len(sel),
               cov_amt=s_sum / rec["pv"], cov_cnt=len(sel) / total, big=sum(1 for x in sel if x["amount"] >= rec["interval"]))
    return _finish(out, {x["i"]: x["amount"] for x in sel}, audits, completed, rule)
