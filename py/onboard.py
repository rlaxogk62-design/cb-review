"""처음 맡는 회사 요약 — 지정감사 등으로 처음 맡는 회사를 계획 단계에서 한 화면으로 본다 (감사팀용 탭 ⑦).

회사 이름만 넣으면 DART 공개 자료에서 여덟 묶음을 모은다:
  1 감사인·감사의견 3개 사업연도   2 내부회계관리제도   3 감사보수·감사시간   4 다시 낸 보고서(정정·기한 연장)
  5 지배구조 변동   6 사건·제재   7 3개 사업연도 숫자   8 메자닌·자금·상장 유지(④·⑤·⑥ 탭으로 잇는 자리)
읽는 것: 가장 최근 사업보고서 원문 1건(표준 표의 ACLASS·ACODE 코드), 최근 6년 공시 목록, 거래소 '감사보고서 제출' 공시 1건,
        정기보고서 정정 원문 최대 4건, 가장 최근 정기보고서(미상환 사채 표). 회사 한 곳에 DART 조회 15회 안팎.
알림 기준: '법'이라고 적은 것은 외부감사법 제11조 ①(증권선물위원회의 감사인 지정 사유)과 외부감사규정 제12조,
          '어림'이라고 적은 것은 이 화면이 정한 기준 (법규의 문턱이 아니다).
이 화면은 계획 단계에서 살펴볼 자리를 찾는 도구이고 감사절차를 대신하지 않는다.
감사인 지정 여부·지정 사유는 공시되지 않으므로 회사가 사업보고서에 적은 글만 옮긴다 (단정하지 않는다).
"""
import datetime as dt
import re

import balance
import dart
import listing
import notes
import screen
from listing import _add_year, _ev, _mark, _title, _try

EOK = 1e8
TONE = {"good": 0, "na": 1, "info": 2, "warn": 3, "bad": 4}
STATUS = {"bad": "확인 필요", "warn": "눈여겨볼 것", "info": "참고만 있음", "good": "알림 없음", "na": "자료 없음"}
YEARS = 3
FIX_CAP = 4
LINE_CAP = 12
HOUR_GAP = 0.20
HOUR_SWING = 0.30
OWNER_HIT = 2
CEO_HIT = 3
LOSS_YEARS = 3
LAW = {
    "checked": "2026-12-07",
    "refs": [
        {"t": "외부감사법 제11조 ① — 증권선물위원회의 감사인 지정 사유 (시행 2025.4.1., 법률 제20896호)",
         "url": "https://www.law.go.kr/법령/주식회사등의외부감사에관한법률"},
        {"t": "외부감사 및 회계 등에 관한 규정 제12조 — 감사인 지정 대상 판단기준 (시행 2026.10.7., 금융위원회고시 제2026-43호)",
         "url": "https://www.law.go.kr/행정규칙/외부감사및회계등에관한규정"},
        {"t": "금융위원회 2023.6.9 '회계제도 보완방안' — 재무기준 지정 사유는 별도재무제표로 판단",
         "url": "https://www.fsc.go.kr/no010101/80165"},
    ],
    "say": ("'법'이라고 적은 알림은 외부감사법 제11조 ① 6호(3개 사업연도 연속 영업이익 또는 영업현금흐름이 0보다 작은 주권상장법인)와 "
            "11호(과거 3년간 최대주주 변경 2회 이상 또는 대표이사 교체 3회 이상인 주권상장법인)에 견준 것입니다. "
            "6호의 숫자는 회사가 증권선물위원회에 낸 재무제표(별도재무제표) 기준이고 직전 사업연도를 포함한 3개 사업연도를 봅니다(외부감사규정 제12조 ②·③). "
            "'어림'이라고 적은 알림(감사시간 20%·30%)은 이 화면이 정한 기준이고 법규의 문턱이 아닙니다. "
            "해당한다고 실제로 지정되는 것은 아니며, 지정 여부와 사유는 공시되지 않습니다."),
}
SKIPPED = [
    "감사인 지정 여부·지정 사유·지정 통지 — 공시되지 않습니다. 회사가 사업보고서 '회계감사인의 변경'에 적은 글만 옮깁니다.",
    "이자보상배율 (법 제11조 ① 6호 다목: 3개 사업연도 연속 1 미만) — 이자비용이 주석에 있어 자동으로 읽지 않습니다. 영업손익이 음수인 해는 1 미만입니다.",
    "표준 감사시간과의 비교 (법 제11조 ① 10호), 감리 결과 조치 (4호) — 표준 감사시간과 조치 내역은 DART 공시 목록에 없습니다.",
    "특수관계자 거래, 우발부채·소송 금액, 담보·보증 — 사업보고서 주석과 '우발부채 등에 관한 사항'을 직접 읽어야 합니다.",
    "핵심감사사항의 내용과 전기 감사인의 감사조서 — 제목 앞부분만 보여 줍니다.",
    "종속회사의 사건·제재, 6년보다 오래된 공시 (목록은 최근 6년, 알림은 최근 3년).",
    "공시 제목에 드러나지 않는 사건 (언론 보도, 수사, 세무조사 등).",
]

_GROUP = re.compile(r"<TABLE-GROUP\b([^>]*)>(.*?)</TABLE-GROUP>", re.S)
_TABLE = re.compile(r"<TABLE\b.*?</TABLE>", re.S | re.I)
_TR = re.compile(r"<TR\b.*?</TR>", re.S | re.I)
_TC = re.compile(r"<(TD|TE|TU|TH)\b([^>]*)>(.*?)</\1>", re.S | re.I)
_NONE = re.compile(r"(?:[-–—―ㅡ.\s]*|해당\s*사항\s*(?:이\s*)?없(?:음|습니다)\.?|해당\s*없음|없음|미\s*해당|n\s*/\s*a)", re.I)
_PREFIX = re.compile(r"^\[([^\]]+)\]\s*")
_PERIODIC = re.compile(r"^(사업|반기|분기)보고서\s*\((\d{4})\.(\d{2})\)")


def _sq(s):
    return re.sub(r"\s+", "", s or "")


def _none(s):
    """표 칸이 '해당사항 없음'·'-'처럼 비어 있다는 뜻인가."""
    return bool(_NONE.fullmatch((s or "").strip()))


def _clip(s, n=70):
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= n else s[:n].rstrip() + "…"


def _snip(s, n=26):
    """형광펜이 찾을 글머리 — 칸에 적힌 글의 앞부분 그대로. 낱말 가운데에서 끊기면 그 낱말은 뺀다 (숫자 토막으로 끝나면 형광펜이 믿지 않는다)."""
    s = re.sub(r"\s+", " ", s or "").strip()
    if len(s) <= n:
        return s
    cut = s[:n]
    if not s[n].isspace() and " " in cut.strip():
        head = cut[:cut.rstrip().rfind(" ")].rstrip()
        if len(_sq(head)) >= 6:
            cut = head
    return cut.strip()


def _eok(v):
    if v is None:
        return "-"
    a = abs(v) / EOK
    if 0 < a < 0.1:
        s = f"{abs(v) / 1e4:,.0f}만원"
    else:
        s = (f"{a:,.0f}" if a >= 100 else f"{a:,.1f}".rstrip("0").rstrip(".") or "0") + "억원"
    return ("-" if v < 0 else "") + s


def _amount(t, negated=False):
    """재무제표 칸의 숫자 — 괄호·△·-는 음수. negated는 원문이 부호를 뒤집어 보여 준 칸(ANEGATED)."""
    m = re.fullmatch(r"([(\-△▲]?)\s*(\d+(?:\.\d+)?)\s*\)?", (t or "").replace(",", "").strip())
    if not m:
        return None
    v = float(m.group(2)) * (-1 if m.group(1) else 1)
    return -v if negated else v


def _since(today, years=YEARS):
    return _add_year(today, -years).replace("-", "")


def groups(x):
    """원문의 표준 표 묶음 → {ACLASS: [(자리, 본문)]}."""
    out = {}
    for m in _GROUP.finditer(x or ""):
        c = re.search(r'ACLASS="([^"]*)"', m.group(1))
        if c:
            out.setdefault(c.group(1), []).append((m.start(), m.group(2)))
    return out


def _rows(body):
    """표 본문 → 줄마다 [(코드 또는 None, 글, 속성)]."""
    rows = []
    for tr in _TR.findall(body):
        cells = []
        for _, attrs, inner in _TC.findall(tr):
            c = re.search(r'A(?:CODE|UNIT)="([^"]*)"', attrs)
            cells.append((c.group(1) if c else None, notes._cell(inner), attrs))
        if cells:
            rows.append(cells)
    return rows


def _coded(body):
    """표준 표의 칸 코드 → 글 (같은 코드가 여러 번이면 처음 것)."""
    out = {}
    for row in _rows(body):
        for code, t, _ in row:
            if code and code not in out:
                out[code] = t
    return out


def _tag(year, n):
    """'제26기(당기)' → '당기'."""
    m = re.search(r"\((당기|전기|전전기)\)", _sq(year))
    return m.group(1) if m else ("당기", "전기", "전전기")[min(n, 3) - 1]


def _card(no, key, name, basis):
    return {"no": no, "key": key, "name": name, "basis": basis, "tone": "good", "say": "", "lines": [], "evs": [], "tones": [],
            "table": None, "refs": [], "sigs": []}


def _line(card, text, ev=None, tone=None):
    card["lines"].append(text)
    card["evs"].append(ev)
    card["tones"].append(tone)


def _sig(card, tone, text):
    card["sigs"].append({"tone": tone, "text": text})
    if TONE[tone] > TONE[card["tone"]]:
        card["tone"] = tone


def _empty(card, say):
    card["tone"], card["say"] = "na", say
    return card


_AUD_SEC = ["회계감사인의 명칭 및 감사의견", "사업연도 구분 감사인 감사의견"]
_CHG_HEAD = re.compile(r"<(P|TITLE|TD|TE|SPAN)\b[^>]*>([^<]{0,30}회계\s*감사인의\s*변경[^<]{0,40})</\1>", re.I)
_NEXT_HEAD = re.compile(r"<TITLE\b|<TABLE-GROUP\b|<SECTION-\d|<P\b[^>]*>\s*(?:[가-하]\s*\.|\d{1,2}\s*\.|\(\s*\d{1,2}\s*\))\s*([^<]{2,40})</P>", re.I)


_FOOT = re.compile(r"\(?\s*주\s*(\d{1,2})\s*\)?")
_FOOT_HEAD = re.compile(r"주\s*(\d{1,2})\s*\)")
_FOOT_LABEL = re.compile(r"^\s*(?:강조\s*사항(?:\s*등)?|기타\s*사항|의견\s*변형\s*사유|계속기업[^.:]{0,24}불확실성)\s*[:：]?\s*")
_EMP_LEAD = re.compile(r"^\s*감사의견에는\s*영향을\s*미치지\s*않는\s*사항으로서.{0,90}?필요가\s*있습니다\.?\s*", re.S)
_FOOT_END = re.compile(r"(?:\s*(?:</?(?:LIBRARY|SECTION-\d)\b[^>]*>|<P\b[^>]*>(?:\s|&nbsp;)*(?:[^<]{0,60}감사\s*용역[^<]{0,60})?</P>))+\s*$", re.I)
_FOOT_ONLY = " (표 아래 주석 번호만 적혀 있음 — 원문에서 확인)"


def _footnotes(x, start):
    """감사의견 표 바로 아래에 번호를 달아 풀어 쓴 글 → {번호: 글}. 다음 표준 표가 나오기 전까지만 본다."""
    end = x.find("</TABLE-GROUP>", start)
    if end < 0:
        return {}
    tail = x[end:end + 300000]
    nxt = re.search(r"<TABLE-GROUP\b", tail)
    text = notes._cell(_FOOT_END.sub("", tail[:nxt.start()] if nxt else tail[:20000]))
    hits, out = list(_FOOT_HEAD.finditer(text)), {}
    for i, h in enumerate(hits):
        body = re.sub(r"\s*\(\s*$", "", text[h.end():hits[i + 1].start() if i + 1 < len(hits) else h.end() + 2000]).strip()
        if body:
            out.setdefault(int(h.group(1)), body[:2000])
    return out


def _foot_text(f, body):
    """주석 글의 머리말을 뗀다 — '강조사항 감사의견에는 영향을 미치지 않는 사항으로서 … 필요가 있습니다.' 뒤부터. 핵심감사사항은 _kam이 다듬는다."""
    if f == "kam":
        return body
    t = _FOOT_LABEL.sub("", body)
    return _EMP_LEAD.sub("", t).strip() or t.strip() or body


def audit_opinions(x):
    """'회계감사인의 명칭 및 감사의견' 표 → [{n, year, tag, sep, con}] 당기·전기·전전기. sep·con = {aur, op, rsn, uct, emp, kam, ref} 또는 None.
    칸에 '주13)'처럼 주석 번호만 적은 회사는 표 아래 주석 글을 찾아 넣고, ref[칸] = (칸에 적힌 글, 번호)로 적어 둔다 (형광펜 길잡이)."""
    g = groups(x).get("AUD_OPN")
    if not g:
        return []
    cells = _coded(g[0][1])
    out, foot = [], None
    for n in (1, 2, 3):
        year = cells.get(f"OPN_YEAR{n}")
        if not year:
            continue

        def side(sfx):
            d = {k: cells.get(f"OPN_{c}{n}_{sfx}") or "" for k, c in (("aur", "AUR"), ("op", "CMT"), ("rsn", "RSN"), ("uct", "UCT"), ("emp", "EMP"), ("kam", "POT"))}
            return None if _none(d["aur"]) and _none(d["op"]) else dict(d, ref={})
        out.append({"n": n, "year": year, "tag": _tag(year, n), "sep": side("A"), "con": side("C"), "pos": g[0][0]})
    for y in out:
        for d in (y["sep"], y["con"]):
            for f in ("rsn", "uct", "emp", "kam") if d else ():
                m = _FOOT.fullmatch(d[f].strip())
                if not m:
                    continue
                foot = _footnotes(x, g[0][0]) if foot is None else foot
                body = foot.get(int(m.group(1)))
                if body:
                    d["ref"][f] = (d[f].strip(), int(m.group(1)))
                    d[f] = _foot_text(f, body)
    return out


def _bad_op(op):
    return bool(re.search(r"부적정|의견\s*거절|한정|비적정", op or ""))


def _firm(name):
    return re.sub(r"\(주\)|주식회사|\s", "", name or "")


def _lines_of(frag):
    """제목 아래 글 토막 → 읽기 쉬운 줄들. 표는 줄마다 칸을 ' · '로 잇는다."""
    out, pos = [], 0
    for t in _TABLE.finditer(frag):
        out.append(notes._cell(frag[pos:t.start()]))
        for tr in _TR.findall(t.group(0)):
            out.append(" · ".join(v for v in (notes._cell(c[2]) for c in _TC.findall(tr)) if v))
        pos = t.end()
    out.append(notes._cell(frag[pos:]))
    return [v for v in out if v]


def auditor_change(x, after=0):
    """'회계감사인의 변경' 제목 아래에 회사가 적은 글 → {head, text, rows} 또는 None. 표준 서식이 아니라서 글·표 어느 쪽이든 그대로 옮긴다."""
    for m in _CHG_HEAD.finditer(x or "", after):
        tail = x[m.end():m.end() + 12000]
        cut = len(tail)
        for s in _NEXT_HEAD.finditer(tail):
            if s.group(1) is None or not re.search(r"다\.?\s*$", s.group(1).strip()):
                cut = s.start()
                break
        return {"head": notes._cell(m.group(2)), "text": notes._cell(tail[:cut]), "rows": _lines_of(tail[:cut])}
    return None


_KAM_LEAD = re.compile(r"^\s*핵심\s*감사\s*사항.{0,260}?의견을\s*제공하지는\s*않습니다\.?\s*", re.S)
_KAM_CUT = re.compile(r"핵심\s*감사\s*사항으로\s*(?:결정|선정)[한된]\s*이유|(?:연결)?재무제표에\s*대한\s*주석")
_KAM_TAIL = re.compile(r"\s*(?:\(\s*\d{1,2}\s*\)|\d{1,2}\s*\)|[가-하]\s*\.)\s*$")


def _kam(t):
    """핵심감사사항 칸 → 제목 부분만 (감사보고서의 머리말 문단은 빼고, '핵심감사사항으로 결정한 이유'·'재무제표에 대한 주석 …' 앞까지)."""
    t = _KAM_LEAD.sub("", t or "")
    m = _KAM_CUT.search(t)
    return (_KAM_TAIL.sub("", t[:m.start()]).strip() or t[:m.start()].strip()) if m and m.start() >= 4 else t


def _pair(s, k, f, n=60):
    fix = _kam if f == "kam" else (lambda v: v)
    a = "" if not s or _none(s[f]) else _clip(fix(s[f]), n)
    b = "" if not k or _none(k[f]) else _clip(fix(k[f]), n)
    if a and b and _sq(a) != _sq(b):
        return f"별도: {a} / 연결: {b}"
    return a or b or "-"


def card_audit(x, rc, title):
    c = _card(1, "audit", "감사인·감사의견", "가장 최근 사업보고서의 '회계감사인의 명칭 및 감사의견' 표 (당기·전기·전전기)와 '회계감사인의 변경' 문단")
    yrs = audit_opinions(x) if x else []
    if not yrs:
        return _empty(c, "사업보고서에서 감사의견 표를 찾지 못했습니다."), []
    rows, evs = [], []
    for y in yrs:
        s, k = y["sep"], y["con"]
        side = s or k
        if not side:
            rows.append([y["year"], "-", "-", "-", "-", "-", "-"])
            evs.append(None)
            continue
        op = _pair(s, k, "op", 20)
        if s and k and _sq(s["op"]) == _sq(k["op"]):
            op += " (별도·연결)"
        rows.append([y["year"], _pair(s, k, "aur", 30), op, _pair(s, k, "rsn"), _pair(s, k, "uct"), _pair(s, k, "emp"), _pair(s, k, "kam", 46)])
        sec = _AUD_SEC + [y["year"]] + ([] if s else ["연결감사보고서"])
        marks = [_mark(None, side["aur"], sec=sec), _mark(None, side["op"], sec=sec)]
        for f in ("rsn", "uct", "emp"):
            if not _none(side[f]):
                ref = side["ref"].get(f)
                marks.append(_mark(None, _snip(side[f]), sec=sec + ([ref[0], f"주{ref[1]})"] if ref else [])))
        ev = _ev(rc, title, *marks)
        evs.append(ev)
        ops = {nm: d["op"] for nm, d in (("별도", s), ("연결", k)) if d and _bad_op(d["op"])}
        if ops:
            why = next((d["rsn"] for d in (s, k) if d and not _none(d["rsn"])), "")
            _sig(c, "bad", f"{y['year']} 감사의견이 적정이 아님 — " + " · ".join(f"{a} {b}" for a, b in ops.items()) + (f" (회사가 적은 사유: {_clip(why, 90)})" if why else ""))
        uct = next((d["uct"] for d in (s, k) if d and not _none(d["uct"])), "")
        if uct:
            _sig(c, "bad" if y["n"] == 1 else "warn", f"{y['year']} 계속기업 관련 중요한 불확실성이 적혀 있음 — {_clip(uct, 90)}" + (_FOOT_ONLY if _FOOT.fullmatch(uct.strip()) else ""))
        emp = next((d["emp"] for d in (s, k) if d and not _none(d["emp"])), "")
        if emp:
            _sig(c, "warn" if y["n"] == 1 else "info", f"{y['year']} 강조사항이 적혀 있음 — {_clip(emp, 90)}" + (_FOOT_ONLY if _FOOT.fullmatch(emp.strip()) else ""))
    c["table"] = {"head": ["사업연도", "감사인", "감사의견", "의견변형사유", "계속기업 불확실성", "강조사항", "핵심감사사항 (앞부분)"], "rows": rows, "evs": evs}
    names = [(y, (y["sep"] or y["con"] or {}).get("aur", "")) for y in yrs]
    names = [(y, a) for y, a in names if not _none(a)]
    diff = [(old, new) for new, old in zip(names, names[1:]) if _firm(new[1]) != _firm(old[1])]
    chg = auditor_change(x, yrs[0]["pos"])
    quiet = not chg or _none(chg["text"]) or len(chg["text"]) < 4
    chg_ev = None if quiet else _ev(rc, title, _mark(None, _snip(chg["text"]), sec=[chg["head"]]))
    for (oy, oa), (ny, nw) in diff:
        _sig(c, "warn", f"감사인 이름이 다름: {oy['year']} {oa} → {ny['year']} {nw} — 감사인 교체인지 법인명만 바뀐 것인지는 회사가 적은 '회계감사인의 변경' 문단과 전기 감사보고서로 확인")
    if not quiet:
        _line(c, f"회사가 적은 '회계감사인의 변경': {_clip(' / '.join(chg['rows']), 320)}", chg_ev)
        hit = next((r for r in chg["rows"] if "지정" in r), "")
        if hit:
            _sig(c, "info", f"회사가 '회계감사인의 변경'에 '지정'이라는 말을 적음 — {_clip(hit, 110)}")
    elif diff:
        _line(c, "사업보고서에 '회계감사인의 변경' 문단이 없거나 비어 있습니다 — 이름이 달라진 까닭은 감사계약과 전기 감사보고서로 확인하세요.")
    else:
        _line(c, "감사인 이름이 3개 사업연도 동안 같고, '회계감사인의 변경' 문단에 적힌 내용이 없습니다.")
    _line(c, "감사인 지정 여부와 지정 사유는 공시되지 않습니다 — 지정 통지서와 감사계약으로 확인하세요.")
    cur = yrs[0]["sep"] or yrs[0]["con"] or {}
    c["say"] = f"{yrs[0]['year']} {cur.get('aur') or '-'} · {rows[0][2]}"
    c["refs"] = [{"t": title, "rc": rc}]
    return c, yrs


_ICFR_BAD = re.compile(r"부적정|비적정|의견\s*거절|한정|(?<!미)변형|효과적이지\s*(?:않|아니|못)|효과적으로\s*설계[^.]{0,20}(?:않|아니|못)")


def icfr_tables(x):
    """사업보고서 내부회계 표 → [{n, year, tag, side('별도'|'연결'), aud, tp, op, frg, mgmt, mfrg}]. 표가 없는 회사도 있다 (글로만 적음)."""
    g = groups(x)
    t1 = _coded(g["IAM_TBL1"][0][1]) if g.get("IAM_TBL1") else {}
    t3 = _coded(g["IAM_TBL3"][0][1]) if g.get("IAM_TBL3") else {}
    out = []
    for n in (1, 2, 3):
        year = t3.get(f"IAMT3_YEAR{n}") or t1.get(f"IAMT1_YEAR{n}")
        if not year:
            continue
        for sfx, side in (("A", "별도"), ("C", "연결")):
            r = {"n": n, "year": year, "tag": _tag(year, n), "side": side,
                 "aud": t3.get(f"IAMT3_AUD{n}_{sfx}") or "", "tp": t3.get(f"IAMT3_TP{n}_{sfx}") or "", "op": t3.get(f"IAMT3_CMT{n}_{sfx}") or "",
                 "frg": t3.get(f"IAMT3_FRG{n}_{sfx}") or "", "mgmt": t1.get(f"IAMT1_CON{n}_{sfx}") or "", "mfrg": t1.get(f"IAMT1_FRG{n}_{sfx}") or ""}
            if not all(_none(r[f]) for f in ("aud", "tp", "op", "mgmt")):
                out.append(r)
    return out


def card_icfr(x, rc, title, notice):
    c = _card(2, "icfr", "내부회계관리제도", "거래소 '감사보고서 제출' 공시의 '내부회계관리제도 감사(검토)의견 비적정 등 여부' + 사업보고서의 내부회계관리제도 표")
    rows = icfr_tables(x) if x else []
    if notice:
        nt = f"감사보고서 제출 ({notice['date']})"
        for name, blk, sec in (("별도", notice.get("sep"), listing._SEC_SEP), ("연결", notice.get("con"), listing._SEC_CON)):
            w = (blk or {}).get("icfr") or [None, None]
            if not blk or (w[0] in (None, "-") and w[1] in (None, "-")):
                continue
            mark = _mark(None, w[0], sec=[sec, "비적정 등 여부"]) if w[0] not in (None, "-") else _mark(None, "비적정 등 여부", sec=[sec])
            _line(c, f"거래소 공시 ({notice['date']}) {name}: 내부회계관리제도 감사(검토)의견 비적정 등 여부 — 당해 사업연도 {w[0] or '-'} · 직전 사업연도 {w[1] or '-'}",
                  _ev(notice["rcept_no"], nt, mark), "bad" if w[0] == "해당" else "warn" if w[1] == "해당" else None)
            if w[0] == "해당":
                _sig(c, "bad", f"거래소 공시에 내부회계관리제도 감사(검토)의견이 '비적정 등'에 해당한다고 적힘 ({name}, 당해 사업연도)")
            elif w[1] == "해당":
                _sig(c, "warn", f"거래소 공시에 직전 사업연도 내부회계관리제도 감사(검토)의견이 '비적정 등'에 해당한다고 적힘 ({name})")
        c["refs"].append({"t": nt, "rc": notice["rcept_no"]})
    if rows:
        trs, evs = [], []
        for r in rows:
            trs.append([r["year"] + (" 연결" if r["side"] == "연결" else ""), r["aud"] or "-", r["tp"] or "-", _clip(r["op"], 40) or "-", _clip(r["frg"], 50) or "-",
                        _clip(r["mgmt"], 44) or "-", _clip(r["mfrg"], 50) or "-"])
            sec = ["유형(감사/검토)", r["year"]] + (["연결내부회계관리제도"] if r["side"] == "연결" else [])
            evs.append(_ev(rc, title, *[_mark(None, _snip(r[f]), sec=sec) for f in ("aud", "tp", "op", "frg") if not _none(r[f])]))
            who = f"{r['year']}{' 연결' if r['side'] == '연결' else ''}"
            hot = "bad" if r["n"] == 1 else "warn"
            if _ICFR_BAD.search(r["op"]) or _ICFR_BAD.search(r["mgmt"]):
                _sig(c, hot, f"{who} 내부회계관리제도 의견이 적정(미변형)이 아님 — 감사인: {_clip(r['op'], 50) or '-'} · 경영진: {_clip(r['mgmt'], 50) or '-'}")
            weak = next((r[f] for f in ("frg", "mfrg") if not _none(r[f])), "")
            if weak:
                _sig(c, hot, f"{who} 내부회계관리제도의 중요한 취약점·지적사항이 적혀 있음 — {_clip(weak, 90)}")
        c["table"] = {"head": ["사업연도", "감사인", "유형", "감사의견·검토결론", "감사인 지적사항", "경영진 평가 결론", "중요한 취약점"], "rows": trs, "evs": evs}
        c["refs"].append({"t": title, "rc": rc})
        cur = rows[0]
        c["say"] = f"{cur['year']} {cur['tp'] or '-'} · {_clip(cur['op'], 30) or '-'}"
    else:
        if not c["lines"]:
            return _empty(c, "사업보고서에 내부회계관리제도 표가 없고 거래소 '감사보고서 제출' 공시에서도 읽지 못했습니다.")
        if x:
            _line(c, "사업보고서에 내부회계관리제도 표가 없습니다 (글로만 적은 회사) — 'V. 회계감사인의 감사의견 등'의 내부통제 절을 직접 확인하세요.")
        w = next((b["icfr"] for b in (notice.get("sep"), notice.get("con")) if b and any(v not in (None, "-") for v in b.get("icfr") or [])), [None, None])
        c["say"] = f"거래소 공시 기준 비적정 등 여부: 당해 {w[0] or '-'} · 직전 {w[1] or '-'}"
    return c


def audit_fees(x):
    """'감사용역 체결현황' 표 → (단위 글, [{n, year, tag, aur, cnt, cpay, ctim, fpay, ftim}])."""
    g = groups(x).get("AUD_SIGK")
    if not g:
        return "", []
    unit, out, last = "", [], {}
    for row in _rows(g[0][1]):
        d = {}
        for code, t, _ in row:
            m = re.fullmatch(r"SIGK_([A-Z]+)(\d)", code or "")
            if m:
                d[m.group(1)], d["n"] = t, int(m.group(2))
            elif "단위" in t and not unit:
                unit = t
        if not d:
            continue
        year = d.get("YEAR") or last.get(d["n"], "")
        last[d["n"]] = year
        out.append({"n": d["n"], "year": year, "tag": _tag(year, d["n"]), "aur": d.get("AUR", ""), "cnt": d.get("CNT", ""),
                    "cpay": d.get("CPAY", ""), "ctim": d.get("CTIM", ""), "fpay": d.get("FPAY", ""), "ftim": d.get("FTIM", "")})
    return unit, out


def non_audit(x):
    """'비감사용역 계약체결 현황' 표(감사인·네트워크 회계법인) → 내용이 적힌 줄만 [{year, crt, cnt, tim, pay, who, net}]."""
    out = []
    for cls, pre in (("AUD_SIGL", "SIGL"), ("AUD_SIGN", "SIGN")):
        for _, body in groups(x).get(cls) or []:
            last = {}
            for row in _rows(body):
                d = {}
                for code, t, _ in row:
                    m = re.fullmatch(pre + r"_([A-Z]+)(\d)", code or "")
                    if m:
                        d[m.group(1)], d["n"] = t, int(m.group(2))
                if not d:
                    continue
                year = d.get("YEAR") or last.get(d["n"], "")
                last[d["n"]] = year
                if not _none(d.get("CNT", "")):
                    out.append({"n": d["n"], "year": year, "crt": d.get("CRT", ""), "cnt": d.get("CNT", ""), "tim": d.get("TIM", ""), "pay": d.get("PAY", ""),
                                "who": d.get("FRM") or d.get("NOTE") or "", "net": pre == "SIGN"})
    return out


def _hours(rows, n, f):
    v = [dart.num(r[f]) for r in rows if r["n"] == n and not _none(r[f])]
    v = [a for a in v if a is not None]
    return sum(v) if v else None


_FEE_SEC = ["감사용역 체결현황", "감사계약내역 실제수행내역"]
_EXTRA_SEC = {False: ["비감사용역 계약체결 현황", "계약체결일 용역내용"], True: ["네트워크 회계법인과의 비감사용역", "네트워크회계법인명"]}


def card_fees(x, rc, title):
    c = _card(3, "fees", "감사보수·감사시간", "가장 최근 사업보고서의 '감사용역 체결현황'·'비감사용역 계약체결 현황' 표 (당기·전기·전전기)")
    unit, rows = audit_fees(x) if x else ("", [])
    if not rows:
        return _empty(c, "사업보고서에서 감사용역 체결현황 표를 찾지 못했습니다.")
    trs, evs = [], []
    for r in rows:
        trs.append([r["year"], r["aur"] or "-", _clip(r["cnt"], 40) or "-", r["cpay"] or "-", r["ctim"] or "-", r["fpay"] or "-", r["ftim"] or "-"])
        sec = _FEE_SEC + [r["year"]] + ([] if _none(r["cnt"]) else [_snip(r["cnt"])])
        evs.append(_ev(rc, title, *[_mark(None, r[f], sec=sec + ([r["ctim"]] if f == "ftim" and not _none(r["ctim"]) else []))
                                    for f in ("ctim", "ftim", "cpay") if not _none(r[f])]))
    c["table"] = {"head": ["사업연도", "감사인", "내용", "계약 보수", "계약 시간", "실제 보수", "실제 시간"], "rows": trs, "evs": evs}
    _line(c, f"표에 적힌 단위: {unit or '적혀 있지 않음'} — 보수는 회사가 적은 그대로 보여 줍니다 (단위를 바꿔 계산하지 않음. 머리의 단위와 다른 단위로 적는 회사가 있습니다).")
    hours = {}
    for n in sorted({r["n"] for r in rows}):
        year = next(r["year"] for r in rows if r["n"] == n)
        ct, ft = _hours(rows, n, "ctim"), _hours(rows, n, "ftim")
        hours[n] = (year, ct, ft)
        if ct and ft is not None and abs(ft - ct) / ct > HOUR_GAP:
            _sig(c, "warn" if n == 1 else "info",
                 f"{year} 실제 감사시간 {ft:,.0f}시간이 계약 {ct:,.0f}시간과 {abs(ft - ct) / ct * 100:.0f}% 다름 (어림 기준 {HOUR_GAP * 100:.0f}% — 이 화면이 정한 기준)")
    for n in sorted(hours):
        if n + 1 in hours and hours[n][2] is not None and hours[n + 1][2]:
            a, b = hours[n][2], hours[n + 1][2]
            if abs(a - b) / b > HOUR_SWING:
                _sig(c, "warn" if n == 1 else "info",
                     f"{hours[n][0]} 실제 감사시간 {a:,.0f}시간이 {hours[n + 1][0]} {b:,.0f}시간보다 {abs(a - b) / b * 100:.0f}% {'늘어남' if a > b else '줄어듦'} (어림 기준 {HOUR_SWING * 100:.0f}% — 이 화면이 정한 기준)")
    extra = non_audit(x)
    for e in extra[:6]:
        _line(c, f"비감사용역 {e['year']}: {_clip(e['cnt'], 60)} (계약 {e['crt'] or '-'} · 기간 {e['tim'] or '-'} · 보수 {e['pay'] or '-'}" + (f" · {e['who']}" if not _none(e["who"]) else "") + ")",
              _ev(rc, title, _mark(None, _snip(e["cnt"]), sec=_EXTRA_SEC[e["net"]] + [e["year"]] + ([] if _none(e["crt"]) else [e["crt"]]))))
    if extra:
        _sig(c, "info", f"감사인(네트워크 포함)과 맺은 비감사용역 계약 {len(extra)}건이 적혀 있음 — 독립성 검토 때 확인")
    else:
        _line(c, "비감사용역 계약은 3개 사업연도 모두 적힌 것이 없습니다.")
    y, ct, ft = hours[min(hours)]
    c["say"] = f"{y} 계약 {ct:,.0f}시간 · 실제 {ft:,.0f}시간" if ct is not None and ft is not None else f"{y} 감사시간이 숫자로 적혀 있지 않음"
    c["refs"] = [{"t": title, "rc": rc}]
    return c


_FIN_WORD = re.compile(r"재무제표|재무에\s*관한|재무상태표|손익계산서|현금흐름표|자본변동표|주석|감사보고서|감사의견")


def fix_items(x):
    """정정 공시 앞머리의 '정정사항' 표 → [{item, order(정정요구·명령 관련 여부), why}]. 표를 못 찾으면 []."""
    m = re.search(r"정\s*정\s*신\s*고", x or "")
    if not m:
        return []
    for t in _TABLE.finditer(x, m.start(), m.start() + 300000):
        rows = [[notes._cell(c[2]) for c in _TC.findall(tr)] for tr in _TR.findall(t.group(0))]
        k = next((i for i, r in enumerate(rows) if any("정정사유" in _sq(v) for v in r) and any(_sq(v).startswith("항목") for v in r)), None)
        if k is None:
            continue
        head = [_sq(v) for v in rows[k]]
        i_item = next(i for i, v in enumerate(head) if v.startswith("항목"))
        i_why = next(i for i, v in enumerate(head) if "정정사유" in v)
        i_ord = next((i for i, v in enumerate(head) if "정정요구" in v or "명령" in v), None)
        out = []
        for r in rows[k + 1:]:
            if len(r) != len(head) or not r[i_item].strip():
                continue
            out.append({"item": r[i_item], "why": r[i_why], "order": r[i_ord] if i_ord is not None else ""})
        return out
    return []


def refilings(items, today, years=YEARS):
    """공시 목록 → 최근 years년의 (정기보고서 정정, 감사보고서 제출 공시 정정, 제출기한 연장·지연) — 모두 최신순."""
    since = _since(today, years)
    fixes, notice_fix, ext = [], [], []
    for d in items:
        if d["rcept_dt"] < since:
            continue
        raw = re.sub(r"\s+", " ", d.get("report_nm") or "").strip()
        pre = _PREFIX.match(raw)
        kind, nm = (pre.group(1), raw[pre.end():]) if pre else ("", raw)
        if not dart.own(nm):
            continue
        m = _PERIODIC.match(nm)
        if m and kind:
            fixes.append({"d": d, "kind": kind, "rep": m.group(1) + "보고서", "period": f"{m.group(2)}.{m.group(3)}", "nm": raw})
        elif kind and re.match(r"감사보고서\s*제출", nm):
            notice_fix.append({"d": d, "kind": kind, "nm": raw})
        elif not kind and (re.search(r"제출\s*기한\s*연장", nm) or re.search(r"감사보고서\s*제출\s*지연", nm)):
            ext.append({"d": d, "nm": raw})
    key = lambda e: (e["d"]["rcept_dt"], e["d"]["rcept_no"])
    return sorted(fixes, key=key, reverse=True), sorted(notice_fix, key=key, reverse=True), sorted(ext, key=key, reverse=True)


def card_refile(items, today, read=None):
    c = _card(4, "refile", "다시 낸 보고서", f"최근 {YEARS}년 공시 목록의 정기보고서 정정·감사보고서 제출 공시 정정·제출기한 연장, 가장 최근 정정 {FIX_CAP}건은 정정 원문의 '정정사항' 표")
    if not items:
        return _empty(c, "공시 목록을 받지 못했습니다.")
    read = read or dart.document_xml
    fixes, notice_fix, ext = refilings(items, today)
    for e in notice_fix:
        d = e["d"]
        _line(c, f"{dart._iso(d['rcept_dt'])} {e['nm']} — 거래소에 낸 감사보고서 제출 공시를 고쳤습니다 (감사의견·재무 숫자가 바뀌었는지 확인)", _ev(d["rcept_no"], _title(d)), "bad")
    if notice_fix:
        _sig(c, "bad", f"감사보고서 제출 공시를 정정한 적이 있음 — {len(notice_fix)}건 (가장 최근 {dart._iso(notice_fix[0]['d']['rcept_dt'])})")
    days = {}
    for e in fixes:
        if e["kind"] == "기재정정":
            days.setdefault(e["d"]["rcept_dt"], set()).add((e["rep"], e["period"]))
    bulk = {day: v for day, v in days.items() if len(v) >= 2}
    for day in sorted(bulk, reverse=True):
        what = " · ".join(f"{r} ({p})" for r, p in sorted(bulk[day], key=lambda v: v[1], reverse=True))
        _sig(c, "bad", f"{dart._iso(day)} 하루에 서로 다른 보고기간의 정기보고서 {len(bulk[day])}건을 기재정정 — {what}. 재무제표 재작성일 수 있으니 정정 사유를 확인")
    order_hit = 0
    for i, e in enumerate(fixes[:LINE_CAP]):
        d = e["d"]
        text = f"{dart._iso(d['rcept_dt'])} [{e['kind']}] {e['rep']} ({e['period']})"
        ev, tone = _ev(d["rcept_no"], _title(d)), ("bad" if d["rcept_dt"] in bulk and e["kind"] == "기재정정" else "warn" if e["kind"] == "기재정정" else None)
        if i < FIX_CAP and e["kind"] == "기재정정":
            try:
                its = fix_items(read(d["rcept_no"]))
            except Exception:
                its = None
            if its:
                first = its[0]
                text += f" — 정정 항목 {len(its)}개: {_clip(first['item'], 46)} ({_clip(first['why'], 30) or '사유 없음'})" + (f" 외 {len(its) - 1}개" if len(its) > 1 else "")
                if any(_FIN_WORD.search(v["item"]) for v in its):
                    text += " · 재무제표·감사 관련 항목이 들어 있음"
                if any(_sq(v["order"]) == "예" for v in its):
                    order_hit += 1
                    text += " · 회사가 '정정요구·명령 관련: 예'라고 적음"
                ev = _ev(d["rcept_no"], _title(d), _mark(None, _snip(first["item"]), sec=["정정사항", "정정사유"]),
                         _mark(None, _snip(first["why"]), sec=["정정사항", "정정사유", _snip(first["item"])]) if first["why"].strip() else None)
            elif its is None:
                text += " — 정정 원문을 받지 못했습니다"
            else:
                text += " — 정정 원문에서 '정정사항' 표를 찾지 못했습니다"
        elif e["kind"] != "기재정정":
            text += " — 첨부 서류를 더하거나 고친 것 (본문 정정 아님)"
        _line(c, text, ev, tone)
    if len(fixes) > LINE_CAP:
        _line(c, f"그 밖의 정기보고서 정정 {len(fixes) - LINE_CAP}건은 줄였습니다 (DART 공시 목록에서 확인).")
    plain = [e for e in fixes if e["kind"] == "기재정정" and e["d"]["rcept_dt"] not in bulk]
    if plain:
        _sig(c, "warn", f"정기보고서 기재정정 {len(plain)}건 (가장 최근 {dart._iso(plain[0]['d']['rcept_dt'])} {plain[0]['rep']} ({plain[0]['period']}))")
    if order_hit:
        _sig(c, "warn", f"정정 원문 {order_hit}건에 회사가 '정정요구·명령 관련 여부: 예'라고 적음 — 금융감독원 정정요구가 있었는지 확인")
    for e in ext[:4]:
        d = e["d"]
        _line(c, f"{dart._iso(d['rcept_dt'])} {e['nm']}", _ev(d["rcept_no"], _title(d)), "warn")
    if ext:
        _sig(c, "warn", f"보고서 제출기한 연장·감사보고서 제출 지연 공시 {len(ext)}건 (가장 최근 {dart._iso(ext[0]['d']['rcept_dt'])})")
    if not c["lines"]:
        _line(c, f"최근 {YEARS}년 동안 정기보고서 정정, 감사보고서 제출 공시 정정, 제출기한 연장 공시가 없습니다.")
    n_fix = sum(1 for e in fixes if e["kind"] == "기재정정")
    c["say"] = f"정기보고서 기재정정 {n_fix}건 · 감사보고서 제출 공시 정정 {len(notice_fix)}건 · 기한 연장·지연 {len(ext)}건 (최근 {YEARS}년)"
    return c


_OWNER_PRE = re.compile(r"최대주주변경을수반하는|경영권변경등에관한계약|최대주주인명목회사")


def gov_events(items, today, years=YEARS):
    """공시 제목 → {'owner': 최대주주변경, 'ceo': 대표이사변경, 'pre': 변경을 예고하는 계약 공시, 'name': 상호변경, 'addr': 본점소재지변경} (정정 공시 제외, 최신순)."""
    since = _since(today, years)
    out = {"owner": [], "ceo": [], "pre": [], "name": [], "addr": []}
    for d in items:
        raw = re.sub(r"\s+", " ", d.get("report_nm") or "").strip()
        if d["rcept_dt"] < since or raw.startswith("[") or not dart.own(raw):
            continue
        s = _sq(raw)
        k = ("owner" if s == "최대주주변경" else "ceo" if s == "대표이사변경" else "pre" if _OWNER_PRE.search(s)
             else "name" if s.startswith("상호변경") else "addr" if s.startswith("본점소재지변경") else None)
        if k:
            out[k].append(d)
    for v in out.values():
        v.sort(key=lambda d: (d["rcept_dt"], d["rcept_no"]), reverse=True)
    return out


def owner_table(x):
    """사업보고서 '최대주주 변동내역' 표 → (기준일 글, [{date, date_txt, name, cnt, rate, why}])."""
    g = groups(x).get("BSH_CHA")
    if not g:
        return "", []
    base, out = "", []
    for row in _rows(g[0][1]):
        d = {code: t for code, t, _ in row if code}
        base = base or d.get("BASE_DT", "")
        if d.get("BSH_NAME") and not _none(d["BSH_NAME"]):
            out.append({"date": dart.kdate(d.get("BSH_DATE") or ""), "date_txt": d.get("BSH_DATE") or "", "name": d["BSH_NAME"], "cnt": d.get("BSH_CNT", ""),
                        "rate": d.get("BSH_RATE", ""), "why": d.get("BSH_RSN", "")})
    return base, out


def purpose_changes(x):
    """사업보고서 '사업목적 변경 내용' 표 → [{date, date_txt, div, before, after}]."""
    out = []
    for _, body in groups(x).get("BPP_CHG") or []:
        for row in _rows(body):
            d = {code: t for code, t, _ in row if code}
            if d.get("BPP_CHG_DT") and not _none(d["BPP_CHG_DT"]):
                out.append({"date": dart.kdate(d["BPP_CHG_DT"]), "date_txt": d["BPP_CHG_DT"], "div": d.get("BPP_CHG_DIV", ""), "before": d.get("BPP_BFO", ""), "after": d.get("BPP_AFT", "")})
    return out


_OWNER_SEC = ["변동일 최대주주명 소유주식수"]
_PURPOSE_SEC = ["사업목적 변경 내용", "변경일 사업목적"]


def card_gov(x, rc, title, items, today, listed=True):
    c = _card(5, "gov", "지배구조 변동", f"최근 {YEARS}년 거래소 공시 제목(최대주주변경·대표이사변경·상호변경·본점소재지변경, 정정 공시 제외) + 사업보고서 '최대주주 변동내역'·'사업목적 변경 내용' 표")
    if not items and not x:
        return _empty(c, "공시 목록과 사업보고서를 받지 못했습니다.")
    g = gov_events(items, today)
    since_iso = _add_year(today, -YEARS)
    for key, name in (("owner", "최대주주변경"), ("ceo", "대표이사변경")):
        for d in g[key][:6]:
            _line(c, f"{dart._iso(d['rcept_dt'])} {name} 공시", _ev(d["rcept_no"], _title(d)), "warn")
    no, nc = len(g["owner"]), len(g["ceo"])
    law = "외부감사법 제11조 ① 11호(과거 3년간 최대주주 변경 2회 이상 또는 대표이사 교체 3회 이상)"
    if no >= OWNER_HIT or nc >= CEO_HIT:
        what = " · ".join(v for v in (f"최대주주변경 {no}건" if no >= OWNER_HIT else "", f"대표이사변경 {nc}건" if nc >= CEO_HIT else "") if v)
        _sig(c, "bad" if listed else "info", f"최근 {YEARS}년 거래소 공시 {what} — {law}의 감사인 지정 사유에 닿는 횟수"
             + ("" if listed else " (유가증권·코스닥 상장법인이 아니어서 판정하지 않음)"))
    elif no or nc:
        _sig(c, "warn", f"최근 {YEARS}년 최대주주변경 {no}건 · 대표이사변경 {nc}건 — {law} 기준에는 못 미침")
    if no or nc:
        _line(c, f"세는 방법: 오늘부터 {YEARS}년 전({since_iso})까지의 거래소 공시 건수 (정정 공시·종속회사 공시 제외). 실제 판단 기준일은 지정대상 선정일이고(외부감사규정 제12조 ⑧), "
                 "각자대표 추가·공동대표 선임처럼 '교체'가 아닌 변경도 건수에 들어 있을 수 있습니다 — 공시 원문으로 확인하세요.")
    else:
        _line(c, f"최근 {YEARS}년 동안 최대주주변경·대표이사변경 거래소 공시가 없습니다.")
    if g["pre"]:
        d = g["pre"][0]
        _line(c, f"최대주주 변경을 수반하는 계약·경영권 변경 계약 공시 {len(g['pre'])}건 (가장 최근 {dart._iso(d['rcept_dt'])} {_clip(d['report_nm'], 40)}) — 계약 단계의 공시라 변경 횟수에는 세지 않았습니다",
              _ev(d["rcept_no"], _title(d)), "info")
        _sig(c, "info", f"최대주주 변경을 수반하는 계약·경영권 변경 계약 공시 {len(g['pre'])}건 — 최대주주가 바뀌는 중일 수 있음")
    base, owners = owner_table(x) if x else ("", [])
    recent = [o for o in owners if o["date"] and o["date"] >= since_iso]
    for o in recent[:4]:
        _line(c, f"사업보고서 최대주주 변동내역: {o['date']} {o['name']} (지분율 {o['rate'] or '-'}% · {_clip(o['why'], 40) or '-'})",
              _ev(rc, title, _mark(None, o["name"], sec=_OWNER_SEC + [o["date_txt"]])))
    if owners and not recent:
        o = owners[-1]
        _line(c, f"사업보고서 최대주주 변동내역(기준일 {base or '-'}): 최근 {YEARS}년 안의 변동은 적혀 있지 않습니다 — 마지막으로 적힌 변동 {o['date'] or o['date_txt']} {o['name']}",
              _ev(rc, title, _mark(None, o["name"], sec=_OWNER_SEC + [o["date_txt"]])))
    for key, name in (("name", "상호변경"), ("addr", "본점소재지변경")):
        if g[key]:
            d = g[key][0]
            _line(c, f"{name} 공시 {len(g[key])}건 (가장 최근 {dart._iso(d['rcept_dt'])})", _ev(d["rcept_no"], _title(d)), "info")
    if g["name"]:
        _sig(c, "info", f"최근 {YEARS}년 상호변경 {len(g['name'])}건 — 예전 상호로 낸 공시·계약이 있는지 확인")
    by_day = {}
    for p in purpose_changes(x) if x else []:
        if p["date"] and p["date"] >= since_iso:
            by_day.setdefault((p["date"], p["date_txt"]), []).append(p)
    for (day, txt), ps in sorted(by_day.items(), reverse=True)[:3]:
        first = next((p for p in ps if not _none(p["after"])), ps[0])
        show = first["after"] if not _none(first["after"]) else first["before"]
        _line(c, f"사업목적 변경 {day}: {len(ps)}건 ({' · '.join(sorted({p['div'] for p in ps if p['div']})) or '-'}) — {_clip(show, 50)}" + (f" 외 {len(ps) - 1}건" if len(ps) > 1 else ""),
              _ev(rc, title, _mark(None, _snip(show), sec=_PURPOSE_SEC + [txt]) if not _none(show) else _mark(None, txt, sec=_PURPOSE_SEC)), "info")
    n_new = sum(len(v) for v in by_day.values())
    if n_new:
        _sig(c, "info", f"최근 {YEARS}년 사업목적 변경 {n_new}건 — 새 사업이 실제 매출·투자로 이어졌는지 확인")
    c["say"] = f"최대주주변경 {no}건 · 대표이사변경 {nc}건 · 상호변경 {len(g['name'])}건 · 사업목적 변경 {n_new}건 (최근 {YEARS}년)"
    return c


_ELSEWHERE = ("최대주주 변경", "보고서 제출기한 연장", "유상증자")
_SUIT = re.compile(r"소송등의제기|소송등의판결|경영권분쟁소송")


def card_events(items, today):
    c = _card(6, "events", "사건·제재", f"최근 {YEARS}년 공시 제목 — 횡령·배임, 불성실공시, 회생·파산, 회계처리기준 위반, 관리종목·거래정지(④ 상장 유지 점검과 같은 분류), 소송")
    if not items:
        return _empty(c, "공시 목록을 받지 못했습니다.")
    evs = [e for e in listing.events(items, today, years=YEARS, limit=200) if e["group"].replace(" (종속회사)", "") not in _ELSEWHERE]
    since, seen = _since(today), {}
    for d in items:
        nm = re.sub(r"\s+", " ", d.get("report_nm") or "").strip()
        if d["rcept_dt"] < since or not _SUIT.search(_sq(nm)) or listing.classify(nm):
            continue
        mine = dart.own(nm)
        key = re.sub(r"\[.*?\]|\s", "", nm)
        if key in seen:
            seen[key]["n"] += 1
            continue
        seen[key] = e = {"date": dart._iso(d["rcept_dt"]), "title": nm, "tone": "warn" if mine else "info", "group": "소송" + ("" if mine else " (종속회사)"), "rc": d["rcept_no"], "n": 1}
        evs.append(e)
    evs.sort(key=lambda e: (e["date"], e["rc"]), reverse=True)
    if not evs:
        _line(c, f"최근 {YEARS}년 동안 횡령·배임, 불성실공시, 소송, 회생·파산, 회계처리기준 위반, 관리종목·거래정지 공시가 없습니다.")
        c["say"] = "사건·제재 공시 없음"
        return c
    groups_ = {}
    for e in evs:
        groups_.setdefault(e["group"], []).append(e)
    order = sorted(groups_, key=lambda k: groups_[k][0]["date"], reverse=True)
    order.sort(key=lambda k: -max(TONE[e["tone"]] for e in groups_[k]))
    groups_ = {k: groups_[k] for k in order}
    for name, es in groups_.items():
        tone = max((e["tone"] for e in es), key=TONE.get)
        if tone in ("bad", "warn"):
            _sig(c, tone, f"{name} 공시 {sum(e['n'] for e in es)}건 (가장 최근 {es[0]['date']} {_clip(es[0]['title'], 44)})")
    for e in evs[:LINE_CAP]:
        _line(c, f"{e['date']} [{e['group']}] {_clip(e['title'], 70)}" + (f" — 같은 제목 {e['n']}건" if e["n"] > 1 else ""), _ev(e["rc"], f"{e['title']} ({e['date']})"),
              e["tone"] if e["tone"] in ("bad", "warn") else None)
    if len(evs) > LINE_CAP:
        _line(c, f"그 밖의 공시 {len(evs) - LINE_CAP}건은 줄였습니다 (④ 상장 유지 점검의 사건 공시 목록에서 볼 수 있습니다).")
    c["say"] = " · ".join(f"{k} {sum(e['n'] for e in v)}건" for k, v in list(groups_.items())[:5])
    return c


_XB = re.compile(r"\{XBRL\}(BS|IS|CF)_([CS])\d*$")
_UNIT = re.compile(r"단위\s*[:：]\s*(백만\s*원|천\s*원|억\s*원|원)")
_UNIT_K = {"원": 1.0, "천원": 1e3, "백만원": 1e6, "억원": 1e8}
_NUMBERING = re.compile(r"^[\sIVXⅠ-Ⅻ\d.()]+")
_LINES = [
    ("rev", "매출", "IS", r"ifrs-full_Revenue$", r"^(?:매출액|매출|영업수익|수익\(매출액\)|수익)$"),
    ("op", "영업손익", "IS", r"dart_OperatingIncomeLoss$", r"^영업(?:이익|손실|손익)"),
    ("ni", "당기순손익", "IS", r"ifrs-full_ProfitLoss$", r"^(?:연결)?(?:당기|반기|분기)?순(?:이익|손실|손익)"),
    ("cfo", "영업활동현금흐름", "CF", r"ifrs-full_CashFlowsFromUsedInOperatingActivities$", r"^영업활동.{0,8}현금흐름"),
    ("assets", "자산총계", "BS", r"ifrs-full_Assets$", r"^자산총계$"),
    ("liab", "부채총계", "BS", r"ifrs-full_Liabilities$", r"^부채총계$"),
    ("equity", "자본총계", "BS", r"ifrs-full_Equity$", r"^자본총계$"),
]


def _slots(vals, flip):
    """값 칸들 → [당기, 전기, 전전기] 자리에 (적힌 글자, 숫자)."""
    out = [None, None, None]
    for i, (_, t, attrs) in enumerate(vals[:6]):
        ctx = re.search(r'ACONTEXT="(BPFY|PFY|CFY)', attrs)
        j = {"CFY": 0, "PFY": 1, "BPFY": 2}[ctx.group(1)] if ctx else i
        if j < 3 and out[j] is None:
            v = _amount(t, bool(re.search(r'ANEGATED="Y"', attrs)))
            out[j] = (t, -v if flip and v and v > 0 else v)
    return out


def statements(x):
    """사업보고서 재무제표 본문(XBRL 표) → {'S': 별도, 'C': 연결} 각각 {'years': [{'label','end'}], 'rows': {열쇠: {label, title, texts, vals(원)}}}."""
    out = {}
    for m in _GROUP.finditer(x or ""):
        cls = re.search(r'ACLASS="([^"]*)"', m.group(1))
        k = cls and _XB.match(cls.group(1))
        tabs = _TABLE.findall(m.group(2)) if k else []
        if len(tabs) < 2:
            continue
        kind, basis = k.group(1), k.group(2)
        tm = re.search(r"<TITLE[^>]*>(.*?)</TITLE>", m.group(2), re.S | re.I)
        title = notes._cell(tm.group(1)) if tm else ""
        u = _UNIT.search(notes._cell(tabs[0]))
        mult = _UNIT_K.get(_sq(u.group(1)), 1.0) if u else 1.0
        st = out.setdefault(basis, {"years": [], "rows": {}})
        if not st["years"]:
            for cells in _rows(tabs[0]):
                a, ds = re.search(r"제\s*(\d+)\s*기", cells[0][1]), re.findall(r"(\d{4})\.(\d{1,2})\.(\d{1,2})", cells[0][1])
                if a and ds:
                    st["years"].append({"label": f"제{a.group(1)}기", "end": "%04d-%02d-%02d" % tuple(map(int, ds[-1]))})
        for tab in tabs[1:]:
            for cells in _rows(tab):
                if len(cells) < 2 or cells[0][0]:
                    continue
                label = cells[0][1]
                norm = _sq(_NUMBERING.sub("", label))
                code = next((cd for cd, _, _ in cells[1:] if cd), "")
                for key, _, knd, cre, lre in _LINES:
                    if knd != kind:
                        continue
                    rank = 0 if re.search(cre, code) else 1 if re.match(lre, norm) else None
                    if rank is None or (key in st["rows"] and st["rows"][key]["rank"] <= rank):
                        continue
                    flip = not code and bool(re.fullmatch(r"(?:영업|(?:연결)?(?:당기|반기|분기)?순)손실", norm))
                    sl = _slots(cells[1:], flip)
                    if all(s is None or s[1] is None for s in sl):
                        continue
                    st["rows"][key] = {"label": label, "title": title, "rank": rank, "texts": [s[0] if s else None for s in sl],
                                       "vals": [s[1] * mult if s and s[1] is not None else None for s in sl]}
    return out


def _streak(vals):
    """당기부터 거슬러 연속으로 0보다 작은 사업연도 수."""
    n = 0
    for v in vals:
        if v is None or v >= 0:
            break
        n += 1
    return n


def card_numbers(x, rc, title, listed=True):
    c = _card(7, "numbers", "3개 사업연도 숫자", "가장 최근 사업보고서의 재무제표 본문 (연결·별도 재무상태표, 손익계산서, 현금흐름표의 당기·전기·전전기 칸)")
    st = statements(x) if x else {}
    st = {b: s for b, s in st.items() if s["rows"]}
    if not st:
        return _empty(c, "사업보고서에서 재무제표 본문 표를 찾지 못했습니다.")
    years = (st.get("S") or st.get("C"))["years"][:3]
    ylab = [f"{y['label']} ({y['end'][:7]})" for y in years] + ["당기", "전기", "전전기"][len(years):]
    rows, evs = [], []
    for basis, bname in (("S", "별도"), ("C", "연결")):
        for key, name, *_ in _LINES:
            r = (st.get(basis) or {"rows": {}})["rows"].get(key)
            if not r:
                continue
            rows.append([f"{bname} {name}"] + [_eok(v) for v in r["vals"]])
            evs.append(_ev(rc, title, *[_mark(r["label"], t, sec=[r["title"]] if r["title"] else None) for t in r["texts"] if t and not _none(t) and _sq(t) != "0"]))
    c["table"] = {"head": ["억원"] + ylab[:3], "rows": rows, "evs": evs}
    _line(c, "판단 기준: 직전 사업연도를 포함한 3개 사업연도, 회사가 증권선물위원회에 낸 재무제표(별도재무제표) 기준 (외부감사규정 제12조 ②·③, 금융위원회 2023.6.9 '회계제도 보완방안'). "
             "이 사유로 이미 감사인을 지정받은 회사는 지정기간이 끝난 다음 사업연도부터 다시 셉니다.")
    for key, name, mok in (("op", "영업손익", "가목"), ("cfo", "영업활동현금흐름", "나목")):
        basis = "S" if (st.get("S") or {"rows": {}})["rows"].get(key) else "C"
        r = st[basis]["rows"].get(key) if basis in st else None
        if not r:
            _line(c, f"{name} 줄을 재무제표에서 찾지 못했습니다 — 손익계산서·현금흐름표를 직접 확인하세요.")
            continue
        bname = "별도" if basis == "S" else "연결"
        n = _streak(r["vals"])
        nums = " · ".join(f"{ylab[i]} {_eok(v)}" for i, v in enumerate(r["vals"]) if v is not None)
        ev = _ev(rc, title, *[_mark(r["label"], t, sec=[r["title"]] if r["title"] else None) for t in r["texts"] if t and not _none(t) and _sq(t) != "0"])
        tail = "" if basis == "S" else " (별도 재무제표에서 이 줄을 읽지 못해 연결로 봄 — 지정 사유 판단은 별도 기준)"
        if n >= LOSS_YEARS:
            _sig(c, "bad" if listed else "info", f"{bname} {name}이 {LOSS_YEARS}개 사업연도 연속 0보다 작음 ({nums}) — 외부감사법 제11조 ① 6호 {mok}의 감사인 지정 사유{tail}"
                 + ("" if listed else " (유가증권·코스닥 상장법인이 아니어서 판정하지 않음)"))
        elif n == LOSS_YEARS - 1:
            _sig(c, "warn", f"{bname} {name}이 최근 {n}개 사업연도 연속 0보다 작음 ({nums}) — 한 해 더 이어지면 외부감사법 제11조 ① 6호 {mok}{tail}")
        _line(c, f"{bname} {name}: {nums} — 당기부터 연속 음수 {n}개 사업연도{tail}", ev, "bad" if n >= LOSS_YEARS and listed else "warn" if n == LOSS_YEARS - 1 else None)
        other = st.get("C") if basis == "S" else None
        ro = other and other["rows"].get(key)
        if ro and _streak(ro["vals"]) >= LOSS_YEARS > n:
            _sig(c, "info", f"연결 {name}은 {LOSS_YEARS}개 사업연도 연속 0보다 작음 — 감사인 지정 사유는 별도 기준이라 해당하지 않지만 계속기업 평가에서 볼 것")
    op = next((st[b]["rows"]["op"] for b in ("S", "C") if b in st and st[b]["rows"].get("op")), None)
    c["say"] = "영업손익 " + " · ".join(_eok(v) for v in op["vals"] if v is not None) + (" (별도, 당기·전기·전전기)" if "S" in st and st["S"]["rows"].get("op") else " (연결)") if op else "영업손익 줄을 읽지 못함"
    c["refs"] = [{"t": title, "rc": rc}]
    return c


_ISSUE = (("전환사채", re.compile(r"전환사채권발행결정")), ("신주인수권부사채", re.compile(r"신주인수권부사채권발행결정")),
          ("교환사채", re.compile(r"교환사채권발행결정")), ("유상증자", re.compile(r"유상증자결정|유무상증자결정")))


def card_links(co, items, today, latest):
    c = _card(8, "links", "메자닌·자금·상장 유지", f"가장 최근 정기보고서의 '미상환 전환사채 등 발행현황' 표 + 최근 {YEARS}년 발행결정 공시 건수. 자세한 점검은 ④·⑤·⑥ 탭")
    c["jump"] = {"listing": co.get("corp_cls") == "K", "funds": True, "repay": True}
    if latest:
        lt = f"{latest['report_nm']} — 접수 {latest['date']}"
        try:
            bonds = balance.outstanding(latest["rcept_no"])
        except Exception:
            bonds = None
        if bonds is None:
            _line(c, "가장 최근 정기보고서 원문을 받지 못해 미상환 사채 표를 읽지 못했습니다.")
        else:
            live = [b for b in bonds if (b.get("balance") or 0) > 0]
            if live:
                kinds = " · ".join(f"{k} {sum(1 for b in live if b['kind'] == k)}개" for k in ("CB", "BW", "EB") if any(b["kind"] == k for b in live))
                _line(c, f"미상환 사채 {len(live)}개 회차 ({kinds}), 잔액 합계 {_eok(sum(b['balance'] for b in live))} — {latest['period']} 기준 ({latest['report_nm']}). "
                         "그 뒤의 전환·취득은 넣지 않았습니다 (지금 잔액은 ⑥에서).",
                      _ev(latest["rcept_no"], lt, _mark(None, "미상환 전환사채", "미상환 신주인수권부사채", "미상환")))
                _sig(c, "info", f"미상환 전환사채 등 {len(live)}개 회차, 잔액 합계 {_eok(sum(b['balance'] for b in live))} ({latest['period']} 보고서 기준) — "
                                "조기상환일·유동성 분류·지금 잔액은 ⑥ 12개월 상환 부담에서 확인")
            else:
                _line(c, f"가장 최근 정기보고서({latest['report_nm']})의 미상환 전환사채·신주인수권부사채 표에 남은 잔액이 없습니다.", _ev(latest["rcept_no"], lt))
    else:
        _line(c, "정기보고서를 찾지 못해 미상환 사채 표를 읽지 못했습니다.")
    since, found = _since(today), []
    counts = {name: 0 for name, _ in _ISSUE}
    for d in items:
        raw = re.sub(r"\s+", " ", d.get("report_nm") or "").strip()
        if d["rcept_dt"] < since or raw.startswith("[") or not dart.own(raw):
            continue
        for name, pat in _ISSUE:
            if pat.search(_sq(raw)):
                counts[name] += 1
                found.append(d)
                break
    total = sum(counts.values())
    _line(c, f"최근 {YEARS}년 발행결정 공시 (정정 공시는 세지 않음): " + " · ".join(f"{k} {v}건" for k, v in counts.items()))
    if total:
        _sig(c, "info", f"최근 {YEARS}년 사채·증자 발행결정 {total}건 — 조달한 돈의 사용은 ⑤ 자금 흐름 추적에서 확인")
    c["refs"] = [{"t": _title(d), "rc": d["rcept_no"]} for d in found[:4]]
    c["say"] = f"발행결정 {total}건 (최근 {YEARS}년)" + (" · 미상환 사채 있음" if any(s["text"].startswith("미상환") for s in c["sigs"]) else "")
    return c


_MARKET = {"Y": "유가증권시장", "K": "코스닥시장", "N": "코넥스시장", "E": "비상장(기타)"}
_SUB_SEC = ["연결대상 종속회사 현황(요약)", "연결대상회사수"]


def basics(co, x, rc, title):
    """회사 기본 — 시장·상장일·특례상장 유형, 결산월, 연결대상 종속회사 수, 중소기업 여부."""
    b = {"lines": [], "evs": [], "sigs": []}
    g = groups(x) if x else {}

    def add(text, ev=None):
        b["lines"].append(text)
        b["evs"].append(ev)
    spc = _coded(g["SPC_CRT"][0][1]) if g.get("SPC_CRT") else {}
    stt, market = spc.get("SPC_STT") or "", _MARKET.get(co.get("corp_cls"), "시장 구분 없음")
    if stt and not _none(stt):
        tp, day = spc.get("SPC_TP", ""), spc.get("SPC_DATE") or ""
        add(f"{stt} · 상장일 {dart.kdate(day) or (day if not _none(day) else '-')} · 특례상장 유형: {tp if not _none(tp) else '해당 없음'}",
            _ev(rc, title, *[_mark(None, v, sec=["특례상장 유형"]) for v in (stt, "" if _none(day) else day, tp)]))
        if not _none(tp):
            b["sigs"].append({"tone": "info", "text": f"특례상장 회사 ({_clip(tp, 40)}) — 매출·손실 요건의 유예 기간은 ④ 상장 유지 점검에서 확인"})
    elif stt:
        add(f"{market} (DART 기업개황) — 사업보고서의 주권상장 현황 칸: {_clip(stt, 30)}", _ev(rc, title, _mark(None, stt, sec=["특례상장 유형"])))
    else:
        add(f"{market} (DART 기업개황) — 사업보고서에서 상장일·특례상장 표를 찾지 못했습니다.")
    acc, est = co.get("acc_mt") or "", co.get("est_dt") or ""
    add((f"결산월 {int(acc)}월" if acc.isdigit() else "결산월 -") + (f" · 설립 {dart._iso(est)}" if re.fullmatch(r"\d{8}", est) else "") + " (DART 기업개황)")
    sub = _coded(g["SUB_CMPN_SMR"][0][1]) if g.get("SUB_CMPN_SMR") else {}
    if sub:
        fin = sub.get("FIN_SUM", "")
        if _none(fin):
            add("연결대상 종속회사 없음 (사업보고서 표에 '-')", _ev(rc, title, _mark(None, "합계", sec=_SUB_SEC)))
        else:
            v = lambda k: "0" if _none(sub.get(k, "")) else sub[k]
            seq = [sub[k] for k in ("BASE_SUM", "INC_SUM", "DEC_SUM") if not _none(sub.get(k, ""))]
            add(f"연결대상 종속회사 {fin}곳 (기초 {v('BASE_SUM')} · 증가 {v('INC_SUM')} · 감소 {v('DEC_SUM')}) · 주요종속회사 {v('MSUB_SUM')}곳",
                _ev(rc, title, _mark(None, fin, sec=_SUB_SEC + ["합계"] + seq)))
            if not _none(sub.get("INC_SUM", "")) or not _none(sub.get("DEC_SUM", "")):
                b["sigs"].append({"tone": "info", "text": f"당기에 연결 범위가 바뀜 — 종속회사 증가 {v('INC_SUM')}곳 · 감소 {v('DEC_SUM')}곳"})
    sm = _coded(g["SM_VEN_CMP"][0][1]) if g.get("SM_VEN_CMP") else {}
    if sm.get("SML_YN"):
        add(f"중소기업 {sm.get('SML_YN') or '-'} · 벤처기업 {sm.get('VEN_YN') or '-'} · 중견기업 {sm.get('MID_YN') or '-'}",
            _ev(rc, title, _mark("중소기업 해당 여부", sm["SML_YN"])))
    return b


def _safe(no, key, name, fn):
    try:
        return fn()
    except Exception as ex:
        return _empty(_card(no, key, name, ""), f"이 묶음을 만드는 중 문제가 생겼습니다 ({type(ex).__name__}: {_clip(str(ex), 80)}).")


def _check(corp_code, today):
    co = _try(("company", corp_code), lambda: dart.company(corp_code), 86400)
    if not co:
        raise RuntimeError("회사 정보를 받지 못했습니다.")
    memo = []
    items = _try(("disc", corp_code), lambda: dart.disclosures(corp_code), 1800) or []
    if not items:
        memo.append("공시 목록을 받지 못했습니다 — 공시 제목으로 세는 묶음(4·5·6·8)은 비어 있습니다.")
    reps = balance.reports(corp_code, items) if items else []
    annual = next((r for r in reps if r["type"] == "사업보고서"), None)
    latest = reps[0] if reps else None
    listed = co.get("corp_cls") in ("Y", "K")
    x, rc, title = None, None, None
    if annual:
        rc, title = annual["rcept_no"], f"{annual['report_nm']} — 접수 {annual['date']}"
        try:
            x = dart.document_xml(rc)
        except Exception:
            memo.append("가장 최근 사업보고서 원문을 받지 못했습니다 — 사업보고서에서 읽는 묶음(1·2·3·7)은 비어 있습니다.")
        if annual["period"] < _add_year(today, -2):
            memo.append(f"가장 최근 사업보고서가 {annual['period']} 결산분입니다 — 그 뒤 사업보고서가 공시 목록에 없습니다.")
    elif items:
        memo.append("최근 6년 공시 목록에 사업보고서가 없습니다 (사업보고서 제출 대상이 아니거나 새로 상장한 회사) — 사업보고서에서 읽는 묶음(1·2·3·7)은 비어 있습니다.")
    if not listed:
        memo.append(f"{_MARKET.get(co.get('corp_cls'), '시장 구분 없음')} 회사입니다 — 외부감사법 제11조 ① 6호·11호(주권상장법인)에 견주는 알림은 '참고'로만 적습니다.")
    try:
        notice = listing._notice(items) if items else None
    except Exception:
        notice = None
    base = _safe(0, "basics", "회사 기본", lambda: basics(co, x, rc, title))
    if "sigs" not in base or "evs" not in base:
        base = {"lines": [base.get("say", "")], "evs": [None], "sigs": []}
    c1 = _safe(1, "audit", "감사인·감사의견", lambda: card_audit(x, rc, title)[0])
    cards = [c1,
             _safe(2, "icfr", "내부회계관리제도", lambda: card_icfr(x, rc, title, notice)),
             _safe(3, "fees", "감사보수·감사시간", lambda: card_fees(x, rc, title)),
             _safe(4, "refile", "다시 낸 보고서", lambda: card_refile(items, today)),
             _safe(5, "gov", "지배구조 변동", lambda: card_gov(x, rc, title, items, today, listed)),
             _safe(6, "events", "사건·제재", lambda: card_events(items, today)),
             _safe(7, "numbers", "3개 사업연도 숫자", lambda: card_numbers(x, rc, title, listed)),
             _safe(8, "links", "메자닌·자금·상장 유지", lambda: card_links(co, items, today, latest))]
    sigs = [dict(s, card=0, name="회사 기본") for s in base["sigs"]]
    for c in cards:
        sigs += [dict(s, card=c["no"], name=c["name"]) for s in c["sigs"]]
    sigs.sort(key=lambda s: (-TONE[s["tone"]], s["card"]))
    count = {t: sum(1 for s in sigs if s["tone"] == t) for t in ("bad", "warn", "info")}
    tone = "bad" if count["bad"] else "warn" if count["warn"] else "na" if not (x or items) else "info" if count["info"] else "good"
    return {"corp": {"corp_code": corp_code, "corp_name": co.get("corp_name"), "stock_code": co.get("stock_code"), "acc_mt": co.get("acc_mt"),
                     "corp_cls": co.get("corp_cls"), "market": _MARKET.get(co.get("corp_cls"), "")},
            "asof": today, "years": YEARS,
            "report": annual and {"rc": rc, "t": title, "period": annual["period"], "date": annual["date"], "read": bool(x)},
            "latest": latest and {"rc": latest["rcept_no"], "t": f"{latest['report_nm']} — 접수 {latest['date']}", "period": latest["period"]},
            "basics": {"lines": base["lines"], "evs": base["evs"]}, "cards": cards, "signals": sigs, "notes": memo, "skipped": SKIPPED, "law": LAW,
            "tone": tone, "status": STATUS[tone], "count": count}


def check(corp_code, today=None):
    if not re.fullmatch(r"\d{8}", str(corp_code or "")):
        raise ValueError("회사 코드 형식 오류")
    today = today or dt.datetime.now(dart._KST).date().isoformat()
    return screen._memo(("onboard", corp_code, today), lambda: _check(corp_code, today), ttl=1800)
