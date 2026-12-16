"""자료 요청(PBC) 관리 (⑳ 탭) — 감사팀이 회사에 요청한 자료 목록으로 영역 · 회사 담당자마다 어디까지 받았는지 보여 주고,
기한이 지난 자료를 모으고, 회사 담당자마다 독촉 메일 초안을 만든다(보내지 않는다). 작년 목록을 넣으면 올해 목록으로 이월한다.

넣는 것:
  요청 목록 — 엑셀(.xlsx·.xlsm)·CSV·TXT, 한 줄에 한 자료: 번호 · 영역 · 요청 자료(꼭) · 회사 담당자 · 담당자 메일 · 감사인 담당 ·
              요청일 · 기한 · 받은 날 · 상태 · 메모. 이 탭이 만든 조서 엑셀을 다시 넣으면 '요청 목록' 시트를 읽어 화면에서 넣은 받은 날이 이어진다.
하는 일:
  자료마다 — 받음 · 일부 받음 · 받지 않음 · 요청 전 · 해당 없음을 정하고, 받지 않은 것은 기한으로 기한 넘음 · 기한 임박
  상태판 — 영역 · 회사 담당자마다 상태별 건수, 끝난 비율, 가장 오래 넘은 날 수
  독촉 메일 초안 — 회사 담당자마다 기한이 지난 자료(요청한 것만)를 모은 글. 보내지 않는다 — 복사해서 직접 보낸다
  작년 목록 이월 — 기한을 정한 개월 수만큼 옮기고 요청일 · 받은 날 · 상태 · 메모를 비운다(작년 상태 · 작년 메모 열에 남김)
추정 금지: 받은 날이 없고 상태 글이 기준표에 적은 낱말이 아니면 받았는지 정하지 않는다('못 봄'). 기한이 비면 넘었는지 정하지 않는다.
  이월할 때 기한이 빈 자료는 빈 칸 그대로 둔다(날짜를 지어 넣지 않음).
고객 파일은 이 PC(웹은 브라우저) 메모리에서만 읽고 저장하지 않는다 — 파일 · 결과는 최근 2개만 두고, 대시보드를 끄면 사라진다.
"""
import calendar
import datetime as dt
import itertools
import json
import re
import time
from collections import Counter, OrderedDict
from urllib.parse import quote

import jet
import xlw

JSON, XLSX = jet.JSON, jet.XLSX
CHECKED = "2026-12-11"
ISA_SRC = ("ISA 210·260 — IAASB 2013 핸드북 원문으로 대조. 감사기준서는 ISA를 옮긴 것이라 문단 번호를 그대로 적음(국문 문단 표기는 대조하지 못함). "
           "외부감사법 제21조 ① — 국가법령정보센터 현행본 [시행 2025. 4. 1.]으로 대조.")
KEEP = 2
MAX_ROWS = 5000
SHEET = "요청 목록"
WD = "월화수목금토일"
_FILES = OrderedDict()
_LAST = OrderedDict()

ROLES = ["no", "area", "item", "owner", "mail", "aud", "req", "due", "recv", "status", "note", "pst", "pnote"]
ROLE_NAME = OrderedDict([("no", "번호"), ("area", "영역"), ("item", "요청 자료"), ("owner", "회사 담당자"), ("mail", "담당자 메일"),
                         ("aud", "감사인 담당"), ("req", "요청일"), ("due", "기한"), ("recv", "받은 날"), ("status", "상태"), ("note", "메모"),
                         ("pst", "작년 상태"), ("pnote", "작년 메모")])
NEED = ["item"]
DATES = ("req", "due", "recv")
_SYN = OrderedDict([
    ("no", ["번호", "no", "순번", "요청번호", "항목번호", "#", "id", "ref", "pbcno"]),
    ("area", ["영역", "감사영역", "계정", "계정과목", "구분", "분류", "업무", "사이클", "area", "category", "section", "cycle", "fsli"]),
    ("item", ["요청자료", "자료", "요청내용", "요청사항", "자료명", "요청항목", "항목", "내용", "item", "request", "requesteditem", "description", "document"]),
    ("owner", ["회사담당자", "담당자", "회사담당", "고객담당자", "제출자", "owner", "clientowner", "clientcontact", "responsible", "assignee"]),
    ("mail", ["담당자메일", "메일", "이메일", "메일주소", "email", "mail", "emailaddress"]),
    ("aud", ["감사인담당", "감사담당", "감사담당자", "감사인", "요청자", "auditor", "requester", "requestedby"]),
    ("req", ["요청일", "요청일자", "요청한날", "requested", "requestdate", "daterequested"]),
    ("due", ["기한", "마감일", "제출기한", "기한일", "마감", "회신기한", "due", "duedate", "deadline"]),
    ("recv", ["받은날", "수령일", "제출일", "받은일", "수령일자", "제출일자", "received", "receiveddate", "datereceived"]),
    ("status", ["상태", "진행상태", "제출여부", "수령여부", "진행", "status", "state"]),
    ("note", ["메모", "비고", "코멘트", "의견", "note", "notes", "comment", "comments", "remarks"]),
    ("pst", ["작년상태", "전기상태", "prioryearstatus"]),
    ("pnote", ["작년메모", "전기메모", "prioryearnote"]),
])
SYN = OrderedDict((r, [jet._norm(w) for w in ws]) for r, ws in _SYN.items())

ST_NAME = OrderedDict([("late", "기한 넘음"), ("soon", "기한 임박"), ("part", "일부 받음"), ("open", "받지 않음"), ("todo", "요청 전"),
                       ("done", "받음"), ("na", "해당 없음"), ("unseen", "못 봄")])
OPEN = ("open", "part", "todo")
_W = OrderedDict([
    ("na", ["해당 없음", "해당사항 없음", "미해당", "비해당", "해당 안 됨", "해당무", "불필요", "취소", "요청 취소", "제외", "N/A", "not applicable", "not required", "cancelled", "canceled"]),
    ("part", ["일부", "일부 받음", "일부 수령", "일부 제출", "부분", "부분 수령", "부분 제출", "partial", "partially received"]),
    ("done", ["받음", "받았음", "수령", "수령함", "수령 완료", "제출", "제출함", "제출 완료", "접수", "접수 완료", "완료", "검토 완료",
              "received", "submitted", "done", "complete", "completed", "closed", "O", "○", "◯", "Y", "yes", "✓", "✔"]),
    ("open", ["요청", "요청함", "요청 완료", "진행", "진행 중", "대기", "준비 중", "미수령", "미제출", "미완료", "미접수", "재요청", "독촉",
              "requested", "open", "pending", "outstanding", "in progress", "X", "N", "no"]),
    ("todo", ["요청 전", "미요청", "요청 예정", "not requested", "not started"]),
])
SKEY = {jet._norm(w): k for k, ws in _W.items() for w in ws}
DEFAULTS = dict(soon=3, months=12)


def skey(s):
    """상태 글 → na · part · done · open · todo. 빈 글은 '', 알아보지 못하면 None."""
    raw = re.sub(r"\s", "", str(s if s is not None else "")).lower()
    if re.search(r"일부|부분|partial", raw):
        return "part"
    t = jet._norm(s)
    if not t:
        return ""
    if t in SKEY:
        return SKEY[t]
    if t.startswith("미") or "예정" in t:
        return "open"
    return None


def _kd(d):
    """날짜 → 2026-01-15(목)."""
    if not d:
        return ""
    d = d if isinstance(d, dt.date) else dt.date.fromisoformat(str(d))
    return f"{d.isoformat()}({WD[d.weekday()]})"


def _iso(d):
    return d.isoformat() if d else ""


def _addm(d, k):
    """날짜를 k개월 옮김 — 그달에 없는 날(2월 30일 등)은 그달 마지막 날."""
    y, m = divmod(d.month - 1 + k, 12)
    y += d.year
    m += 1
    return dt.date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def read_book(name, data, cmap=None, sheet=None):
    """요청 목록 → (읽은 정보, 자료 목록). '요청 자료' 열이 없으면 need만 채우고 자료는 비워 돌려준다."""
    sh, sheets, rows = jet._open(name, data, sheet or None)
    if not sheet and sheets and SHEET in sheets and sh != SHEET:
        sh, sheets, rows = jet._open(name, data, SHEET)
    head = list(itertools.islice(rows, jet.HEAD_SCAN))
    hi, auto = jet._head(head, SYN, 2)
    if hi is None:
        hi = next((i for i, r in enumerate(head) if sum(1 for v in r if jet._txt(v)) >= 2), None)
        if hi is None:
            raise ValueError(f"요청 목록 {name}: 첫 {jet.HEAD_SCAN}줄에 글이 든 줄이 없습니다.")
        auto = {}
    heads = [jet._txt(v) for v in head[hi]]
    below = head[hi + 1:]
    if cmap:
        m = {r: int(j) for r, j in cmap.items() if r in ROLES and j not in (None, "", -1) and 0 <= int(j) < max(len(heads), 1)}
    else:
        m = dict(auto)
    info = dict(name=name, sheet=sh, sheets=sheets, head_row=hi + 1, cols=jet._cols(heads, below), map=m,
                roles=[[r, ROLE_NAME[r]] for r in ROLES], need=[r for r in NEED if r not in m], n=0, total=0, blank=0, bad={})
    if info["need"]:
        return info, []

    def g(r, k):
        j = m.get(k)
        return r[j] if j is not None and j < len(r) else None

    def t(r, k):
        return jet._txt(g(r, k)) if k in m else ""

    recs, bad, tot, blank = [], Counter(), 0, 0
    for ln, r in enumerate(itertools.chain(below, rows), start=hi + 2):
        if not r or all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
            continue
        item = t(r, "item")
        if not item:
            nf = jet._norm(next((jet._txt(v) for v in r if jet._txt(v)), ""))
            if nf in jet.TOTALW or nf.startswith(("합계", "소계", "총계", "total")):
                tot += 1
            else:
                blank += 1
            continue
        ds, bd = {}, {}
        for k in DATES:
            v = g(r, k) if k in m else None
            d = jet._date(v) if k in m else None
            if k in m and d is None and jet._txt(v):
                bad[ROLE_NAME[k]] += 1
                bd[k] = jet._txt(v)[:40]
            ds[k] = d
        recs.append(dict(ln=ln, no=t(r, "no"), area=t(r, "area"), item=item, owner=t(r, "owner"), mail=t(r, "mail"), aud=t(r, "aud"),
                         status=t(r, "status"), note=t(r, "note"), pst=t(r, "pst"), pnote=t(r, "pnote"), bad=bd, **ds))
        if len(recs) > MAX_ROWS:
            raise ValueError(f"요청 목록이 {MAX_ROWS:,}줄을 넘습니다 — 나눠 넣어 주세요.")
    info.update(n=len(recs), total=tot, blank=blank, bad=dict(bad))
    return info, recs


def judge(x, has, o):
    """자료 한 줄 → st(보이는 상태) · base(받았는지) · late(지난 날) · left(남은 날) · lateg(늦게 받은 날) · flags · why(못 봄 까닭)."""
    today = o["today"]
    flags, why = [], ""
    sk = skey(x["status"])
    bad = x["bad"]
    recv, req, due = x["recv"], x["req"], x["due"]
    if sk == "na":
        base = "na"
    elif sk == "part":
        base = "part"
    elif recv:
        base = "done"
        if sk in ("open", "todo"):
            flags.append(f"받은 날이 있는데 상태는 '{x['status']}' — 받은 날을 따름")
    elif "recv" in bad:
        base, why = "unseen", f"받은 날 칸 '{bad['recv']}'을 날짜로 읽지 못해 받았는지 정하지 않음"
    elif sk == "done":
        base = "done"
        if "recv" in has:
            flags.append("받은 날이 빈 칸 — 받은 날을 넣어야 늦게 받았는지 셈")
    elif sk in ("open", "todo"):
        base = sk
    elif sk is None:
        base, why = "unseen", f"상태 글 '{x['status']}'을 알아보지 못함 — 기준표의 낱말로 적거나 받은 날을 넣어 주세요"
    elif "recv" not in has and "status" not in has:
        base, why = "unseen", "받은 날 · 상태 열이 없어 받았는지 모름"
    elif req:
        base = "open"
    elif "req" in has:
        base = "todo"
    else:
        base = "open"
    st, late, left, lateg = base, None, None, None
    if base in OPEN:
        if due:
            left = (due - today).days
            if left < 0:
                st, late = "late", -left
            elif left <= o["soon"]:
                st = "soon"
        elif "due" in bad:
            flags.append(f"기한 칸 '{bad['due']}'을 날짜로 읽지 못함 — 연도가 앞인 날짜로 고쳐야 넘었는지 셈")
        else:
            flags.append("기한이 빈 칸 — 기한을 넣어야 넘었는지 셈")
        if base == "todo" and st in ("late", "soon"):
            flags.append("요청일이 없음 — 요청했는지 확인 (독촉 초안에서 뺌)")
    if base == "done" and recv and due and recv > due:
        lateg = (recv - due).days
        flags.append(f"기한보다 {lateg}일 늦게 받음")
    if recv and req and recv < req:
        flags.append("받은 날이 요청일보다 앞섬 — 날짜 확인")
    if req and due and due < req:
        flags.append("기한이 요청일보다 앞섬 — 날짜 확인")
    if recv and recv > today:
        flags.append("받은 날이 오늘보다 뒤 — 날짜 확인")
    if req and req > today:
        flags.append("요청일이 오늘보다 뒤 — 날짜 확인")
    if "req" in bad:
        flags.append(f"요청일 칸 '{bad['req']}'을 날짜로 읽지 못함")
    return dict(st=st, base=base, late=late, left=left, lateg=lateg, flags=flags, why=why)


def _say(x):
    """보이는 까닭 한 줄."""
    if x["why"]:
        return x["why"]
    st, base, due = x["st"], x["base"], x["due"]
    if st == "late":
        s = f"기한 {_kd(due)} — {x['late']}일 지남"
    elif st == "soon":
        s = f"기한 {_kd(due)} — " + ("오늘까지" if x["left"] == 0 else f"{x['left']}일 남음")
    elif base in OPEN:
        s = f"기한 {_kd(due)}까지 {x['left']}일" if due else ((f"{_kd(x['req'])}에 요청 · " if x["req"] else "") + "기한을 정하지 않음")
    elif base == "done":
        s = f"{_kd(x['recv'])}에 받음" if x["recv"] else f"상태 글 '{x['status']}' — 받음"
    else:
        s = "해당 없음"
    if base == "part":
        s = "일부만 받음 · " + s
    elif base == "todo":
        s = "요청 전 · " + s
    return s


def roll(items, o):
    """작년 목록 → 올해 목록: 기한을 o['months']개월 옮기고 요청일 · 받은 날 · 상태 · 메모를 비움. 작년 상태 · 메모는 따로 남김."""
    out, nodue = [], 0
    for x in items:
        j = judge(x, o["has0"], o)
        prev = ST_NAME[j["base"]] + (f" · 기한보다 {j['lateg']}일 늦게" if j["lateg"] else "")
        if j["base"] == "unseen":
            prev = "모름 (" + j["why"] + ")"
        due = _addm(x["due"], o["months"]) if x["due"] else None
        if not due:
            nodue += 1
        bd = {"due": x["bad"]["due"]} if "due" in x["bad"] else {}
        out.append(dict(x, req=None, recv=None, due=due, status="", note="", pst=prev, pnote=x["note"], bad=bd))
    return out, nodue


def board(items, key, empty):
    B = OrderedDict()
    for x in items:
        b = B.get(x[key])
        if b is None:
            b = B[x[key]] = dict(k=x[key], name=x[key] or empty, n=0, cnt=Counter(), maxlate=0, mail="")
        b["n"] += 1
        b["cnt"][x["st"]] += 1
        if x["late"]:
            b["maxlate"] = max(b["maxlate"], x["late"])
        if key == "owner" and x["mail"] and not b["mail"]:
            b["mail"] = x["mail"]
    out = []
    for b in B.values():
        c = b["cnt"]
        end = c["done"] + c["na"]
        out.append(dict(k=b["k"], name=b["name"], n=b["n"], cnt={s: c.get(s, 0) for s in ST_NAME}, end=end,
                        left=sum(c[s] for s in ("late", "soon", "part", "open", "todo")), pct=round(end / b["n"] * 100, 1),
                        maxlate=b["maxlate"], mail=b["mail"]))
    if key == "owner":
        out.sort(key=lambda b: (-b["cnt"]["late"], -b["maxlate"], -b["left"], b["name"]))
    return out


def _dline(i, x, tail):
    a = f"[{x['area']}] " if x["area"] else ""
    no = f" (번호 {x['no']})" if x["no"] else ""
    part = " · 일부만 받음" if x["base"] == "part" else ""
    return f"{i}. {a}{x['item']}{no} — {tail}{part}"


def _mail(owner, lates, soons, d):
    co = d["co"]
    if lates:
        subj = f"[{co} 감사] 기한이 지난 요청 자료 {len(lates)}건" if co else f"[감사 자료 요청] 기한이 지난 자료 {len(lates)}건"
        if soons:
            subj += f" · 기한이 다가오는 자료 {len(soons)}건"
    else:
        subj = f"[{co} 감사] 기한이 다가오는 요청 자료 {len(soons)}건" if co else f"[감사 자료 요청] 기한이 다가오는 자료 {len(soons)}건"
    me = " ".join(v for v in (d["aud"], d["who"]) if v)
    what = " ".join(v for v in (co, f"{d['period'].year}년 {d['period'].month}월 {d['period'].day}일로 끝나는 보고기간" if d["period"] else "") if v)
    what = (what + " 감사") if what else "감사"
    L = [f"{owner}님, 안녕하세요." if owner else "담당자님, 안녕하세요.", f"{me}입니다." if me else "감사팀입니다.", ""]
    if lates:
        L.append(f"{what}를 위해 요청드린 자료 가운데 아래 {len(lates)}건이 기한을 지났습니다.")
        L.append(f"{_kd(d['reply'])}까지 보내 주시거나, 어려우시면 보내 주실 수 있는 날짜를 알려 주세요." if d["reply"]
                 else "보내 주실 수 있는 날짜를 알려 주시면 일정에 맞추겠습니다.")
        L.append("")
        L += [_dline(i, x, f"기한 {_kd(x['due'])}, {x['late']}일 지남") for i, x in enumerate(lates, 1)]
    if soons:
        if lates:
            L += ["", "기한이 다가오는 자료도 함께 알려 드립니다.", ""]
        else:
            L += [f"{what}를 위해 요청드린 자료 가운데 아래 {len(soons)}건의 기한이 다가옵니다.", "기한 안에 보내 주시면 일정에 맞출 수 있습니다.", ""]
        L += [_dline(i, x, f"기한 {_kd(x['due'])}, " + ("오늘까지" if x["left"] == 0 else f"{x['left']}일 남음")) for i, x in enumerate(soons, 1)]
    L += ["", "이미 보내셨다면 이 메일은 넘기셔도 됩니다. 감사합니다."]
    sig = [v for v in (d["aud"], " ".join(v for v in (d["who"], d["tel"]) if v)) if v]
    if sig:
        L += [""] + sig
    return subj, "\n".join(L)


def drafts(items, o, d):
    """회사 담당자마다 독촉 메일 초안 — 요청한 자료(받지 않음 · 일부 받음) 가운데 기한 넘음(켜면 기한 임박도)."""
    by, skipped = OrderedDict(), 0
    for x in items:
        if x["base"] not in ("open", "part"):
            if x["base"] == "todo" and x["st"] == "late":
                skipped += 1
            continue
        if x["st"] == "late" or (o["soon_in"] and x["st"] == "soon"):
            by.setdefault(x["owner"], []).append(x)
    out = []
    for owner, xs in by.items():
        lates = sorted((x for x in xs if x["st"] == "late"), key=lambda x: (-x["late"], x["ln"]))
        soons = sorted((x for x in xs if x["st"] == "soon"), key=lambda x: (x["left"], x["ln"]))
        subj, body = _mail(owner, lates, soons, d)
        mail = next((x["mail"] for x in lates + soons if x["mail"]), "")
        out.append(dict(owner=owner, name=owner or "(담당자 없음)", mail=mail, late=len(lates), soon=len(soons),
                        maxlate=lates[0]["late"] if lates else 0, ids=[x["id"] for x in lates + soons], subject=subj, body=body))
    out.sort(key=lambda m: (-m["late"], -m["maxlate"], -m["soon"], not m["owner"], m["name"]))
    return out, skipped


def _opts(x):
    x = x or {}
    o = dict(DEFAULTS)
    v = str(x.get("today") or "").strip()
    try:
        o["today"] = dt.date.fromisoformat(v) if v else dt.date.today()
    except ValueError:
        raise ValueError("오늘 날짜를 YYYY-MM-DD 모양으로 넣어 주세요.") from None
    for k, nm, lo, hi in (("soon", "기한 임박 기준", 0, 60), ("months", "이월 개월 수", 1, 36)):
        v = x.get(k)
        try:
            o[k] = int(float(v)) if v not in (None, "") else DEFAULTS[k]
        except (TypeError, ValueError):
            raise ValueError(f"{nm}은 숫자로 넣어 주세요.") from None
        if not lo <= o[k] <= hi:
            raise ValueError(f"{nm}은 {lo}~{hi}로 넣어 주세요.")
    o["soon_in"] = bool(x.get("soon_in"))
    o["roll"] = bool(x.get("roll"))
    return o


def _dopts(x):
    x = x or {}
    d = {k: str(x.get(k) or "").strip()[:200] for k in ("co", "aud", "who", "tel")}
    for k, nm in (("period", "보고기간말"), ("reply", "회신 요청일")):
        v = str(x.get(k) or "").strip()
        try:
            d[k] = dt.date.fromisoformat(v) if v else None
        except ValueError:
            raise ValueError(f"{nm}을 YYYY-MM-DD 모양으로 넣어 주세요.") from None
    return d


def _edits(x):
    out = {}
    for k, e in (x or {}).items():
        if not isinstance(e, dict) or "recv" not in e:
            continue
        v = str(e.get("recv") or "").strip()
        if v:
            try:
                dt.date.fromisoformat(v)
            except ValueError:
                raise ValueError("받은 날은 YYYY-MM-DD 모양으로 넣어 주세요.") from None
        out[str(k)] = {"recv": v}
    return out


def _store(files):
    b = files.get("book") if isinstance(files, dict) else None
    if not b:
        raise ValueError("요청 목록 파일을 넣어 주세요.")
    return dict(book=dict(name=str(b.get("name") or "요청 목록"), data=jet._b64(b.get("b64")), cache=None))


def _pub(x):
    """화면 · 조서로 넘기는 모양 (날짜는 글)."""
    y = {k: v for k, v in x.items() if k not in DATES}
    for k in DATES:
        y[k] = _iso(x[k])
    return y


def run(st):
    t0 = time.time()
    o = _opts(st.get("opts"))
    d = _dopts(st.get("draft"))
    edits = _edits(st.get("edits"))
    fid = str(st.get("id") or "")
    if st.get("files"):
        F = _store(st["files"])
        fid = f"{int(time.time() * 1000):x}"
        _FILES[fid] = F
        while len(_FILES) > KEEP:
            _FILES.popitem(last=False)
    else:
        F = _FILES.get(fid)
        if F is None:
            raise ValueError("넣은 파일이 메모리에 없습니다 — 파일을 다시 넣어 주세요 (대시보드를 다시 켜면 지워집니다).")
    K = F["book"]
    sig = json.dumps([st.get("map"), st.get("sheet")], sort_keys=True, default=str)
    if K["cache"] and K["cache"][0] == sig:
        info, recs = K["cache"][1]
    else:
        info, recs = read_book(K["name"], K["data"], st.get("map") or None, st.get("sheet") or None)
        K["cache"] = (sig, (info, recs)) if not info["need"] else None
    oj = dict(o, today=o["today"].isoformat())
    dj = dict(d, period=_iso(d["period"]), reply=_iso(d["reply"]))
    base = dict(id=fid, book=info, opts=oj, draft=dj, made=dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    if info["need"]:
        base["need"] = [ROLE_NAME[r] for r in info["need"]]
        base["say"] = [f"요청 목록에서 {' · '.join(base['need'])} 열을 찾지 못했습니다 — 아래 열 맞추기에서 골라 주세요"]
        return base
    if not recs:
        raise ValueError("요청 목록에 읽을 줄이 없습니다.")
    has = set(info["map"])
    items = [dict(r, id=f"r{r['ln']}", bad=dict(r["bad"]), edited=False) for r in recs]
    say, nodue = [], 0
    if o["roll"]:
        items, nodue = roll(items, dict(o, has0=has))
        has |= {"req", "recv", "status", "note", "pst", "pnote"}
    for x in items:
        e = edits.get(x["id"])
        if not e:
            continue
        sk = skey(x["status"])
        x["recv"] = dt.date.fromisoformat(e["recv"]) if e["recv"] else None
        x["bad"].pop("recv", None)
        if x["recv"] and sk not in ("part", "na"):
            x["status"] = "받음"
        elif not x["recv"] and sk == "done":
            x["status"] = ""
        x["edited"] = True
    for x in items:
        x.update(judge(x, has, o))
        x["say"] = _say(x)
    areas = board(items, "area", "(영역 없음)")
    owners = board(items, "owner", "(담당자 없음)")
    mails, skipped = drafts(items, o, d)
    if info["total"]:
        say.append(f"요청 목록의 합계 줄 {info['total']:,}개를 뺌")
    if info["blank"]:
        say.append(f"요청 자료가 빈 줄 {info['blank']:,}개를 뺌")
    for k, v in info["bad"].items():
        say.append(f"요청 목록의 {k} 칸 {v:,}곳을 날짜로 읽지 못함 — 연도가 앞인 날짜(2025-03-15 · 2025.3.15)나 엑셀 날짜로 적어 주세요")
    if "due" not in has:
        say.append("기한 열이 없어 기한 넘음 · 기한 임박을 보지 않음 — 열 맞추기에서 고를 수 있습니다")
    if "recv" not in has and "status" not in has:
        say.append("받은 날 · 상태 열이 없어 받았는지 모름 — 모두 '못 봄' (열 맞추기에서 고르거나 목록에 열을 넣어 주세요)")
    if "owner" not in has:
        say.append("회사 담당자 열이 없어 담당자별 상태판과 독촉 초안을 하나로 묶음")
    unk = Counter(x["status"] for x in items if skey(x["status"]) is None)
    if unk:
        say.append(f"알아보지 못한 상태 글 {len(unk)}가지 · {sum(unk.values()):,}건: " + " · ".join(f"'{k}'" for k, _ in unk.most_common(8))
                   + (" …" if len(unk) > 8 else "") + " — 기준표의 낱말로 적거나 받은 날을 넣어 주세요")
    dup = Counter(x["no"] for x in items if x["no"])
    dd = [k for k, n in dup.items() if n > 1]
    if dd:
        say.append(f"같은 번호가 둘 이상인 줄: {' · '.join(dd[:8])}{' …' if len(dd) > 8 else ''}")
    if skipped:
        say.append(f"요청일이 없는데 기한이 지난 자료 {skipped:,}건은 독촉 초안에 넣지 않음 — 요청했는지 확인")
    if mails and "mail" not in has:
        say.append("담당자 메일 열이 없어 독촉 초안의 받는 사람 주소가 비어 있음")
    elif any(not m["mail"] for m in mails):
        say.append("메일 주소가 없는 담당자: " + " · ".join(m["name"] for m in mails if not m["mail"]))
    if o["roll"]:
        say.append(f"작년 목록을 이월함 — 기한을 {o['months']}개월 옮기고 요청일 · 받은 날 · 상태 · 메모를 비움(작년 상태 · 작년 메모 열에 남김)"
                   + (f". 기한이 빈 자료 {nodue:,}건은 빈 칸 그대로" if nodue else ""))
    cnt = Counter(x["st"] for x in items)
    rid = f"{fid}-{int(time.time() * 1000) % 100000:x}"
    R = dict(base, rid=rid, items=[_pub(x) for x in items], areas=areas, owners=owners, mails=mails, say=say,
             count={k: cnt.get(k, 0) for k in ST_NAME}, has=sorted(has), rolled=o["roll"], edits=edits, sec=round(time.time() - t0, 1))
    _LAST[rid] = R
    while len(_LAST) > KEEP:
        _LAST.popitem(last=False)
    return R


def criteria():
    words = [dict(k=k, name={"na": "해당 없음", "part": "일부 받음", "done": "받음", "open": "받지 않음", "todo": "요청 전"}[k], ws=" · ".join(ws))
             for k, ws in _W.items()]
    return dict(
        checks=[
            dict(name="받았는지", how="상태 글이 '해당 없음' 낱말이면 해당 없음, '일부' · '부분' · 'partial'이 들어 있으면(괄호 안이라도 — 받음(일부) · "
                                   "제출(일부 미제출)) 받은 날이 있어도 일부 받음. 그 밖에는 받은 날이 있으면 받음. 받은 날이 없으면 상태 글을 기준표 낱말로만 읽음"
                                   "(띄어쓰기 · 괄호 안 글 · 대소문자는 보지 않음) — 기준표에 없는 글 중 '미'로 시작하거나 '예정'이 든 글은 받지 않음('미해당'은 기준표의 해당 없음). 받은 날 · 상태가 모두 빈 칸이면 받지 않은 것으로 봄 "
                                   "(요청일 열이 있는데 요청일도 비었으면 '요청 전')",
                 diff="알아보지 못한 상태 글, 날짜로 읽지 못한 받은 날, 받은 날 · 상태 열이 모두 없는 목록은 '못 봄' — 받았는지 정하지 않음"),
            dict(name="기한", how="받지 않은 자료(일부 받음 · 요청 전 포함)의 기한이 오늘보다 앞이면 기한 넘음(지난 날 수), 오늘부터 '기한 임박 기준' 날수 안이면 기한 임박. "
                                 "달력 날로 셈(쉬는 날을 빼지 않음)",
                 diff="기한이 빈 칸이거나 날짜로 읽지 못하면 '기한 없음'으로 알리고 넘었는지 정하지 않음"),
            dict(name="늦게 받음", how="받은 날이 기한보다 뒤면 며칠 늦었는지",
                 diff="살펴볼 것에 적음 — 경영진이 자료를 크게 늦게 준 일은 지배기구에 알릴 '감사 중 겪은 중요한 어려움'이 될 수 있음 (ISA 260 문단 16(b) · A18)"),
            dict(name="날짜 앞뒤", how="받은 날 < 요청일, 기한 < 요청일, 받은 날이나 요청일이 오늘보다 뒤",
                 diff="살펴볼 것에 '날짜 확인' — 날짜를 고쳐 넣지 않음"),
            dict(name="상태판", how="영역 · 회사 담당자마다 상태별 건수, 끝난 비율(받음 + 해당 없음 ÷ 전체), 가장 오래 넘은 날 수. 담당자는 기한 넘음이 많은 순서",
                 diff="영역 · 담당자 칸이 빈 자료는 '(영역 없음)' · '(담당자 없음)'으로 묶음"),
            dict(name="독촉 메일 초안", how="회사 담당자마다 요청한 자료(받지 않음 · 일부 받음) 가운데 기한 넘음을 오래 넘은 순서로 모아 메일 글을 만듦. "
                                         "'기한 임박도 넣기'를 켜면 임박 자료를 따로 적음",
                 diff="보내지 않음 — 복사해서 직접 보냄. 요청일이 없는데 기한이 지난 자료는 넣지 않고 알림. 메일 주소가 없으면 알림"),
            dict(name="작년 목록 이월", how="넣은 목록을 작년 목록으로 보고 기한을 '이월 개월 수'만큼 옮김(그달에 없는 날은 그달 마지막 날). "
                                         "요청일 · 받은 날 · 상태 · 메모는 비우고, 작년 상태(늦게 받은 날 수 포함) · 작년 메모를 따로 남김",
                 diff="기한이 빈 자료는 빈 칸 그대로 — 날짜를 지어 넣지 않음. 조서 엑셀 '요청 목록' 시트가 올해 목록이 됨"),
        ],
        verdicts=[dict(k="late", name=ST_NAME["late"], say="받지 않았고 기한이 지남 — 지난 날 수"),
                  dict(k="soon", name=ST_NAME["soon"], say="받지 않았고 기한까지 '기한 임박 기준' 날수 안"),
                  dict(k="part", name=ST_NAME["part"], say="상태 글이 일부 받음 — 기한이 넘거나 다가오면 그쪽으로 보임"),
                  dict(k="open", name=ST_NAME["open"], say="요청했고 아직 받지 않음 (기한이 남았거나 기한 없음)"),
                  dict(k="todo", name=ST_NAME["todo"], say="요청일 · 받은 날 · 상태가 모두 빈 칸이거나 상태 글이 요청 전"),
                  dict(k="done", name=ST_NAME["done"], say="받은 날이 있거나 상태 글이 받음"),
                  dict(k="na", name=ST_NAME["na"], say="상태 글이 해당 없음 · 취소"),
                  dict(k="unseen", name=ST_NAME["unseen"], say="받았는지 정할 수 없음 — 상태 글을 알아보지 못함, 받은 날을 읽지 못함, 받은 날 · 상태 열이 없음")],
        words=words,
        why=[dict(p="외부감사법 제21조 ①", say="감사인은 회사의 회계 장부 · 서류를 열람 · 복사하거나 회계 자료를 내라고 요구할 수 있고, 회사는 지체 없이 따라야 함 [시행 2025. 4. 1.]"),
             dict(p="ISA 210 문단 6(b)(iii)", say="감사를 맡기 전에 경영진이 자기 책임으로 인정할 것 — 재무제표 작성에 관련된 정보에 접근하게 하고, 감사인이 요청하는 추가 정보를 주고, "
                                                 "감사 증거를 얻을 사람을 제한 없이 만나게 함"),
             dict(p="ISA 210 문단 A23", say="감사계약서에 적을 수 있는 것 — 경영진이 재무제표 초안 등을 감사 일정에 맞춰 내주기로 한 약속"),
             dict(p="ISA 260 문단 16(b) · A18", say="감사 중 겪은 중요한 어려움(경영진이 필요한 정보를 크게 늦게 줌, 기대한 정보를 구할 수 없음, 경영진이 감사인에게 제한을 둠 등)은 "
                                                   "지배기구에 알림 — 상황에 따라 감사 범위 제한이 되어 의견 변형으로 이어질 수 있음"),
             dict(p="ISA 260 문단 21", say="지배기구와의 소통은 적시에")],
        roles=[dict(role=ROLE_NAME[r], ex=" · ".join(_SYN[r][:6]), need=r in NEED) for r in ROLES],
        opts=[dict(name="오늘", say="지난 날 · 남은 날을 세는 날 — 기본은 이 컴퓨터의 오늘"),
              dict(name="기한 임박 기준", say=f"기본 {DEFAULTS['soon']}일 — 기한까지 이 날수 안이면 '기한 임박' (0이면 기한 당일만)"),
              dict(name="독촉 초안에 기한 임박도 넣기", say="기본 끔 — 켜면 기한이 다가오는 자료도 초안 아래에 따로 적음"),
              dict(name="작년 목록 이월", say=f"기본 끔 · 이월 개월 수 기본 {DEFAULTS['months']}개월 — 켜면 넣은 목록을 작년 목록으로 보고 올해 목록을 만듦"),
              dict(name="메일에 적을 것", say="회사명 · 보고기간말 · 감사인 · 보내는 사람 · 연락처 · 회신 요청일 — 비우면 그 말을 빼고 씀")],
        read=["제목 줄은 첫 30줄에서 찾고, 모르는 제목이면 '열 맞추기'에서 고름. 합계 줄과 요청 자료가 빈 줄은 뺌",
              "날짜는 연도가 앞인 글(2025-03-15 · 2025.3.15 · 2025년 3월 15일 · 20250315)과 엑셀 날짜만 읽음 — 3/15/2025 같은 모양은 '날짜로 읽지 못함'으로 알림",
              "이 탭이 만든 조서 엑셀을 다시 넣으면 '요청 목록' 시트를 읽음. 화면에서 받은 날을 넣은 자료는 그 시트의 상태를 '받음'으로 적음(지우면 빈 칸)",
              f"요청 목록은 {MAX_ROWS:,}줄까지"],
        skip=["메일 · 메신저로 보내기 — 초안만 만들고 보내지 않음",
              "받은 자료 파일을 열어 내용이 맞는지 보기 — 받았는지(날짜 · 상태 글)만 봄",
              "고객과 자료를 주고받는 공유 공간 — 이 화면은 감사팀이 쓰는 목록 관리",
              "쉬는 날 · 영업일로 기한 세기 — 달력 날로 셈",
              "작년 목록과 올해 목록을 맞대어 빠진 요청 찾기"],
        src=ISA_SRC, checked=CHECKED,
    )


def _get(rid):
    R = _LAST.get(str(rid or ""))
    if not R:
        raise ValueError("결과가 메모리에 없습니다 — [상태 보기]를 다시 눌러 주세요 (대시보드를 다시 켜거나 결과를 여러 번 새로 만들면 지워집니다).")
    return R


def _d(s):
    return dt.date.fromisoformat(s) if s else ""


def xlsx(rid, marks):
    R = _get(rid)
    marks = marks or {}
    o, d = R["opts"], R["draft"]
    bk = xlw.Book()
    s = bk.sheet("요약", widths=[26, 100])
    s.row(["자료 요청(PBC) 관리 — 상태판 · 기한 넘은 자료 · 독촉 초안" + (" (작년 목록 이월)" if R["rolled"] else "")], ["title"])
    s.blank()
    K = R["book"]
    cols = " · ".join(f"{ROLE_NAME[r]}={next((c['head'] for c in K['cols'] if c['j'] == j), j)}" for r, j in K["map"].items())
    for k, v in (("만든 시각", R["made"]), ("만든 곳", "대시보드 ⑳ 자료 요청(PBC) 관리"),
                 ("요청 목록", f"{K['name']}{' · ' + K['sheet'] if K['sheet'] else ''} · {K['head_row']}째 줄 제목 · {K['n']:,}줄 · 열: {cols}"),
                 ("오늘", o["today"]), ("기한 임박 기준", f"{o['soon']}일"), ("독촉 초안에 기한 임박", "넣음" if o["soon_in"] else "넣지 않음"),
                 ("작년 목록 이월", f"함 — {o['months']}개월" if R["rolled"] else "하지 않음")):
        s.row([k, v], ["b", ""])
    s.blank()
    s.head(["상태", "자료 수"])
    for k, nm in ST_NAME.items():
        s.row([nm, R["count"][k]], ["b", "num"])
    s.row(["독촉 초안", f"{len(R['mails'])}명"], ["b", ""])
    for x in R["say"]:
        s.row(["알림", x], ["b", ""])

    s = bk.sheet("상태판", widths=[30, 8, 8, 10, 10, 10, 10, 10, 10, 8, 10, 8, 14, 30], freeze=0)
    hd = ["전체", "끝남", "끝난 비율"] + list(ST_NAME.values()) + ["가장 오래 넘은 날"]
    for title, key, rows in (("영역", "area", R["areas"]), ("회사 담당자", "owner", R["owners"])):
        s.row([f"{title}별"], ["b"])
        s.head([title] + hd + (["메일"] if key == "owner" else []))
        for b in rows:
            s.row([b["name"], b["n"], b["end"], b["pct"] / 100] + [b["cnt"][k] for k in ST_NAME] + [b["maxlate"] or ""] + ([b["mail"]] if key == "owner" else []),
                  ["", "num", "num", "pct"] + ["num"] * (len(ST_NAME) + 1) + [""])
        s.blank()

    items = R["items"]
    late = sorted((x for x in items if x["st"] == "late"), key=lambda x: (-x["late"], x["ln"]))
    s = bk.sheet("기한 넘은 자료", widths=[8, 16, 44, 16, 26, 12, 12, 8, 14, 50, 30], freeze=1, filt=True)
    s.head(["번호", "영역", "요청 자료", "회사 담당자", "담당자 메일", "요청일", "기한", "지난 날", "상태 글", "살펴볼 것", "화면 메모"])
    for x in late:
        s.row([x["no"], x["area"], x["item"], x["owner"], x["mail"], _d(x["req"]), _d(x["due"]), x["late"], x["status"],
               " · ".join(([ST_NAME[x["base"]]] if x["base"] != "open" else []) + x["flags"]), (marks.get(x["id"]) or {}).get("memo") or ""],
              ["", "", "", "", "", "", "", "num", "", "", ""])

    s = bk.sheet("독촉 초안", widths=[18, 28, 10, 10, 50, 100], freeze=1)
    s.head(["회사 담당자", "메일", "기한 넘음", "기한 임박", "제목", "본문 (보내지 않음 — 복사해서 씀)"])
    for m in R["mails"]:
        s.row([m["name"], m["mail"], m["late"], m["soon"], m["subject"], m["body"]], ["", "", "num", "num", "", ""])

    s = bk.sheet(SHEET, widths=[8, 16, 44, 16, 26, 14, 12, 12, 12, 12, 30, 26, 30, 12, 8, 50, 30], freeze=1, filt=True)
    s.head(list(ROLE_NAME.values()) + ["판정", "지난 날", "살펴볼 것", "화면 메모"])
    for x in items:
        s.row([x["no"], x["area"], x["item"], x["owner"], x["mail"], x["aud"], _d(x["req"]), _d(x["due"]), _d(x["recv"]), x["status"], x["note"],
               x["pst"], x["pnote"], ST_NAME[x["st"]], x["late"] or "", " · ".join(([x["why"]] if x["why"] else []) + x["flags"]),
               (marks.get(x["id"]) or {}).get("memo") or ""],
              ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "num", "", ""])

    c = criteria()
    s = bk.sheet("기준", widths=[24, 80, 70])
    s.head(["보는 것", "어떻게", "알리는 것"])
    for x in c["checks"]:
        s.row([x["name"], x["how"], x["diff"]])
    s.blank()
    s.head(["상태", "뜻", ""])
    for x in c["verdicts"]:
        s.row([x["name"], x["say"]])
    s.blank()
    s.head(["상태 글 → 받았는지", "낱말", ""])
    for x in c["words"]:
        s.row([x["name"], x["ws"]])
    s.blank()
    for x in c["why"]:
        s.row([x["p"], x["say"]], ["b", ""])
    for x in c["opts"]:
        s.row([x["name"], x["say"]], ["b", ""])
    for x in c["read"]:
        s.row(["읽는 법", x])
    for x in c["skip"]:
        s.row(["보지 않는 것", x])
    s.row(["근거 대조", f"{c['src']} · {c['checked']}"])
    return bk.bytes(), f"자료요청{'_이월' if R['rolled'] else ''}_{R['made'][:10]}.xlsx"


def route(method, path, q, body):
    if path == "/api/pbc/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/pbc/run":
        return 200, run(st), JSON, None
    if path == "/api/pbc/xlsx":
        data, name = xlsx(st.get("id"), st.get("marks"))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
