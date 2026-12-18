"""㉔ 엑셀 수식 점검 — 넣은 .xlsx/.xlsm의 수식을 읽어 의심 가는 칸을 모은다. 파일은 메모리에서만 읽고 저장하지 않으며 밖으로 보내지 않는다 (DART를 부르지 않음).

수식을 다시 계산하지 않는다 — 파일에 적힌 수식 글과, 엑셀이 마지막으로 저장할 때의 값만 본다.
이웃 칸과 같은 수식인지는 '자기 자리에서 몇 칸 떨어진 곳을 보는가'로 바꿔 견준다 (B5의 =A5*2 와 B6의 =A6*2 는 같은 수식).
"""

import base64
import bisect
import datetime as dt
import io
import json
import posixpath
import re
import sys
import time
import zipfile
from collections import OrderedDict
from urllib.parse import quote, unquote
from xml.etree import ElementTree as ET

import xlw

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
WEB = sys.platform == "emscripten"
MAXBYTES = 60 * 1024 * 1024
MAXOPEN = 900 * 1024 * 1024
MAXCELLS = 500_000 if WEB else 1_500_000
MAXEDGE = 800_000 if WEB else 3_000_000
MAXLIST = 1500
KEEP = 2

RULES = [("err", "bad", "오류값 · 끊긴 참조", "저장된 값이 #DIV/0!·#N/A 같은 오류이거나, 수식·이름 정의 안에 #REF!가 있는 칸. 다른 오류 칸을 따라 번진 칸은 세기만 하고 처음 칸만 적습니다."),
         ("circ", "bad", "순환참조", "자기 자신을 (몇 칸을 거쳐서라도) 다시 보는 수식. 반복 계산을 켜 둔 파일이면 참고로 낮춥니다."),
         ("odd", "warn", "이웃과 다른 수식", "양옆(또는 위아래)이 서로 같은 수식인데 그 칸만 다른 것. 같은 수식이 셋 이상 이어지는 줄 안쪽만 보고, 다른 방향의 이웃과 같은 수식이면 뺍니다."),
         ("typed", "warn", "수식 줄에 끼인 숫자", "같은 수식이 이어지는 줄 안쪽에 수식 대신 숫자가 적힌 칸."),
         ("sum", "warn", "합계에서 빠진 칸", "SUM·SUBTOTAL이 더하는 줄과 합계 칸 사이에 더하지 않은 숫자가 있는 것. 더하는 줄 바로 앞의 숫자는 참고로 적습니다 (날짜·연도·다른 합계는 뺌)."),
         ("txt", "warn", "글자로 저장된 숫자", "숫자처럼 보이지만 글자로 저장돼, 그 칸이 든 범위를 더하는 수식이 세지 않는 칸."),
         ("blank", "info", "빈 칸을 보는 수식", "한 칸을 가리키는데 그 칸이 비어 있는 수식 (빈 칸인지 묻는 수식은 뺌)."),
         ("hard", "info", "수식 속에 적힌 숫자", "=B5*1.1 처럼 곱하고 더하는 자리에 바로 적힌 숫자. 0·1·2·12·100·365·1000 같은 단위 숫자는 뺍니다."),
         ("ext", "info", "바깥 파일 연결", "다른 엑셀 파일을 보는 수식 — 파일마다 한 줄."),
         ("set", "info", "파일 설정", "저장된 계산 방식이 수동이거나, 숨긴 시트에 숫자·수식이 있거나, 저장된 값이 없는 수식.")]
TONE = {k: t for k, t, *_ in RULES}
NAME = {k: n for k, _, n, _ in RULES}
_UNIT = {0, 1, 2, 4, 7, 10, 12, 24, 30, 52, 60, 100, 360, 365, 366, 1000, 10000, 100000, 1000000, 100000000}

_PRE = r"(?:'(?:[^']|'')+'|(?:\[\d+\])?[\w.]+)!"
_A = r"\$?[A-Z]{1,3}\$?[1-9]\d{0,6}"
_TOK = re.compile(r'"(?:[^"]|"")*"'
                  rf"|(?P<p>{_PRE})?(?<![\w.$])(?:(?P<a>{_A})(?::(?P<b>{_A}))?|(?P<c>\$?[A-Z]{{1,3}}):(?P<d>\$?[A-Z]{{1,3}})|(?P<e>\$?[1-9]\d{{0,6}}):(?P<g>\$?[1-9]\d{{0,6}}))(?![\w.(!])")
_CELL = re.compile(r"(\$?)([A-Z]{1,3})(\$?)(\d+)")
_SUMF = re.compile(r"(?:\bSUM\(|\bSUBTOTAL\(\s*(?:9|109)\s*,)\s*$")
_AGG = re.compile(r"\b(?:SUM|SUMPRODUCT|AVERAGE|MAX|MIN|MEDIAN|COUNT|SUBTOTAL|STDEV[.SP]*|NPV|IRR|XNPV|XIRR)\(")
_ASKBLANK = re.compile(r'ISBLANK|=\s*""|<>\s*""|IFERROR|\bLEN\(|\bCOUNTA?\(|\bCOUNTBLANK\(|\bN\(|\bT\(')
_NUMTXT = re.compile(r"^\s*[-+(△▲]?\s*\d[\d,]*(?:\.\d+)?\s*\)?\s*%?\s*$")
_CONST = re.compile(r"(?<![\w.])(\d+(?:\.\d+)?)(%?)(?![\w.(])")


def colnum(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def col(c):
    return xlw.col(c - 1)


def a1(r, c):
    return f"{col(c)}{r}"


def _pt(s, r, c):
    """'$B5' → (열 고정?, 열(고정) 또는 떨어진 칸 수, 행 고정?, 행 …)"""
    m = _CELL.fullmatch(s)
    cc, rr = colnum(m.group(2)), int(m.group(4))
    if cc > 16384 or rr > 1048576:
        return None
    ca, ra = bool(m.group(1)), bool(m.group(3))
    return ca, cc if ca else cc - c, ra, rr if ra else rr - r


def parse(text, r, c):
    """(r,c) 칸의 수식 글 → 토막들. 글 토막은 str, 참조는 ('c'|'r'|'C'|'R', 시트 글, 앞, 뒤)."""
    out, i = [], 0
    for m in _TOK.finditer(text):
        if m.group(0)[0] == '"':
            continue
        pre = m.group("p") or ""
        if m.group("a"):
            a = _pt(m.group("a"), r, c)
            b = _pt(m.group("b"), r, c) if m.group("b") else None
            if a is None or (m.group("b") and b is None):
                continue
            t = ("r" if b else "c", pre, a, b)
        elif m.group("c"):
            f = lambda s: (s[0] == "$", colnum(s.lstrip("$")) - (0 if s[0] == "$" else c))
            t = ("C", pre, f(m.group("c")), f(m.group("d")))
        else:
            f = lambda s: (s[0] == "$", int(s.lstrip("$")) - (0 if s[0] == "$" else r))
            t = ("R", pre, f(m.group("e")), f(m.group("g")))
        if m.start() > i:
            out.append(text[i:m.start()])
        out.append(t)
        i = m.end()
    if i < len(text):
        out.append(text[i:])
    return tuple(out)


def show(parts, r, c):
    """토막들을 (r,c) 칸에 놓았을 때의 수식 글 (벗어나면 #REF!)"""
    def cell(p):
        ca, cv, ra, rv = p
        cc, rr = cv if ca else c + cv, rv if ra else r + rv
        return f"{'$' if ca else ''}{col(cc)}{'$' if ra else ''}{rr}" if 1 <= cc <= 16384 and 1 <= rr <= 1048576 else "#REF!"
    s = []
    for t in parts:
        if isinstance(t, str):
            s.append(t)
        elif t[0] in "cr":
            s.append(t[1] + cell(t[2]) + (":" + cell(t[3]) if t[3] else ""))
        elif t[0] == "C":
            s.append(t[1] + ":".join(f"{'$' if p[0] else ''}{col(max(1, p[1] if p[0] else c + p[1]))}" for p in t[2:]))
        else:
            s.append(t[1] + ":".join(f"{'$' if p[0] else ''}{max(1, p[1] if p[0] else r + p[1])}" for p in t[2:]))
    return "".join(s)


def spot(t, r, c, sheet):
    """참조 토막 → (시트 이름, 위, 왼쪽, 아래, 오른쪽) — 바깥 파일이면 None"""
    k, pre, a, b = t
    if pre:
        pre = pre[:-1]
        if pre.startswith("'"):
            pre = pre[1:-1].replace("''", "'")
        if "[" in pre:
            return None
        sheet = pre
    if k in "cr":
        c1, r1 = a[1] if a[0] else c + a[1], a[3] if a[2] else r + a[3]
        if k == "c":
            return sheet, r1, c1, r1, c1
        c2, r2 = b[1] if b[0] else c + b[1], b[3] if b[2] else r + b[3]
    elif k == "C":
        c1, c2, r1, r2 = a[1] if a[0] else c + a[1], b[1] if b[0] else c + b[1], 1, 1048576
    else:
        r1, r2, c1, c2 = a[1] if a[0] else r + a[1], b[1] if b[0] else r + b[1], 1, 16384
    return sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


class Sheet:
    def __init__(self, name, state):
        self.name, self.state = name, state
        self.cells = {}
        self.hidden = 0


class Book:
    pass


def _tag(e):
    return e.tag.rsplit("}", 1)[-1]


def _rels(z, part):
    p = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if p not in z.namelist():
        return {}
    out = {}
    for e in ET.fromstring(z.read(p)):
        t = e.get("Target") or ""
        if e.get("TargetMode") != "External":
            t = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(part), t))
        out[e.get("Id")] = t
    return out


def _dates(z):
    """styles.xml → 칸 모양 번호마다 날짜 서식인가"""
    if "xl/styles.xml" not in z.namelist():
        return []
    root, cust, xfs = ET.fromstring(z.read("xl/styles.xml")), {}, []
    for e in root.iter():
        if _tag(e) == "numFmt":
            cust[int(e.get("numFmtId") or 0)] = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]', "", e.get("formatCode") or "")
    for e in root:
        if _tag(e) == "cellXfs":
            for x in e:
                n = int(x.get("numFmtId") or 0)
                xfs.append(14 <= n <= 22 or 27 <= n <= 36 or 45 <= n <= 58 or bool(re.search(r"[yd]|m{3}", cust.get(n, ""), re.I)))
    return xfs


def _strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    out = []
    for _, e in ET.iterparse(io.BytesIO(z.read("xl/sharedStrings.xml"))):
        if _tag(e) == "si":
            out.append("".join(t.text or "" for k in e for t in ([k] if _tag(k) == "t" else [q for q in k if _tag(q) == "t"] if _tag(k) == "r" else [])))
            e.clear()
    return out


def load(data, name=""):
    if not data:
        raise ValueError("파일이 비어 있습니다.")
    if len(data) > MAXBYTES:
        raise ValueError(f"파일이 너무 큽니다 — {MAXBYTES // 1024 // 1024}MB까지 읽습니다.")
    if data[:4] == b"\xd0\xcf\x11\xe0":
        raise ValueError("암호가 걸린 파일이거나 옛 .xls 파일이라 읽지 못합니다 — 엑셀에서 암호를 풀어 .xlsx 사본으로 저장한 뒤 넣어 주세요.")
    if data[:2] != b"PK":
        raise ValueError("엑셀 통합 문서(.xlsx · .xlsm)가 아닙니다.")
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile:
        raise ValueError("엑셀 파일이 손상돼 열지 못했습니다.") from None
    names = set(z.namelist())
    if "xl/workbook.bin" in names:
        raise ValueError("이진 통합 문서(.xlsb)는 읽지 못합니다 — 엑셀에서 '다른 이름으로 저장'으로 .xlsx(또는 .xlsm) 사본을 만들어 넣어 주세요.")
    if "xl/workbook.xml" not in names:
        raise ValueError("엑셀 통합 문서(.xlsx · .xlsm)가 아닙니다.")
    if sum(i.file_size for i in z.infolist()) > MAXOPEN:
        raise ValueError("압축을 푼 크기가 너무 커서 읽지 않습니다.")
    B = Book()
    B.name, B.sheets, B.links, B.names, B.manual, B.iterate = name, [], {}, [], False, False
    root, rel = ET.fromstring(z.read("xl/workbook.xml")), _rels(z, "xl/workbook.xml")
    rid = lambda e: next((v for k, v in e.attrib.items() if k.endswith("}id")), None)
    todo = []
    for e in root.iter():
        t = _tag(e)
        if t == "sheet":
            todo.append((e.get("name") or "", e.get("state") or "visible", rel.get(rid(e))))
        elif t == "externalReference":
            p = rel.get(rid(e)) or ""
            tgt = next(iter(_rels(z, p).values()), "")
            B.links[len(B.links) + 1] = unquote(re.split(r"[\\/]", tgt)[-1]) or "(이름 없음)"
        elif t == "definedName":
            B.names.append((e.get("name") or "", (e.text or "").strip(), e.get("hidden") == "1"))
        elif t == "calcPr":
            B.manual, B.iterate = e.get("calcMode") == "manual", e.get("iterate") in ("1", "true")
    date, ss, total = _dates(z), _strings(z), 0
    PARTS = {}
    for nm, state, part in todo:
        if not part or part not in names or not re.search(r"worksheets/", part):
            continue
        S = Sheet(nm, state)
        shared, r, c = {}, 0, 0
        cells = S.cells
        with z.open(part) as f:
            for ev, e in ET.iterparse(f, events=("start", "end")):
                t = e.tag[e.tag.rfind("}") + 1:]
                if ev == "start":
                    if t == "row":
                        r = int(e.get("r") or r + 1)
                        c = 0
                        S.hidden += e.get("hidden") in ("1", "true")
                    continue
                if t == "c":
                    ref = e.get("r")
                    if ref:
                        m = _CELL.fullmatch(ref)
                        c, r = colnum(m.group(2)), int(m.group(4))
                    else:
                        c += 1
                    typ, v, fx = e.get("t") or "n", None, None
                    for k in e:
                        kt = k.tag[k.tag.rfind("}") + 1:]
                        if kt == "v":
                            v = k.text
                        elif kt == "is":
                            v, typ = "".join(q.text or "" for q in k.iter() if _tag(q) == "t"), "str"
                        elif kt == "f":
                            ft, si = k.get("t"), k.get("si")
                            if ft == "dataTable":
                                fx = ("(데이터 표)",)
                            elif k.text:
                                fx = parse(k.text, r, c)
                                if ft == "shared":
                                    shared[si] = fx
                            elif ft == "shared":
                                fx = shared.get(si)
                    if v is None and fx is None:
                        continue
                    if typ == "s":
                        v = ss[int(v)] if v is not None and int(v) < len(ss) else ""
                        typ = "s"
                    elif typ == "n":
                        try:
                            v = float(v) if v not in (None, "") else None
                        except ValueError:
                            typ = "s"
                    elif typ in ("str", "d"):
                        typ = "s"
                    if fx is None and typ == "s" and not (v or "").strip():
                        continue
                    if fx is not None:
                        fx = PARTS.setdefault(fx, fx)
                    st = int(e.get("s") or 0)
                    cells[(r, c)] = (typ, v, fx, st < len(date) and date[st])
                    total += 1
                    if total > MAXCELLS:
                        raise ValueError(f"값이 든 칸이 {MAXCELLS:,}개를 넘어 읽지 않습니다 — 점검할 시트만 남긴 사본을 넣어 주세요.")
                elif t == "row":
                    e.clear()
        B.sheets.append(S)
    if not B.sheets:
        raise ValueError("읽을 시트가 없습니다.")
    B.total = total
    return B


def _num(x):
    return x is not None and x[0] == "n" and x[1] is not None


def _run3(key, r, c, dr, dc):
    """(r,c)를 사이에 두고 같은 수식이 양쪽에 있고, 그 줄이 한 칸 더 이어지는가 → 그 수식"""
    a = key(r - dr, c - dc)
    if a is None or a != key(r + dr, c + dc):
        return None
    return a if key(r - 2 * dr, c - 2 * dc) == a or key(r + 2 * dr, c + 2 * dc) == a else None


def merge(cells):
    """[(행, 열, 꼬리표)] → [(위, 왼쪽, 아래, 오른쪽, 꼬리표)] — 꼬리표가 같은 이어진 칸을 한 줄로"""
    rows = {}
    for r, c, tag in sorted(cells, key=lambda x: (x[0], x[1])):
        xs = rows.setdefault(r, [])
        if xs and xs[-1][1] == c - 1 and xs[-1][2] == tag:
            xs[-1][1] = c
        else:
            xs.append([c, c, tag])
    out, live = [], {}
    for r in sorted(rows):
        now = {}
        for c1, c2, tag in rows[r]:
            k = (c1, c2, tag)
            if k in live and live[k][2] == r - 1:
                live[k][2] = r
                now[k] = live[k]
            else:
                now[k] = [r, c1, r, c2, tag]
                out.append(now[k])
        live = now
    return [tuple(x) for x in out]


def _sums(S, r, c, fx):
    """(r,c)의 SUM 하나가 빠뜨린 칸 → [(세기, 빠진 칸들)]"""
    got, refs = [], [spot(t, r, c, S.name) for t in fx if not isinstance(t, str)]
    cover = lambda y, x: any(q and q[0] == S.name and q[1] <= y <= q[3] and q[2] <= x <= q[4] for q in refs)

    def bad(y, x):
        v = S.cells.get((y, x))
        if not _num(v) or v[3] or cover(y, x):
            return False
        if v[2] is None:
            return not (v[1] == int(v[1]) and 1900 <= v[1] <= 2100)
        return not any(isinstance(t, str) and (_SUMF.search(t) or "SUBTOTAL" in t) for t in v[2])
    for i, t in enumerate(fx):
        if isinstance(t, str) or t[0] != "r" or t[1] or not i or not isinstance(fx[i - 1], str) or not _SUMF.search(fx[i - 1]) or not (i + 1 < len(fx) and fx[i + 1].lstrip()[:1] == ")"):
            continue
        _, r1, c1, r2, c2 = spot(t, r, c, S.name)
        if c1 == c2 == c and r1 < r2:
            mid = range(r2 + 1, r) if r > r2 else range(r + 1, r1)
            edge = [(r1 - 1, c)] if r > r2 else [(r2 + 1, c)]
            mid = [(y, c) for y in mid]
        elif r1 == r2 == r and c1 < c2:
            mid = range(c2 + 1, c) if c > c2 else range(c + 1, c1)
            edge = [(r, c1 - 1)] if c > c2 else [(r, c2 + 1)]
            mid = [(r, x) for x in mid]
        else:
            continue
        if len(mid) <= 6:
            hit = [p for p in mid if bad(*p)]
            if hit:
                got.append(("warn", hit))
        hit = [p for p in edge if bad(*p)]
        first = S.cells.get((r1, c1)), S.cells.get((r2, c2))
        if hit and all(_num(v) for v in first) and (S.cells[hit[0]][2] is None) == (first[0][2] is None):
            got.append(("info", hit))
    return got


def _cycles(B, by):
    """순환참조 → [칸 목록] 또는 None(연결이 너무 많아 보지 않음)"""
    nodes = {(si, p) for si, S in enumerate(B.sheets) for p, v in S.cells.items() if v[2] is not None}
    idx = {}
    for si, (r, c) in nodes:
        idx.setdefault((si, c), []).append(r)
    cols = {}
    for (si, c), rs in idx.items():
        rs.sort()
        cols.setdefault(si, []).append(c)
    for cs in cols.values():
        cs.sort()
    count = [0]

    def out(n):
        si, (r, c) = n
        got = []
        for t in B.sheets[si].cells[(r, c)][2]:
            if isinstance(t, str):
                continue
            q = spot(t, r, c, B.sheets[si].name)
            sj = by.get(q[0].lower()) if q else None
            if sj is None:
                continue
            _, r1, c1, r2, c2 = q
            if r1 == r2 and c1 == c2:
                if (sj, (r1, c1)) in nodes:
                    got.append((sj, (r1, c1)))
                continue
            cs = cols.get(sj, [])
            for cc in cs[bisect.bisect_left(cs, c1):bisect.bisect_right(cs, c2)]:
                rs = idx[(sj, cc)]
                got += [(sj, (rr, cc)) for rr in rs[bisect.bisect_left(rs, r1):bisect.bisect_right(rs, r2)]]
            if count[0] + len(got) > MAXEDGE:
                raise OverflowError
        count[0] += len(got)
        if count[0] > MAXEDGE:
            raise OverflowError
        return got
    num, low, on, stack, res, i = {}, {}, set(), [], [], 0
    try:
        for root in sorted(nodes):
            if root in num:
                continue
            num[root] = low[root] = i
            i += 1
            stack.append(root)
            on.add(root)
            kids = out(root)
            work = [(root, iter(kids), root in kids)]
            while work:
                n, it, me = work[-1]
                for k in it:
                    if k not in num:
                        num[k] = low[k] = i
                        i += 1
                        stack.append(k)
                        on.add(k)
                        ks = out(k)
                        work.append((k, iter(ks), k in ks))
                        break
                    if k in on:
                        low[n] = min(low[n], num[k])
                else:
                    work.pop()
                    if work:
                        low[work[-1][0]] = min(low[work[-1][0]], low[n])
                    if low[n] == num[n]:
                        comp = []
                        while True:
                            k = stack.pop()
                            on.discard(k)
                            comp.append(k)
                            if k == n:
                                break
                        if len(comp) > 1 or me:
                            res.append(sorted(comp))
    except OverflowError:
        return None
    return res


def check(B):
    """책 하나 → (찾은 것 목록, 시트 표, 알림). 찾은 것 = {k, tone, sheet, r, c, ref, n, f, want, say}"""
    out, notes = [], []
    by = {S.name.lower(): i for i, S in enumerate(B.sheets)}

    def add(k, S, box, say, want=None, tone=None, n=None, f=None):
        r1, c1, r2, c2 = box
        v = S.cells.get((r1, c1)) if S else None
        out.append({"k": k, "tone": tone or TONE[k], "sheet": S.name if S else "", "r": r1, "c": c1, "ref": (a1(r1, c1) + (f":{a1(r2, c2)}" if (r1, c1) != (r2, c2) else "")) if S else "",
                    "n": n or (r2 - r1 + 1) * (c2 - c1 + 1), "f": f if f is not None else "=" + show(v[2], r1, c1) if v and v[2] is not None else (text(v) if v else ""),
                    "want": want, "say": say})
    table, ext, noval, spread, ranges, txts = [], {}, 0, 0, set(), []
    for S in B.sheets:
        cells = S.cells
        key = lambda r, c: (lambda v: v[2] if v else None)(cells.get((r, c)))
        odd, typed, blank, hard, errs, sums = [], [], [], [], [], []
        nf = nn = 0
        kinds = set()
        memo = {}
        for (r, c), v in cells.items():
            typ, val, fx, isdate = v
            if fx is None:
                if typ == "n":
                    nn += 1
                    if not isdate:
                        for dr, dc in ((0, 1), (1, 0)):
                            w = _run3(key, r, c, dr, dc)
                            if w is not None:
                                typed.append((r, c, w))
                                break
                elif typ == "e":
                    errs.append((r, c, v))
                elif typ == "s" and _NUMTXT.match(val):
                    txts.append((S, r, c))
                continue
            nf += 1
            kinds.add(fx)
            if fx not in memo:
                raw = "".join(t if isinstance(t, str) else "\x01" for t in fx)
                bare = re.sub(r'"(?:[^"]|"")*"', '""', raw)
                nums = []
                for m in _CONST.finditer(bare):
                    a, b = bare[:m.start()].rstrip()[-1:], bare[m.end():].lstrip()[:1]
                    x = float(m.group(1))
                    if a != "^" and (a in "+-*/" and a or b in "*/+-" and b) and (m.group(2) or x not in _UNIT):
                        nums.append(m.group(0))
                memo[fx] = ("#REF!" in bare, nums, sorted({int(n) for t in fx if not isinstance(t, str) for n in re.findall(r"\[(\d+)\]", t[1])} | {int(n) for n in re.findall(r"\[(\d+)\][^!]*!", bare)}),
                            bool(_ASKBLANK.search(raw)), bool(_AGG.search(bare)), any(isinstance(t, str) and _SUMF.search(t) for t in fx))
            broken, nums, links, ask, agg, issum = memo[fx]
            if typ == "e" or broken:
                errs.append((r, c, v))
            elif val is None:
                noval += 1
            for n in links:
                ext.setdefault(n, []).append((S, r, c))
            if nums:
                hard.append((r, c, tuple(dict.fromkeys(nums))))
            for dr, dc in ((0, 1), (1, 0)):
                w = _run3(key, r, c, dr, dc)
                if w is not None and w != fx and key(r + dc, c + dr) != fx and key(r - dc, c - dr) != fx:
                    odd.append((r, c, (fx, w)))
                    break
            if issum:
                for tone, hit in _sums(S, r, c, fx):
                    sums.append((r, c, (tone, tuple((y - r, x - c) for y, x in hit))))
            miss = []
            for t in fx:
                if isinstance(t, str):
                    continue
                q = spot(t, r, c, S.name)
                if q is None:
                    continue
                if t[0] == "c":
                    j = by.get(q[0].lower())
                    if j is not None and not ask and (q[1], q[2]) not in B.sheets[j].cells:
                        miss.append(t)
                elif agg:
                    ranges.add((q[0].lower(),) + q[1:])
            if miss:
                blank.append((r, c, tuple(miss)))
        bad = {(r, c) for r, c, _ in errs}
        first = []
        for r, c, v in errs:
            src = False
            for t in v[2] or ():
                if isinstance(t, str) or "#REF!" in "".join(x for x in v[2] if isinstance(x, str)):
                    continue
                q = spot(t, r, c, S.name)
                j = by.get(q[0].lower()) if q else None
                if j is None:
                    continue
                T = B.sheets[j].cells
                if t[0] == "c":
                    src = (q[1], q[2]) != (r, c) and T.get((q[1], q[2]), ("",))[0] == "e"
                elif (q[3] - q[1] + 1) * (q[4] - q[2] + 1) <= 5000:
                    src = any(T.get((y, x), ("",))[0] == "e" for y in range(q[1], q[3] + 1) for x in range(q[2], q[4] + 1))
                elif j == by.get(S.name.lower()):
                    src = any(q[1] <= y <= q[3] and q[2] <= x <= q[4] for y, x in bad)
                if src:
                    break
            if src:
                spread += 1
            else:
                first.append((r, c, (v[1] if v[0] == "e" else "", "#REF!" in show(v[2], r, c) if v[2] else False, v[2] is None)))
        for r1, c1, r2, c2, (e, ref, typed_e) in merge(first):
            add("err", S, (r1, c1, r2, c2), ("수식 안의 참조가 끊겼습니다 (#REF!) — 가리키던 행·열·시트가 지워졌습니다" if ref else f"저장된 값이 {e} 입니다") + (" — 수식이 아니라 값으로 적혀 있습니다" if typed_e else ""))
        for r1, c1, r2, c2, (fx, w) in merge(odd):
            add("odd", S, (r1, c1, r2, c2), "양쪽 이웃의 수식이 서로 같은데 이 칸만 다릅니다", want="=" + show(w, r1, c1))
        for r1, c1, r2, c2, w in merge(typed):
            add("typed", S, (r1, c1, r2, c2), "같은 수식이 이어지는 줄에 숫자가 바로 적혀 있습니다", want="=" + show(w, r1, c1))
        for r1, c1, r2, c2, (tone, hit) in merge(sums):
            where = ", ".join(a1(r1 + y, c1 + x) for y, x in hit)
            add("sum", S, (r1, c1, r2, c2), f"더하는 범위와 합계 사이의 {where}가 빠져 있습니다" if tone == "warn" else f"더하는 범위 바로 옆의 {where}에도 숫자가 있습니다 — 일부러 뺀 것인지 확인하세요", tone=tone)
        for r1, c1, r2, c2, miss in merge(blank):
            add("blank", S, (r1, c1, r2, c2), f"보고 있는 {', '.join(show((t,), r1, c1) for t in miss[:4])}{' 등' if len(miss) > 4 else ''} 칸이 비어 있습니다")
        for r1, c1, r2, c2, nums in merge(hard):
            add("hard", S, (r1, c1, r2, c2), f"수식 안에 {', '.join(nums)}이 적혀 있습니다 — 근거가 되는 칸을 두는 편이 낫습니다")
        table.append({"name": S.name, "state": S.state, "formulas": nf, "kinds": len(kinds), "numbers": nn, "hiddenrows": S.hidden})
        if S.state != "visible" and (nf or nn):
            add("set", S, (0, 0, 0, 0), f"숨긴 시트입니다 — 수식 {nf:,}칸 · 숫자 {nn:,}칸{' (VBA에서만 보이게 숨김)' if S.state == 'veryHidden' else ''}", n=1, f="")
            out[-1].update(ref="", r=0, c=0)
    if txts:
        rs = {}
        for q in ranges:
            rs.setdefault(q[0], []).append(q[1:])
        mark = {}
        for S, r, c in txts:
            if any(a <= r <= d and b <= c <= e for a, b, d, e in rs.get(S.name.lower(), ())[:20000]):
                mark.setdefault(S.name, (S, []))[1].append((r, c, "t"))
        for S, xs in mark.values():
            for r1, c1, r2, c2, _ in merge(xs):
                add("txt", S, (r1, c1, r2, c2), "숫자가 글자로 저장돼 있어 이 칸이 든 범위를 더하는 수식이 세지 않습니다")
    cyc = _cycles(B, by)
    if cyc is None:
        notes.append("수식 사이의 연결이 너무 많아 순환참조는 검사하지 않았습니다.")
    for comp in cyc or []:
        si, (r, c) = comp[0]
        S = B.sheets[si]
        add("circ", S, (r, c, r, c), ("자기 자신을 다시 봅니다: " if len(comp) == 1 else f"{len(comp)}칸이 서로를 돌아가며 봅니다: ") + " · ".join((f"{B.sheets[j].name}!" if j != si else "") + a1(*p) for j, p in comp[:8]) + (" …" if len(comp) > 8 else "")
            + (" — 이 파일은 반복 계산이 켜져 있습니다" if B.iterate else ""), tone="info" if B.iterate else None, n=len(comp))
    for n, xs in sorted(ext.items()):
        S, r, c = xs[0]
        add("ext", S, (r, c, r, c), f"'{B.links.get(n, f'{n}번째 연결')}' 파일을 보는 수식이 {len(xs):,}칸 있습니다 — 첫 칸만 적습니다", n=len(xs))
    for n in sorted(set(B.links) - set(ext)):
        add("ext", None, (0, 0, 0, 0), f"'{B.links[n]}' 파일에 연결돼 있지만 그 파일을 보는 칸 수식은 없습니다 (이름 정의·차트·조건부 서식일 수 있음)", n=1, f="")
    for nm, t, hid in B.names:
        if "#REF!" in t and not nm.startswith("_xlnm"):
            add("err", None, (0, 0, 0, 0), f"이름 정의 '{nm}'의 참조가 끊겼습니다{' (숨긴 이름)' if hid else ''}", n=1, f="=" + t, tone="info")
    if B.manual:
        add("set", None, (0, 0, 0, 0), "계산 방식이 '수동'으로 저장돼 있습니다 — 저장된 값이 지금 수식의 결과가 아닐 수 있습니다", n=1, f="")
    if noval:
        add("set", None, (0, 0, 0, 0), f"저장된 값이 없는 수식이 {noval:,}칸 있습니다 — 엑셀이 아닌 프로그램이 만든 파일이면 오류값 검사가 되지 않습니다", n=noval, f="")
    if spread:
        notes.append(f"다른 오류 칸을 따라 번진 오류가 {spread:,}칸 더 있습니다 — 아래에는 처음 칸만 적었습니다.")
    order, tn = {k: i for i, (k, *_) in enumerate(RULES)}, {"bad": 0, "warn": 1, "info": 2}
    sn = {S.name: i for i, S in enumerate(B.sheets)}
    out.sort(key=lambda x: (tn[x["tone"]], order[x["k"]], sn.get(x["sheet"], -1), x["r"], x["c"]))
    for x in out:
        if x["sheet"]:
            next(t for t in table if t["name"] == x["sheet"]).setdefault("hits", {"bad": 0, "warn": 0, "info": 0})[x["tone"]] += 1
    return out, table, notes


def text(v):
    """칸 값 → 화면 글"""
    if v is None:
        return ""
    typ, x, _, isdate = v
    if x is None:
        return ""
    if typ == "b":
        return "TRUE" if x == "1" else "FALSE"
    if typ != "n":
        return str(x)
    if isdate and 1 <= x < 2958466:
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=x)).strftime("%Y-%m-%d")
    return f"{x:,.0f}" if x == int(x) and abs(x) < 1e15 else f"{x:,.6g}" if abs(x) >= 1e-4 or x == 0 else f"{x:.3g}"


_BOOKS = OrderedDict()


def run(st):
    f = st.get("file") or {}
    try:
        data = base64.b64decode(f.get("b64") or "", validate=True)
    except Exception:
        raise ValueError("파일을 읽지 못했습니다 — 다시 넣어 주세요.") from None
    name = str(f.get("name") or "엑셀")
    t0 = time.time()
    B = load(data, name)
    hits, table, notes = check(B)
    fid = f"{int(time.time() * 1000):x}"
    _BOOKS[fid] = (B, hits, table, notes)
    while len(_BOOKS) > KEEP:
        _BOOKS.popitem(last=False)
    cnt = {k: 0 for k, *_ in RULES}
    tone = {"bad": 0, "warn": 0, "info": 0}
    for h in hits:
        cnt[h["k"]] += 1
        tone[h["tone"]] += 1
    return {"id": fid, "name": name, "hits": hits[:MAXLIST], "total": len(hits), "count": cnt, "tone": tone, "sheets": table, "notes": notes, "cells": B.total, "sec": round(time.time() - t0, 1)}


def _get(fid):
    if fid not in _BOOKS:
        raise ValueError("넣은 파일이 메모리에 없습니다 — 파일을 다시 넣어 주세요.")
    return _BOOKS[fid]


def look(fid, sheet, r, c, up=3, side=3):
    """의심 가는 칸 둘레 — 값과 수식"""
    S = next((s for s in _get(fid)[0].sheets if s.name == sheet), None)
    if S is None:
        raise ValueError("그 시트가 없습니다.")
    r, c = int(r), int(c)
    cs = list(range(max(1, c - side), c + side + 1))
    rows = []
    for y in range(max(1, r - up), r + up + 1):
        rows.append({"r": y, "cells": [{"v": text(S.cells.get((y, x)))[:40], "f": "=" + show(S.cells[(y, x)][2], y, x) if (y, x) in S.cells and S.cells[(y, x)][2] is not None else ""} for x in cs]})
    return {"cols": [col(x) for x in cs], "rows": rows, "r": r, "c": col(c)}


def xlsx(fid):
    B, hits, table, notes = _get(fid)
    b = xlw.Book()
    s = b.sheet("요약", widths=[34, 12, 14, 12, 10, 12, 10])
    s.row(["엑셀 수식 점검"], ["title"])
    s.row([f"{B.name} · 값이 든 칸 {B.total:,}개 · 수식을 다시 계산하지 않고 적힌 수식과 저장된 값만 봄"])
    for n in notes:
        s.row(["· " + n])
    s.row([])
    s.row(["검사", "건수", "세기"], ["b"] * 3)
    for k, t, n, _ in RULES:
        s.row([n, sum(h["k"] == k for h in hits), {"bad": "오류", "warn": "살펴볼 것", "info": "참고"}[t]])
    s.row([])
    s.row(["시트", "수식 칸", "서로 다른 수식", "숫자 칸", "오류", "살펴볼 것", "참고"], ["b"] * 7)
    for t in table:
        h = t.get("hits") or {}
        s.row([t["name"] + ("" if t["state"] == "visible" else " (숨김)"), t["formulas"], t["kinds"], t["numbers"], h.get("bad", 0), h.get("warn", 0), h.get("info", 0)], ["", "num", "num", "num", "num", "num", "num"])
    s = b.sheet("목록", widths=[10, 20, 20, 14, 8, 46, 46, 60, 10, 30], freeze=1, filt=True)
    s.row(["세기", "검사", "시트", "칸", "칸 수", "적힌 수식·값", "이웃 수식을 옮기면", "까닭", "확인", "메모"], ["b"] * 10)
    for h in hits:
        s.row([{"bad": "오류", "warn": "살펴볼 것", "info": "참고"}[h["tone"]], NAME[h["k"]], h["sheet"], h["ref"], h["n"], h["f"], h["want"] or "", h["say"], "", ""], [{"bad": "hi", "warn": "mid", "info": "low"}[h["tone"]]])
    return b.bytes(), re.sub(r'[\\/:*?"<>|\s]+', "_", f"수식점검_{re.sub(r'[.](xlsx|xlsm)$', '', B.name, flags=re.I)}") + ".xlsx"


def criteria():
    return {"rules": [{"k": k, "tone": t, "name": n, "say": s} for k, t, n, s in RULES],
            "how": ["수식을 다시 계산하지 않습니다 — 파일에 적힌 수식과, 엑셀이 마지막으로 저장할 때의 값만 봅니다.",
                    "의심 가는 칸은 확인할 자리입니다. 일부러 다르게 만든 칸일 수 있으니 이웃과 견줘 보세요.",
                    "이어진 칸의 같은 지적은 한 줄로 묶습니다 (C5:C20).",
                    "파일은 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다 — PC는 이 PC 안의 대시보드가, 웹은 이 브라우저 안의 파이썬이 읽습니다."],
            "read": f"엑셀 .xlsx · .xlsm ({MAXBYTES // 1024 // 1024}MB까지). .xlsb·.xls와 암호가 걸린 파일은 엑셀에서 .xlsx 사본으로 저장한 뒤 넣으세요.",
            "skip": ["계산 논리가 맞는지 (할인율을 엉뚱한 칸에서 가져오는 것처럼 이웃끼리 모두 똑같이 틀린 수식)", "매크로(VBA)·파워쿼리·피벗·조건부 서식·차트", "INDIRECT·OFFSET이 가리키는 칸", "수식을 다시 계산한 값과 저장된 값의 비교"]}


def route(method, path, q, body):
    if path == "/api/xlcheck/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/xlcheck/run":
        return 200, run(st), JSON, None
    if path == "/api/xlcheck/look":
        return 200, look(str(st.get("id")), str(st.get("sheet") or ""), st.get("r"), st.get("c")), JSON, None
    if path == "/api/xlcheck/xlsx":
        data, name = xlsx(str(st.get("id")))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
