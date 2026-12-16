"""표본감사(MUS) 읽기와 연결 — 붙여넣기·.xlsx·.csv 모집단 → 제목 줄·금액 열 찾기, 받은 조서 다시 읽기, /api/mus/… 길.

- 받은 명세는 읽어서 돌려주기만 하고 저장하지 않는다. 바깥을 부르지 않는다.
- 못 읽은 곳은 줄 번호·열 이름으로만 알린다 — 오류 글에 칸 내용(거래처·금액)을 넣지 않는다.
- 금액 열 자동 찾기는 추정이라, 분명할 때만 고르고(남은 후보 하나, 또는 가점 받은 후보 하나) 애매하면 멈춰 사람이 고르게 한다.
"""
import base64
import csv
import datetime as dt
import io
import json
import math
import re

import mus

MAX_BYTES = 40 * 1024 * 1024
MAX_ROWS = 300_000
MAX_COLS = 60
HEAD_SCAN = 30
BONUS = ("금액", "매출액", "공급가액", "잔액", "amount")
EXCLUDE = ("수량", "단가", "세액", "코드", "번호", "날짜")
TOTAL_WORDS = {"합계", "소계", "총계", "누계", "계", "total", "subtotal", "grandtotal", "sum"}
BOOK_FORM = "mus-book-1"
COVER = "표지"
IDENT = (("company", "회사", "B3"), ("period_end", "보고기간말", "B4"), ("wp_no", "조서번호", "B5"))


class Bad(Exception):
    """칸 하나를 읽지 못함 — 까닭은 why. 결과 안의 글로만 쓰고 밖으로 내보내지 않는다."""

    def __init__(self, why):
        super().__init__(why)
        self.why = why


def col_letter(j):
    """0부터 센 열 번호 → 엑셀 열 글자 (0 → A)."""
    s, n = "", j + 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _fmt(v):
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    return str(v) if isinstance(v, int) else format(v, ".15g")


def cell(c):
    """한 칸 → (보이는 글자, 실제 숫자 또는 None). 화면은 "글자" 또는 ["글자", 실제 값]으로 보낸다(엑셀이 같이 싣는 값)."""
    t, n = c, None
    if isinstance(c, (list, tuple)):
        t, n = (c[0] if c else ""), (c[1] if len(c) > 1 else None)
    elif isinstance(c, bool):
        t = "TRUE" if c else "FALSE"
    elif isinstance(c, (int, float)):
        t, n = _fmt(c), c
    elif isinstance(c, dt.datetime):
        t = c.strftime("%Y-%m-%d") if (c.hour, c.minute, c.second) == (0, 0, 0) else c.strftime("%Y-%m-%d %H:%M:%S")
    elif isinstance(c, dt.date):
        t = c.isoformat()
    t = "" if t is None else re.sub(r"\s+", " ", str(t).replace("\xa0", " ")).strip()
    if n is not None:
        try:
            n = None if isinstance(n, bool) else float(n)
        except (TypeError, ValueError):
            n = None
        if n is not None and not math.isfinite(n):
            n = None
    return t, n


_DATE = re.compile(r"^(\d{4}\s*[-./년]\s*\d{1,2}\s*[-./월]\s*\d{1,2}\s*일?|\d{1,2}\s*[-/]\s*\d{1,2}\s*[-/]\s*\d{2,4}|\d{1,2}:\d{2}(:\d{2})?)(\s.*)?$")
_NUM = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$")


def amount(c):
    """금액 칸 → 숫자. 빈칸은 None. 쉼표·₩·'원'을 떼고, '-'는 0, (1,234)·△1,234·1,234-(마이너스를 뒤에 적은 ERP 출력)는 음수. 날짜·%·글자는 Bad."""
    t, n = c
    if t == "" and n is None:
        return None
    if _DATE.match(t):
        raise Bad("날짜")
    if n is not None:
        return n
    s = re.sub(r"[,\s]", "", t)
    if s in ("-", "–", "—", "－"):
        return 0.0
    if s.startswith("#"):
        raise Bad("엑셀 오류값")
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    if s[:1] in ("△", "▲", "−"):
        neg, s = True, s[1:]
    s = s.lstrip("₩\\").removesuffix("원")
    if not neg and len(s) > 1 and s[-1] in ("-", "−") and s[0] not in "+-":
        neg, s = True, s[:-1]
    if not _NUM.match(s):
        raise Bad("숫자 아님")
    v = float(s)
    return -v if neg else v


def _isnum(c):
    try:
        return amount(c) is not None
    except Bad:
        return False


def _filled(c):
    return c[0] != "" or c[1] is not None


def grid_xlsx(data, sheet=None):
    """.xlsx → (격자, 시트 이름, 시트 이름 목록). 값만 읽는다(수식 칸은 엑셀이 저장해 둔 값)."""
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        names = wb.sheetnames
        if sheet is not None and sheet not in names:
            raise Bad("고른 시트가 파일에 없습니다.")
        order = [sheet] if sheet else names
        for name in order:
            ws = wb[name]
            grid = []
            for row in ws.iter_rows(min_row=1, min_col=1, max_col=MAX_COLS, values_only=True):
                grid.append(list(row))
                if len(grid) > MAX_ROWS:
                    raise Bad(f"줄이 너무 많습니다 — {MAX_ROWS:,}줄까지 읽습니다.")
            if sheet or any(any(v not in (None, "") for v in r) for r in grid):
                return grid, name, names
        return [], names[0] if names else None, names
    finally:
        wb.close()


def grid_csv(data):
    """.csv → 격자. utf-8(BOM 포함) → 안 되면 cp949. 구분자는 쉼표·탭·쌍반점·세로줄 가운데 앞부분에서 고른다."""
    for enc in ("utf-8-sig", "cp949"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise Bad("글자 인코딩을 알 수 없습니다 — UTF-8이나 CP949(엑셀 기본)로 저장해 주세요.")
    try:
        delim = csv.Sniffer().sniff(text[:8192], delimiters=",\t;|").delimiter
    except csv.Error:
        delim = ","
    grid = []
    for row in csv.reader(io.StringIO(text), delimiter=delim):
        grid.append(row[:MAX_COLS])
        if len(grid) > MAX_ROWS:
            raise Bad(f"줄이 너무 많습니다 — {MAX_ROWS:,}줄까지 읽습니다.")
    return grid


def _header(rows):
    """제목 줄 = 칸이 글자이고, 바로 아래 줄부터 그 열이 숫자로 채워지는 열이 가장 많은 줄(앞 30줄 안, 같으면 위쪽)."""
    best, best_h = 0, None
    for h in range(min(len(rows), HEAD_SCAN)):
        cells = rows[h][1]
        below = [r for _, r in rows[h + 1:h + 31]]
        if not below:
            break
        score = 0
        for j, c in enumerate(cells):
            if c[0] == "" or _isnum(c):
                continue
            first = below[0][j] if j < len(below[0]) else ("", None)
            if not _isnum(first):
                continue
            col = [r[j] for r in below if j < len(r) and _filled(r[j])]
            if len(col) >= 0.8 * len(below) and sum(1 for x in col if _isnum(x)) >= 0.8 * len(col):
                score += 1
        if score > best:
            best, best_h = score, h
    return best_h


def _is_total(cells):
    return any(re.sub(r"\s+", "", t).lower() in TOTAL_WORDS for t, n in cells if t and n is None)


def _date8(v):
    if not float(v).is_integer() or not 19000101 <= v <= 21001231:
        return False
    s = str(int(v))
    try:
        dt.date(int(s[:4]), int(s[4:6]), int(s[6:]))
        return True
    except ValueError:
        return False


def columns(header, data):
    """열마다 금액 열 후보인지 따진다 → (열 정보 목록, 후보 열의 금액 목록 {j: [금액|None, …]})."""
    width = max([len(header)] + [len(r) for r in data])
    infos, amts = [], {}
    for j in range(width):
        name = header[j][0] if j < len(header) else ""
        vals, out, blank, bad_rows = [], [], 0, []
        for k, r in enumerate(data):
            c = r[j] if j < len(r) else ("", None)
            try:
                v = amount(c)
            except Bad:
                bad_rows.append(k)
                out.append(None)
                continue
            if v is None:
                blank += 1
                out.append(0)
            else:
                vals.append(v)
                out.append(int(v) if float(v).is_integer() else v)
        filled = len(vals) + len(bad_rows)
        cand = bool(vals) and filled >= 0.5 * len(data) and len(bad_rows) <= 0.05 * filled and any(v != 0 for v in vals)
        why = None
        low = name.lower()
        if cand:
            hit = next((w for w in EXCLUDE if w in name), None)
            if hit:
                why = f"제목에 '{hit}'"
            elif len(vals) >= 3 and all(float(v).is_integer() for v in vals) and \
                    sum(1 for a, b in zip(vals, vals[1:]) if b - a == 1) >= 0.95 * (len(vals) - 1):
                why = "1씩 늘어나는 번호"
            elif sum(1 for v in vals if _date8(v)) >= 0.9 * len(vals):
                why = "날짜(8자리)"
        info = {"j": j, "letter": col_letter(j), "name": name or f"({col_letter(j)}열)", "cand": cand, "why": why,
                "bonus": cand and not why and any(w in low for w in BONUS)}
        if cand:
            info.update(sum=sum(v for v in vals), count=len(vals), blank=blank, bad=len(bad_rows),
                        bad_rows=bad_rows[:20], first=[r[j][0] if j < len(r) else "" for r in data[:3]],
                        frac=sum(1 for v in vals if not float(v).is_integer()))
            amts[j] = out
        infos.append(info)
    return infos, amts


def pick(infos):
    """자동 선택 — 뺄 까닭이 없는 후보가 하나이거나, 가점 받은 후보가 하나일 때만. → (열 번호 | None, 까닭)"""
    rest = [c for c in infos if c["cand"] and not c["why"]]
    if len(rest) == 1:
        return rest[0]["j"], "후보가 하나"
    bonus = [c for c in rest if c["bonus"]]
    if len(bonus) == 1:
        return bonus[0]["j"], f"제목 '{bonus[0]['name']}'"
    return None, ("후보가 여럿" if rest else "후보 없음")


def population(grid):
    """칸 격자 → 모집단 (제목 줄·자료 줄·금액 열 후보). 못 하면 {"error": …}."""
    rows = []
    for k, r in enumerate(grid or []):
        cells = [cell(c) for c in (r or [])[:MAX_COLS]]
        if any(_filled(c) for c in cells):
            rows.append((k + 1, cells))
    if not rows:
        return {"error": "읽을 내용이 없습니다."}
    width = max(max((j + 1 for j, c in enumerate(cells) if _filled(c)), default=0) for _, cells in rows)
    rows = [(no, cells[:width]) for no, cells in rows]
    h = _header(rows)
    if h is None:
        return {"error": "제목 줄을 찾지 못했습니다 — 열 이름이 있는 줄(제목 줄)을 같이 넣어 주세요."}
    head_no, header = rows[h]
    data, rowno, totals = [], [], []
    for no, cells in rows[h + 1:]:
        if _is_total(cells):
            totals.append(no)
            continue
        data.append(cells)
        rowno.append(no)
    if not data:
        return {"error": "제목 줄 아래에 자료 줄이 없습니다."}
    infos, amts = columns(header, data)
    j, how = pick(infos)
    notes = []
    if h:
        notes.append(f"제목 줄({head_no}행) 위의 {h}줄은 건너뛰었습니다.")
    if totals:
        notes.append(f"합계 줄로 보이는 {len(totals)}줄({', '.join(map(str, totals[:5]))}{' …' if len(totals) > 5 else ''}행)은 모집단에서 뺐습니다.")
    skipped = rows[-1][0] - head_no - len(data) - len(totals)
    if skipped > 0:
        notes.append(f"빈 줄 {skipped}개는 건너뛰었습니다.")
    width = max(len(header), max(len(r) for r in data))
    return {"kind": "pop", "header_row": head_no, "header": [infos[c]["name"] for c in range(width)],
            "rows": [[t for t, _ in r] for r in data], "rowno": rowno, "cols": infos,
            "amounts": {str(k): v for k, v in amts.items()}, "pick": j, "pick_how": how, "totals": totals, "notes": notes}


def is_book(names):
    return "기록" in names and "표본" in names and "MUS" in names


def read_book(data):
    """조서 엑셀(.xlsx) → 이어서 하기에 필요한 값. 기록 시트의 표식이 없으면 None(모집단 파일로 읽는다).
    변수·시드·표본은 기록 시트(다시 읽기용 값), 확인금액은 표본 시트, 지금 변수 칸은 MUS 시트에서 읽는다."""
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        if not is_book(wb.sheetnames):
            return None
        rec_rows = list(wb["기록"].iter_rows(min_row=1, max_col=3, values_only=True))
        if not any(r and r[0] == "형식" and r[1] == BOOK_FORM for r in rec_rows):
            return None
        chunks = [str(r[1]) for r in rec_rows if r and r[0] == "다시 읽기용 값" and r[1]]
        try:
            rec = json.loads("".join(chunks))
        except ValueError:
            return {"kind": "book", "error": "기록 시트의 '다시 읽기용 값'을 읽지 못했습니다 — 도구가 만든 그대로의 파일을 넣어 주세요."}
        ms = wb["MUS"]
        book_inp = {"account": ms["B5"].value, "pm": ms["C5"].value, "ir": ms["D5"].value, "crs": ms["E5"].value,
                    "sap": ms["F5"].value, "ofe": ms["G5"].value, "beta": ms["D13"].value, "ratio": ms["E12"].value}
        sheet = list(wb["표본"].iter_rows(min_row=1, values_only=True))
        excluded = [[cell(v)[0] for v in r] for r in wb["제외"].iter_rows(min_row=2, values_only=True)
                    if r and any(v not in (None, "") for v in r)] if "제외" in wb.sheetnames else []
        cover = {k: cell(wb[COVER][a].value)[0] for k, _, a in IDENT} if COVER in wb.sheetnames else None
    finally:
        wb.close()
    head = [cell(c)[0] for c in (sheet[0] if sheet else [])]
    try:
        c_row, c_aud = head.index("원본 행"), head.index("확인금액")
    except ValueError:
        return {"kind": "book", "error": "표본 시트에 '원본 행'·'확인금액' 열이 없습니다 — 도구가 만든 그대로의 파일을 넣어 주세요."}
    j = rec["col"]["j"]
    by_no = {s[2]: (s[0], s[1]) for s in rec["sel"]}
    audits, bad, wrong, rows = [], [], [], {}
    for r in sheet[1:]:
        if not r or all(v in (None, "") for v in r):
            continue
        no = r[c_row] if c_row < len(r) else None
        if not isinstance(no, (int, float)) or int(no) not in by_no:
            wrong.append(str(no))
            continue
        i, amt = by_no[int(no)]
        book = r[j] if j < len(r) else None
        if not isinstance(book, (int, float)) or int(book) != amt:
            wrong.append(str(int(no)))
            continue
        rows[i] = [cell(v)[0] for v in r[:len(rec["header"])]]
        a = r[c_aud] if c_aud < len(r) else None
        if a is None or a == "":
            continue
        try:
            v = amount(cell(a))
        except Bad:
            bad.append(int(no))
            continue
        if v is not None:
            audits.append({"i": i, "audit": int(v) if float(v).is_integer() else v})
    if cover is None:
        cover = rec.get("ident") if isinstance(rec.get("ident"), dict) else {}
    ident = {k: str(cover.get(k) or "").strip() for k, _, _ in IDENT}
    out = {"kind": "book", "rec": rec, "book_inp": _clean_inp(book_inp), "audits": audits, "sample_rows": rows,
           "excluded_raw": excluded, "ident": ident}
    before = {a[0]: a[1] for a in rec.get("audits") or ()}
    now = {a["i"]: a["audit"] for a in audits}
    out["audits_changed"] = sum(1 for i in set(before) | set(now) if before.get(i) != now.get(i))
    if wrong or len(rows) != len(rec["sel"]):
        out["error"] = ("표본 시트의 줄이 기록과 맞지 않습니다" + (f"(원본 행 {', '.join(wrong[:5])})" if wrong else "") +
                        " — 표본 시트의 장부금액·원본 행을 고치지 말고 확인금액·비고만 적어 주세요.")
    elif bad:
        out["error"] = f"숫자로 읽지 못한 확인금액이 있습니다 — 원본 행 {', '.join(map(str, bad[:8]))}."
    changed = [k for k in ("pm", "ir", "crs", "sap", "ofe", "beta", "ratio") if out["book_inp"].get(k) != rec["inp"].get(k)]
    out["changed"] = changed
    return out


def _clean_inp(inp):
    out = dict(inp)
    for k in ("beta", "ratio"):
        v = out.get(k)
        if isinstance(v, float):
            out[k] = next((x for x in mus.CHOICES[k] if abs(x - v) < 1e-12), v)
    if isinstance(out.get("pm"), float) and out["pm"].is_integer():
        out["pm"] = int(out["pm"])
    return out


def read(body):
    """POST /api/mus/read — {"rows": 붙여 넣은 격자} 또는 {"data_b64", "ext", "sheet"?} → 모집단·조서 정보. 실패는 {"error"}."""
    body = body or {}
    try:
        if body.get("rows") is not None:
            out = population(body["rows"])
            out["source"] = "paste"
            return out
        try:
            data = base64.b64decode(body.get("data_b64") or "", validate=True)
        except ValueError:
            return {"error": "파일을 받지 못했습니다 — 다시 넣어 주세요."}
        if not data:
            return {"error": "빈 파일입니다."}
        if len(data) > MAX_BYTES:
            return {"error": f"파일이 너무 큽니다 — {MAX_BYTES // 1048576}MB까지 읽습니다."}
        ext = str(body.get("ext") or "").lower().lstrip(".")
        if ext == "csv":
            out = population(grid_csv(data))
            out["source"] = "csv"
            return out
        if ext in ("xlsx", "xlsm"):
            if body.get("sheet") is None:
                book = read_book(data)
                if book is not None:
                    return book
            grid, name, names = grid_xlsx(data, body.get("sheet"))
            out = population(grid)
            out.update(source="xlsx", sheet=name, sheets=names)
            return out
        if ext in ("xls", "xlsb"):
            return {"error": f".{ext} 파일은 읽지 못합니다 — 엑셀에서 .xlsx로 저장하거나, 범위를 복사해 붙여 넣어 주세요."}
        return {"error": "엑셀(.xlsx)·CSV 파일이나 붙여넣기만 읽습니다."}
    except Bad as ex:
        return {"error": ex.why}
    except Exception:
        return {"error": "파일을 읽지 못했습니다 — 엑셀에서 다시 저장하거나, 범위를 복사해 붙여 넣어 주세요."}


def _safe(o):
    """JSON에 못 싣는 값(무한대·NaN)을 비운다."""
    if isinstance(o, float):
        return o if math.isfinite(o) else None
    if isinstance(o, dict):
        return {k: _safe(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [_safe(v) for v in o]
    return o


def _inp(body):
    inp = dict(body.get("inp") or {})
    for k in ("beta", "ratio"):
        if isinstance(inp.get(k), (int, float)) and not isinstance(inp.get(k), bool):
            inp[k] = next((x for x in mus.CHOICES[k] if abs(x - inp[k]) < 1e-12), inp[k])
    return inp


def resume_rec(r):
    """조서 기록(다시 읽기용 값) → mus.resume이 받는 모양. 표본은 [행 번호, 금액, 원본 행] 목록으로 적혀 있다."""
    total = r.get("total") or r["count"] + int((r.get("ex") or {}).get("count") or 0)
    return {"pv": r["pv"], "count": r["count"], "total": total, "n": r["n"], "interval": r["interval"], "seed": r["seed"], "key": r.get("key"),
            "rule": r.get("rule", "fixed"),
            "sel": [{"i": s[0], "amount": s[1]} if isinstance(s, (list, tuple)) else {"i": s["i"], "amount": s["amount"]} for s in r["sel"]]}


def compute(body):
    """POST /api/mus/plan — 모집단이 있으면 plan, 조서만 있으면 resume. 결과 목록은 화면에 필요한 만큼만 줄인다."""
    body = body or {}
    rule = body.get("rule") or "fixed"
    if rule not in ("fixed", "excel"):
        return {"ok": False, "stop": {"field": "rule", "msg": "규칙은 fixed·excel 가운데 하나입니다."}}
    if body.get("resume"):
        out = mus.resume(resume_rec(body["resume"]), _inp(body), body.get("audits"), bool(body.get("completed")))
    else:
        keep = body.get("keep")
        seed = body.get("seed")
        out = mus.plan(body.get("amounts") or [], _inp(body), rule=rule, seed=seed if isinstance(seed, int) and not isinstance(seed, bool) else None,
                       keep=tuple(keep) if isinstance(keep, (list, tuple)) and len(keep) == 2 else None,
                       audits=body.get("audits"), completed=bool(body.get("completed")))
        if seed is not None and not (isinstance(seed, int) and not isinstance(seed, bool)):
            out = dict(out, ok=False, stop={"field": "seed", "msg": "시드는 정수로 넣어 주세요."})
            for k in ("seed", "sel", "eval", "uel", "accept", "status"):
                out.pop(k, None)
    pop = out.get("pop") or {}
    for k in ("bad", "frac"):
        if k in pop:
            pop[k + "_count"] = len(pop[k])
            pop[k] = pop[k][:50]
    return _safe(out)


def _quote(name):
    """파일 이름 → Content-Disposition의 filename* (UTF-8 퍼센트 부호)."""
    return "".join(ch if ch.isascii() and (ch.isalnum() or ch in "-_.") else "".join(f"%{b:02X}" for b in ch.encode("utf-8")) for ch in name)


def route(method, path, body):
    """api.route가 /api/mus/… 를 넘긴다 → (상태, 내용, 형식, 머리)."""
    js = "application/json; charset=utf-8"
    if method != "POST":
        return 404, {"error": "not found"}, js, None
    st = json.loads(body or "{}")
    if path == "/api/mus/meta":
        return 200, {"choices": mus.CHOICES, "defaults": mus.DEFAULTS, "label": mus.LABEL, "cell": mus.CELL,
                     "fixes": mus.FIXES, "version": mus.VERSION, "ident": [[k, n, f"{COVER}!{a}"] for k, n, a in IDENT]}, js, None
    if path == "/api/mus/read":
        return 200, read(st), js, None
    if path == "/api/mus/plan":
        return 200, compute(st), js, None
    if path == "/api/mus/xlsx":
        import musbook

        data, name = musbook.xlsx(st)
        return 200, data, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",             {"Content-Disposition": f"attachment; filename*=UTF-8''{_quote(name)}"}
    return 404, {"error": "not found"}, js, None
