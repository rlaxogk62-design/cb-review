"""작은 xlsx 쓰개 — 칸이 수십만 개인 조서 시트를 빨리 쓴다 (openpyxl 쓰기 전용 모드보다 열 배쯤 빠름 — 그쪽은 칸 하나에 10㎲ 넘게 듦).

되는 것: 글자·숫자·날짜 값, 칸 모양 몇 가지(굵게·제목·날짜·천 단위·비율·등급 채움), 열 너비, 위 줄 틀 고정, 자동 필터. 빈 값(None·'')은 쓰지 않는다.
글자는 엑셀이 받지 않는 제어 문자를 지우고 32,767자에서 자른다. 수식·병합·그림은 없다 — 그런 시트는 openpyxl로.

    b = Book()
    s = b.sheet("요약", widths=[20, 60])
    s.row(["제목"], ["title"])
    s.row(["날짜", dt.date(2025, 12, 31)])          # 날짜는 모양을 주지 않아도 yyyy-mm-dd
    s = b.sheet("목록", widths=[8, 12], freeze=1, filt=True, cst=["b", "num"])
    data = b.bytes()
"""

import datetime as dt
import io
import math
import re
import zipfile

STYLE = {"": 0, "b": 1, "date": 2, "title": 3, "num": 4, "hi": 5, "mid": 6, "low": 7, "pct": 8, "dec": 9, "dt": 10, "bnum": 11}
_BAD = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
_E0 = dt.date(1899, 12, 30)
_COLS = []
MAXLEN = 32767


def col(j):
    """0부터 센 열 번호 → 엑셀 열 이름 (0 → A, 26 → AA)."""
    while len(_COLS) <= j:
        n = len(_COLS) + 1
        s = ""
        while n:
            n, r = divmod(n - 1, 26)
            s = chr(65 + r) + s
        _COLS.append(s)
    return _COLS[j]


def _esc(s):
    if len(s) > MAXLEN:
        s = s[:MAXLEN]
    s = _BAD.sub("", s)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _abs(ref):
    """A1:C9 → $A$1:$C$9"""
    return re.sub(r"([A-Z]+)([0-9]+)", r"$\1$\2", ref)


class Sheet:
    def __init__(self, name, widths=None, freeze=0, filt=False, cst=None):
        self.name = name[:31]
        self.widths = list(widths or [])
        self.freeze = int(freeze or 0)
        self.filt = bool(filt)
        self.cst = list(cst or [])
        self.parts = []
        self.n = 0
        self.w = 0

    def row(self, vals, st=None):
        """한 줄 쓰기. st = 칸마다 모양(목록) — 없으면 열 기본 모양. 날짜는 모양이 없으면 yyyy-mm-dd."""
        self.n += 1
        r = self.n
        st = self.cst if st is None else st
        ns = len(st)
        out = [f'<row r="{r}">']
        for j, v in enumerate(vals):
            if v is None or v == "":
                continue
            s = STYLE[st[j]] if j < ns and st[j] else 0
            ref = (_COLS[j] if j < len(_COLS) else col(j)) + str(r)
            if isinstance(v, bool):
                v = int(v)
            if isinstance(v, (int, float)):
                if isinstance(v, float) and not math.isfinite(v):
                    continue
                out.append(f'<c r="{ref}" s="{s}"><v>{v!r}</v></c>' if s else f'<c r="{ref}"><v>{v!r}</v></c>')
            elif isinstance(v, dt.datetime):
                x = (v - dt.datetime(1899, 12, 30)).total_seconds() / 86400
                out.append(f'<c r="{ref}" s="{s or 10}"><v>{x!r}</v></c>')
            elif isinstance(v, dt.date):
                out.append(f'<c r="{ref}" s="{s or 2}"><v>{(v - _E0).days}</v></c>')
            else:
                t = _esc(str(v))
                if t:
                    sa = f' s="{s}"' if s else ""
                    out.append(f'<c r="{ref}" t="inlineStr"{sa}><is><t xml:space="preserve">{t}</t></is></c>')
        out.append("</row>")
        self.parts.append("".join(out))
        if len(vals) > self.w:
            self.w = len(vals)

    def head(self, vals):
        self.row(vals, ["b"] * len(vals))

    def blank(self):
        self.n += 1

    def xml(self):
        w = max(self.w, len(self.widths), 1)
        last = col(w - 1)
        view = '<sheetView workbookViewId="0"/>'
        if self.freeze:
            f = self.freeze
            view = (f'<sheetView workbookViewId="0"><pane ySplit="{f}" topLeftCell="A{f + 1}" activePane="bottomLeft" state="frozen"/>'
                    f'<selection pane="bottomLeft" activeCell="A{f + 1}" sqref="A{f + 1}"/></sheetView>')
        cols = "".join(f'<col min="{i + 1}" max="{i + 1}" width="{x}" customWidth="1"/>' for i, x in enumerate(self.widths) if x)
        head = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:{last}{max(self.n, 1)}"/>'
                f'<sheetViews>{view}</sheetViews><sheetFormatPr defaultRowHeight="16.5"/>' + (f"<cols>{cols}</cols>" if cols else "") + "<sheetData>")
        tail = "</sheetData>" + (f'<autoFilter ref="{self.fref()}"/>' if self.filt and self.n else "") + \
            '<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' \
            '<pageSetup paperSize="9" orientation="landscape"/></worksheet>'
        return head, tail

    def fref(self):
        h = max(self.freeze, 1)
        return f"A{h}:{col(max(self.w, 1) - 1)}{max(self.n, h)}"


STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
          '<numFmts count="2"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/><numFmt numFmtId="165" formatCode="yyyy\\-mm\\-dd\\ hh:mm"/></numFmts>'
          '<fonts count="3"><font><sz val="10"/><name val="맑은 고딕"/><family val="2"/></font>'
          '<font><b/><sz val="10"/><name val="맑은 고딕"/><family val="2"/></font>'
          '<font><b/><sz val="14"/><name val="맑은 고딕"/><family val="2"/></font></fonts>'
          '<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
          '<fill><patternFill patternType="solid"><fgColor rgb="FFF6E1DF"/><bgColor indexed="64"/></patternFill></fill>'
          '<fill><patternFill patternType="solid"><fgColor rgb="FFF6ECD9"/><bgColor indexed="64"/></patternFill></fill>'
          '<fill><patternFill patternType="solid"><fgColor rgb="FFEDE9E1"/><bgColor indexed="64"/></patternFill></fill></fills>'
          '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
          '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
          '<cellXfs count="12">'
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
          '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
          '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
          '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
          '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
          '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
          '<xf numFmtId="0" fontId="1" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
          '<xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/>'
          '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
          '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
          '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
          '<xf numFmtId="3" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/>'
          '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')


class Book:
    def __init__(self):
        self.sheets = []

    def sheet(self, name, **kw):
        s = Sheet(name, **kw)
        self.sheets.append(s)
        return s

    def bytes(self):
        sh = self.sheets or [Sheet("Sheet1")]
        ns = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
              '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
              '<Default Extension="xml" ContentType="application/xml"/>'
              '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
              '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
              + "".join(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                        for i in range(len(sh))) + "</Types>")
        rels = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships {ns}>'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                "</Relationships>")
        names = "".join(f'<definedName name="_xlnm._FilterDatabase" localSheetId="{i}" hidden="1">\'{_esc(s.name)}\'!{_abs(s.fref())}</definedName>'
                        for i, s in enumerate(sh) if s.filt and s.n)
        wb = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>'
              + "".join(f'<sheet name="{_esc(s.name)}" sheetId="{i + 1}" r:id="rId{i + 1}"/>' for i, s in enumerate(sh)) + "</sheets>"
              + (f"<definedNames>{names}</definedNames>" if names else "") + "</workbook>")
        wrels = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships {ns}>'
                 + "".join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                           f'Target="worksheets/sheet{i + 1}.xml"/>' for i in range(len(sh)))
                 + f'<Relationship Id="rId{len(sh) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                 "</Relationships>")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
            z.writestr("[Content_Types].xml", ct)
            z.writestr("_rels/.rels", rels)
            z.writestr("xl/workbook.xml", wb)
            z.writestr("xl/_rels/workbook.xml.rels", wrels)
            z.writestr("xl/styles.xml", STYLES)
            for i, s in enumerate(sh):
                head, tail = s.xml()
                with z.open(f"xl/worksheets/sheet{i + 1}.xml", "w") as f:
                    f.write(head.encode("utf-8"))
                    step = 2000
                    for k in range(0, len(s.parts), step):
                        f.write("".join(s.parts[k:k + step]).encode("utf-8"))
                    f.write(tail.encode("utf-8"))
        return buf.getvalue()
