"""PDF 글자층 읽기 — PC와 웹(⑱ 증빙 대사) 모두에서 돈다. 글자 인식 결과에 덮어쓰는 overlay()는 PC에서만 부른다.

워드·한글·파워포인트에서 만든 PDF에는 글자와 그 자리가 그대로 들어 있다(글자층). 평가보고서는 거의 다 이런 PDF라서,
글자 인식(그림을 보고 글자를 짐작)을 거치지 않고 이 글자를 그대로 꺼내면 금액을 한 글자도 틀리지 않고 읽는다.
스캔본처럼 글자층이 없거나 믿기 어려운 쪽은 손대지 않는다 — 그 쪽은 글자 인식 결과를 그대로 쓴다.

  PDF 바이트 → 객체 훑기(번호 n 0 obj · 묶인 객체) → 쪽 나무 → 쪽마다 본문 연산자를 따라가며 글자와 자리를 모은다
            → 낱말·줄로 묶는다 → overlay(): 글자 인식이 준 쪽 그림의 픽셀 자리로 바꿔 덮어쓴다 (글자 인식 결과와 맞을 때만)

지키는 것: 받은 바이트만 읽는다 — 디스크에 쓰지 않고 바깥을 부르지 않는다. 읽지 못하는 PDF(암호 · 낯선 압축)는 빈 결과를 낸다.
글자표가 없는 글꼴의 글자는 지어내지 않고 '모름'(�)으로 둔다.
"""
import base64
import re
import statistics
import zlib


class PdfError(ValueError):
    """읽을 수 없는 PDF 조각."""


class Name(str):
    """PDF 이름 (/Type)."""


class Ref(tuple):
    """다른 객체를 가리키는 값 (12 0 R)."""

    def __new__(cls, num, gen=0):
        return super().__new__(cls, (num, gen))


class _Op(bytes):
    """본문의 연산자 (Tj · Td …)."""


class _Stream:
    __slots__ = ("dict", "a", "b", "cache")

    def __init__(self, d, a, b):
        self.dict, self.a, self.b, self.cache = d, a, b, None


_WS = b"\x00\t\n\x0c\r "
_SKIP = re.compile(rb"(?:[\x00\t\n\x0c\r ]+|%[^\r\n]*)*")
_REG = re.compile(rb"[^\x00\t\n\x0c\r ()<>\[\]{}/%]+")
_NUM = re.compile(rb"[+-]?(?:\d+\.?\d*|\.\d+)(?![^\x00\t\n\x0c\r ()<>\[\]{}/%])")
_REF = re.compile(rb"(\d{1,10})[\x00\t\n\x0c\r ]+(\d{1,5})[\x00\t\n\x0c\r ]+R(?![^\x00\t\n\x0c\r ()<>\[\]{}/%])")
_ESC = {0x6E: 10, 0x72: 13, 0x74: 9, 0x62: 8, 0x66: 12}


def _name(raw):
    if b"#" in raw:
        raw = re.sub(rb"#([0-9A-Fa-f]{2})", lambda m: bytes([int(m.group(1), 16)]), raw)
    try:
        return Name(raw.decode("utf-8"))
    except UnicodeDecodeError:
        return Name(raw.decode("latin-1"))


def _lit(data, pos):
    """괄호 글자열 (data[pos] == '(') → (바이트, 끝 자리)."""
    out, depth, i, n = bytearray(), 1, pos + 1, len(data)
    while i < n:
        ch = data[i]
        if ch == 0x5C:
            i += 1
            if i >= n:
                break
            e = data[i]
            if e in _ESC:
                out.append(_ESC[e])
                i += 1
            elif 0x30 <= e <= 0x37:
                j = i
                while j < min(i + 3, n) and 0x30 <= data[j] <= 0x37:
                    j += 1
                out.append(int(data[i:j], 8) & 255)
                i = j
            elif e == 0x0D:
                i += 2 if data[i + 1:i + 2] == b"\n" else 1
            elif e == 0x0A:
                i += 1
            else:
                out.append(e)
                i += 1
        elif ch == 0x28:
            depth += 1
            out.append(ch)
            i += 1
        elif ch == 0x29:
            depth -= 1
            if depth == 0:
                return bytes(out), i + 1
            out.append(ch)
            i += 1
        else:
            out.append(ch)
            i += 1
    raise PdfError("닫히지 않은 글자열")


def _hex(data, pos):
    """16진 글자열 (data[pos] == '<') → (바이트, 끝 자리)."""
    end = data.find(b">", pos)
    if end < 0:
        raise PdfError("닫히지 않은 16진 글자열")
    h = re.sub(rb"[^0-9A-Fa-f]", b"", data[pos + 1:end])
    if len(h) % 2:
        h += b"0"
    return bytes.fromhex(h.decode("ascii")), end + 1


def _value(data, pos, refs=True, depth=0):
    """pos에서 값 하나 → (값, 끝 자리). 본문에서는 refs=False (연산자는 _Op로 돌려준다)."""
    pos = _SKIP.match(data, pos).end()
    if pos >= len(data) or depth > 60:
        raise PdfError("값이 없습니다")
    c = data[pos]
    if c == 0x2F:
        m = _REG.match(data, pos + 1)
        end = m.end() if m else pos + 1
        return _name(data[pos + 1:end]), end
    if c == 0x3C:
        if data[pos + 1:pos + 2] != b"<":
            return _hex(data, pos)
        d, pos = {}, pos + 2
        while True:
            pos = _SKIP.match(data, pos).end()
            if data[pos:pos + 2] == b">>":
                return d, pos + 2
            if pos >= len(data):
                raise PdfError("닫히지 않은 사전")
            key, pos = _value(data, pos, refs, depth + 1)
            val, pos = _value(data, pos, refs, depth + 1)
            if isinstance(key, Name):
                d[str(key)] = val
    if c == 0x28:
        return _lit(data, pos)
    if c == 0x5B:
        arr, pos = [], pos + 1
        while True:
            pos = _SKIP.match(data, pos).end()
            if data[pos:pos + 1] == b"]":
                return arr, pos + 1
            if pos >= len(data):
                raise PdfError("닫히지 않은 배열")
            val, pos = _value(data, pos, refs, depth + 1)
            arr.append(val)
    if refs:
        m = _REF.match(data, pos)
        if m:
            return Ref(int(m.group(1)), int(m.group(2))), m.end()
    m = _NUM.match(data, pos)
    if m:
        t = m.group()
        return (float(t) if b"." in t else int(t)), m.end()
    m = _REG.match(data, pos)
    if not m:
        raise PdfError("읽을 수 없는 글자")
    t = m.group()
    if t == b"true":
        return True, m.end()
    if t == b"false":
        return False, m.end()
    if t == b"null":
        return None, m.end()
    return _Op(t), m.end()


def parse(data):
    """PDF 값 하나를 읽는다 (사전·배열·이름·글자열·숫자·참조)."""
    return _value(bytes(data), 0)[0]


def _png(data, cols, colors, bpc):
    bpp, rowlen = max(1, colors * bpc // 8), (cols * colors * bpc + 7) // 8
    out, prev = bytearray(), bytearray(rowlen)
    for i in range(0, len(data), rowlen + 1):
        ft, row = data[i], bytearray(data[i + 1:i + 1 + rowlen])
        if len(row) < rowlen:
            break
        if ft == 1:
            for k in range(bpp, rowlen):
                row[k] = (row[k] + row[k - bpp]) & 255
        elif ft == 2:
            for k in range(rowlen):
                row[k] = (row[k] + prev[k]) & 255
        elif ft == 3:
            for k in range(rowlen):
                row[k] = (row[k] + (((row[k - bpp] if k >= bpp else 0) + prev[k]) >> 1)) & 255
        elif ft == 4:
            for k in range(rowlen):
                a, b, c = (row[k - bpp] if k >= bpp else 0), prev[k], (prev[k - bpp] if k >= bpp else 0)
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                row[k] = (row[k] + (a if pa <= pb and pa <= pc else b if pb <= pc else c)) & 255
        out += row
        prev = row
    return bytes(out)


def _lzw(data):
    table, out, bits, code_len, acc, prev = {}, bytearray(), 0, 9, 0, None
    nxt = 258
    for byte in data:
        acc, bits = (acc << 8) | byte, bits + 8
        while bits >= code_len:
            code = (acc >> (bits - code_len)) & ((1 << code_len) - 1)
            bits -= code_len
            if code == 256:
                table, nxt, code_len, prev = {}, 258, 9, None
                continue
            if code == 257:
                return bytes(out)
            if code < 256:
                entry = bytes([code])
            elif code in table:
                entry = table[code]
            elif prev is not None:
                entry = prev + prev[:1]
            else:
                raise PdfError("LZW")
            out += entry
            if prev is not None:
                table[nxt] = prev + entry[:1]
                nxt += 1
                if nxt + 1 >= (1 << code_len) and code_len < 12:
                    code_len += 1
            prev = entry
    return bytes(out)


def _unfilter(name, raw, parms):
    if name in ("FlateDecode", "Fl"):
        try:
            out = zlib.decompress(raw)
        except zlib.error:
            d = zlib.decompressobj()
            out = b""
            try:
                for i in range(0, len(raw), 4096):
                    out += d.decompress(raw[i:i + 4096])
            except zlib.error:
                pass
            if not out:
                raise PdfError("풀 수 없는 스트림") from None
    elif name in ("LZWDecode", "LZW"):
        out = _lzw(raw)
    elif name in ("ASCIIHexDecode", "AHx"):
        h = re.sub(rb"[^0-9A-Fa-f]", b"", raw.split(b">")[0])
        out = bytes.fromhex((h + b"0" if len(h) % 2 else h).decode("ascii"))
    elif name in ("ASCII85Decode", "A85"):
        body = re.sub(rb"\s", b"", raw)
        body = body[2:] if body.startswith(b"<~") else body
        out = base64.a85decode(body.split(b"~>")[0])
    elif name in ("RunLengthDecode", "RL"):
        out, i = bytearray(), 0
        while i < len(raw):
            n = raw[i]
            if n == 128:
                break
            if n < 128:
                out += raw[i + 1:i + 2 + n]
                i += n + 2
            else:
                out += raw[i + 1:i + 2] * (257 - n)
                i += 2
        out = bytes(out)
    else:
        raise PdfError("낯선 압축")
    if isinstance(parms, dict) and isinstance(parms.get("Predictor"), int) and parms["Predictor"] >= 10:
        out = _png(out, int(parms.get("Columns") or 1), int(parms.get("Colors") or 1), int(parms.get("BitsPerComponent") or 8))
    elif isinstance(parms, dict) and parms.get("Predictor") not in (None, 1):
        raise PdfError("낯선 예측 방식")
    return out


_OBJ = re.compile(rb"(?<![0-9A-Za-z.+-])(\d{1,10})[\x00\t\n\x0c\r ]+(\d{1,5})[\x00\t\n\x0c\r ]+obj(?![0-9A-Za-z])")


class _File:
    """번호가 붙은 객체를 파일 처음부터 끝까지 훑어 모은다 (찾아보기 표에 기대지 않는다 — 덧쓴 판은 뒤의 객체가 이긴다)."""

    def __init__(self, data):
        self.data, self.objs, self.trailer = data, {}, {}
        pos = 0
        for m in _OBJ.finditer(data):
            if m.start() < pos:
                continue
            try:
                val, end = _value(data, m.end())
            except (PdfError, RecursionError):
                continue
            e2 = _SKIP.match(data, end).end()
            if isinstance(val, dict) and data.startswith(b"stream", e2):
                s = e2 + 6
                s += 2 if data[s:s + 2] == b"\r\n" else 1 if data[s:s + 1] in (b"\n", b"\r") else 0
                stop, ln = None, val.get("Length")
                if isinstance(ln, int) and 0 <= ln <= len(data) - s:
                    t = s + ln
                    while data[t:t + 1] in (b"\r", b"\n", b" "):
                        t += 1
                    if data.startswith(b"endstream", t):
                        stop = s + ln
                if stop is None:
                    k = data.find(b"endstream", s)
                    stop = len(data) if k < 0 else k
                    stop -= 2 if data[stop - 2:stop] == b"\r\n" else 1 if data[stop - 1:stop] in (b"\n", b"\r") else 0
                val, end = _Stream(val, s, max(s, stop)), max(s, stop)
            self.objs[int(m.group(1))] = (m.start(), val)
            pos = end
        for num, (at, val) in list(self.objs.items()):
            if isinstance(val, _Stream) and val.dict.get("Type") == "ObjStm":
                try:
                    body = self.stream(val)
                    n, first = int(self.get(val.dict.get("N")) or 0), int(self.get(val.dict.get("First")) or 0)
                    head = [int(x) for x in body[:first].split()[:2 * n]]
                    for k in range(0, len(head) - 1, 2):
                        inner, off = head[k], head[k + 1]
                        if inner not in self.objs or self.objs[inner][0] < at:
                            self.objs[inner] = (at, _value(body, first + off)[0])
                except (PdfError, ValueError, TypeError, RecursionError):
                    continue
        best = -1
        for m in re.finditer(rb"trailer", data):
            try:
                d = _value(data, m.end())[0]
            except (PdfError, RecursionError):
                continue
            if isinstance(d, dict) and "Root" in d and m.start() > best:
                best, self.trailer = m.start(), d
        for at, val in self.objs.values():
            if isinstance(val, _Stream) and val.dict.get("Type") == "XRef" and "Root" in val.dict and at > best:
                best, self.trailer = at, val.dict

    def get(self, x):
        for _ in range(20):
            if not isinstance(x, Ref):
                return x
            x = self.objs.get(x[0], (0, None))[1]
        return None

    def stream(self, st):
        if st.cache is None:
            raw = self.data[st.a:st.b]
            flt, prm = self.get(st.dict.get("Filter")), self.get(st.dict.get("DecodeParms", st.dict.get("DP")))
            flts = flt if isinstance(flt, list) else [] if flt is None else [flt]
            prms = prm if isinstance(prm, list) else [prm] * len(flts)
            for k, name in enumerate(flts):
                raw = _unfilter(str(self.get(name)), raw, self.get(prms[k]) if k < len(prms) else None)
            st.cache = raw
        return st.cache


_GLYPH = {
    "space": " ", "nbspace": " ", "nonbreakingspace": " ", "zero": "0", "one": "1", "two": "2", "three": "3", "four": "4", "five": "5", "six": "6",
    "seven": "7", "eight": "8", "nine": "9", "comma": ",", "period": ".", "hyphen": "-", "minus": "−", "plus": "+", "slash": "/", "colon": ":",
    "semicolon": ";", "percent": "%", "parenleft": "(", "parenright": ")", "bracketleft": "[", "bracketright": "]", "braceleft": "{", "braceright": "}",
    "dollar": "$", "ampersand": "&", "numbersign": "#", "asterisk": "*", "equal": "=", "less": "<", "greater": ">", "question": "?", "exclam": "!",
    "at": "@", "underscore": "_", "quotedbl": '"', "quotesingle": "'", "quoteleft": "‘", "quoteright": "’", "quotedblleft": "“",
    "quotedblright": "”", "endash": "–", "emdash": "—", "bullet": "•", "periodcentered": "·", "degree": "°",
    "won": "₩", "yen": "¥", "sterling": "£", "Euro": "€", "section": "§", "copyright": "©", "registered": "®",
    "trademark": "™", "multiply": "×", "divide": "÷", "plusminus": "±", "ellipsis": "…", "fi": "fi", "fl": "fl",
    "backslash": "\\", "bar": "|", "asciitilde": "~", "asciicircum": "^", "grave": "`",
}
_HELV = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278,
         584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944,
         667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500,
         278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584]
_TIMES = [250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278,
          564, 564, 564, 444, 921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722, 556, 722, 667, 556, 611, 722, 722, 944,
          722, 722, 611, 333, 278, 333, 469, 500, 333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500, 500, 500, 333, 389,
          278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541]
_HEXES = re.compile(rb"<([0-9A-Fa-f\s]*)>")
_RANGE = re.compile(rb"<([0-9A-Fa-f\s]*)>\s*<([0-9A-Fa-f\s]*)>\s*(?:<([0-9A-Fa-f\s]*)>|\[((?:\s*<[0-9A-Fa-f\s]*>)*)\s*\])")


def _u16(h):
    h = re.sub(rb"\s", b"", h)
    if not h:
        return ""
    if len(h) <= 2:
        return chr(int(h, 16))
    if len(h) % 4:
        h = b"0" * (4 - len(h) % 4) + h
    return bytes.fromhex(h.decode("ascii")).decode("utf-16-be", "replace")


def _cmap(text):
    """ToUnicode 글자표 → {글자 번호: 글자}."""
    out = {}
    for m in re.finditer(rb"beginbfchar(.*?)endbfchar", text, re.S):
        hs = _HEXES.findall(m.group(1))
        for s, d in zip(hs[0::2], hs[1::2]):
            s = re.sub(rb"\s", b"", s)
            if s:
                out[int(s, 16)] = _u16(d)
    for m in re.finditer(rb"beginbfrange(.*?)endbfrange", text, re.S):
        for t in _RANGE.finditer(m.group(1)):
            lo, hi = re.sub(rb"\s", b"", t.group(1)), re.sub(rb"\s", b"", t.group(2))
            if not lo or not hi:
                continue
            lo, hi = int(lo, 16), int(hi, 16)
            if t.group(3) is not None:
                base = _u16(t.group(3))
                if base:
                    for k in range(min(hi - lo + 1, 65536)):
                        out[lo + k] = base[:-1] + chr(min(0x10FFFF, ord(base[-1]) + k))
            else:
                for k, d in enumerate(_HEXES.findall(t.group(4))[:hi - lo + 1]):
                    out[lo + k] = _u16(d)
    return out


def _glyph_char(name):
    name = str(name).split(".")[0]
    if name in _GLYPH:
        return _GLYPH[name]
    m = re.fullmatch(r"uni([0-9A-Fa-f]{4})+", name)
    if m:
        return "".join(chr(int(name[i:i + 4], 16)) for i in range(3, len(name), 4))
    m = re.fullmatch(r"u([0-9A-Fa-f]{4,6})", name)
    if m:
        return chr(int(m.group(1), 16))
    return name if len(name) == 1 else None


class _Font:
    def __init__(self, pdf, d):
        g = pdf.get
        self.kind, self.map, self.widths, self.default, self.codec, self.table = "simple", None, {}, None, None, None
        self.asc, self.desc = 0.88, 0.12
        fd, base = None, str(g(d.get("BaseFont")) or "")
        if g(d.get("Subtype")) == "Type0":
            self.kind, self.default = "two", 1000.0
            enc = g(d.get("Encoding"))
            kids = g(d.get("DescendantFonts"))
            cid = g(kids[0]) if isinstance(kids, list) and kids else {}
            cid = cid if isinstance(cid, dict) else {}
            if isinstance(enc, Name) and re.search(r"KSC|UHC", enc):
                self.kind, self.codec = "codec", "cp949"
            elif isinstance(enc, Name) and re.search(r"UCS2|UTF16", enc):
                self.codec = "utf-16-be"
            dw = g(cid.get("DW"))
            if isinstance(dw, (int, float)):
                self.default = float(dw)
            w, k = g(cid.get("W")), 0
            w = w if isinstance(w, list) else []
            while k < len(w):
                a = g(w[k])
                b = g(w[k + 1]) if k + 1 < len(w) else None
                if isinstance(a, (int, float)) and isinstance(b, list):
                    for j, x in enumerate(b):
                        x = g(x)
                        if isinstance(x, (int, float)):
                            self.widths[int(a) + j] = float(x)
                    k += 2
                elif isinstance(a, (int, float)) and isinstance(b, (int, float)) and k + 2 < len(w):
                    x = g(w[k + 2])
                    if isinstance(x, (int, float)) and b - a < 70000:
                        for c in range(int(a), int(b) + 1):
                            self.widths[c] = float(x)
                    k += 3
                else:
                    k += 1
            fd = g(cid.get("FontDescriptor"))
        else:
            first, ws = g(d.get("FirstChar")), g(d.get("Widths"))
            scale = 1.0
            if g(d.get("Subtype")) == "Type3":
                fm = g(d.get("FontMatrix"))
                scale = float(g(fm[0])) * 1000 if isinstance(fm, list) and fm else 1.0
            if isinstance(first, int) and isinstance(ws, list):
                for j, x in enumerate(ws):
                    x = g(x)
                    if isinstance(x, (int, float)):
                        self.widths[first + j] = float(x) * scale
            fd = g(d.get("FontDescriptor"))
            self.std = None if self.widths else "courier" if "Courier" in base else _TIMES if "Times" in base else _HELV
            enc = g(d.get("Encoding"))
            codec, diff = "cp1252", None
            if isinstance(enc, dict):
                diff = g(enc.get("Differences"))
                enc = g(enc.get("BaseEncoding"))
            if isinstance(enc, Name) and "MacRoman" in enc:
                codec = "mac_roman"
            self.table = [bytes([c]).decode(codec, "replace") for c in range(256)]
            if isinstance(diff, list):
                code = 0
                for x in diff:
                    x = g(x)
                    if isinstance(x, int):
                        code = x
                    elif isinstance(x, Name):
                        ch = _glyph_char(x)
                        if 0 <= code < 256 and ch:
                            self.table[code] = ch
                        code += 1
        if isinstance(fd, dict):
            a, de, mw = g(fd.get("Ascent")), g(fd.get("Descent")), g(fd.get("MissingWidth"))
            if isinstance(a, (int, float)) and a > 0:
                self.asc = min(1.0, max(0.6, a / 1000))
            if isinstance(de, (int, float)) and de != 0:
                self.desc = min(0.35, max(0.08, abs(de) / 1000))
            if isinstance(mw, (int, float)) and mw > 0 and self.kind == "simple":
                self.default = float(mw)
        tu = g(d.get("ToUnicode"))
        if isinstance(tu, _Stream):
            try:
                self.map = _cmap(pdf.stream(tu))
            except PdfError:
                self.map = None

    def glyphs(self, s):
        """글자열 → [(글자, 너비(글자 크기의 1/1000), 빈칸 한 바이트인가)]."""
        out = []
        if self.kind == "codec":
            i, n = 0, len(s)
            while i < n:
                k = 1 if s[i] < 0x80 or i + 1 >= n else 2
                out.append((s[i:i + k].decode(self.codec, "replace"), 500.0 if k == 1 else 1000.0, False))
                i += k
        elif self.kind == "two":
            mp, ws, dw = self.map, self.widths, self.default
            for i in range(0, len(s) - 1, 2):
                code = (s[i] << 8) | s[i + 1]
                if mp is not None:
                    ch = mp.get(code, "�")
                elif self.codec:
                    ch = s[i:i + 2].decode(self.codec, "replace")
                else:
                    ch = "�"
                out.append((ch, ws.get(code, dw), False))
        else:
            mp, ws, tb = self.map, self.widths, self.table
            for code in s:
                ch = mp.get(code) if mp else None
                if ch is None:
                    ch = tb[code]
                w = ws.get(code)
                if w is None:
                    if self.default is not None:
                        w = self.default
                    elif self.std == "courier":
                        w = 600.0
                    elif self.std and 32 <= code <= 126:
                        w = float(self.std[code - 32])
                    else:
                        w = 556.0
                out.append((ch, w, code == 32))
        return out


_TOK = re.compile(rb"(?:[\x00\t\n\x0c\r ]+|%[^\r\n]*)*(?:(/[^\x00\t\n\x0c\r ()<>\[\]{}/%]*)|([+-]?(?:\d+\.?\d*|\.\d+))(?![^\x00\t\n\x0c\r ()<>\[\]{}/%])"
                  rb"|(\()|(<<)|(<)|(\[)|(\])|(>>)|([^\x00\t\n\x0c\r ()<>\[\]{}/%]+)|(.))", re.S)
_ID = re.compile(rb"[\x00\t\n\x0c\r ]ID[\x00\t\n\x0c\r ]")
_EI = re.compile(rb"[\x00\t\n\x0c\r ]EI(?=[\x00\t\n\x0c\r ]|$)")
_IDENT = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _mul(m, n):
    return (m[0] * n[0] + m[1] * n[2], m[0] * n[1] + m[1] * n[3], m[2] * n[0] + m[3] * n[2], m[2] * n[1] + m[3] * n[3],
            m[4] * n[0] + m[5] * n[2] + n[4], m[4] * n[1] + m[5] * n[3] + n[5])


def _six(ops):
    if len(ops) < 6 or not all(isinstance(x, (int, float)) for x in ops[-6:]):
        return None
    return tuple(float(x) for x in ops[-6:])


class _Page:
    def __init__(self, pdf, width, height):
        self.pdf, self.w, self.h, self.glyphs, self.fonts, self.active, self.budget = pdf, width, height, [], {}, set(), 400_000

    def font(self, res, name):
        fonts = self.pdf.get(res.get("Font")) if isinstance(res, dict) else None
        ref = fonts.get(str(name)) if isinstance(fonts, dict) else None
        key = ref if isinstance(ref, Ref) else id(ref)
        if key not in self.fonts:
            d = self.pdf.get(ref)
            try:
                self.fonts[key] = _Font(self.pdf, d) if isinstance(d, dict) else None
            except (PdfError, TypeError, ValueError, IndexError):
                self.fonts[key] = None
        return self.fonts[key]

    def run(self, data, res, ctm, depth=0):
        """본문 연산자를 차례로 따라간다. 글자를 찍는 연산자(Tj · TJ · ' · \")마다 글자의 자리를 self.glyphs에 모은다."""
        get = self.pdf.get
        ops, stack = [], []
        font, size, tc, tw, th, lead, rise, tr = None, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0
        tm = tlm = _IDENT
        W, H, out = self.w, self.h, self.glyphs
        pos, n = 0, len(data)

        def show(s):
            nonlocal tm
            if font is None or not isinstance(s, (bytes, bytearray)):
                return
            a, b, c, d, e, f = tm
            for ch, w0, sp in font.glyphs(s):
                wx = w0 / 1000.0 * size * th
                m = _mul((a, b, c, d, e, f), ctm)
                if tr != 3 and ch and m[0] > 0 and m[3] < 0 and abs(m[1]) <= 0.1 * m[0] and abs(m[2]) <= 0.1 * -m[3]:
                    hh = size * -m[3]
                    x0, base = rise * m[2] + m[4], rise * m[3] + m[5]
                    x1 = x0 + wx * m[0]
                    if hh > 0.5 and x1 >= 0 and x0 <= W and 0 <= base <= H + hh:
                        out.append((ch, x0, x1, base, hh, font.asc, font.desc))
                adv = (w0 / 1000.0 * size + tc + (tw if sp else 0.0)) * th
                e, f = adv * a + e, adv * b + f
            tm = (a, b, c, d, e, f)

        while pos < n and self.budget > 0:
            m = _TOK.match(data, pos)
            if not m:
                break
            self.budget -= 1
            k = m.lastindex
            if k == 2:
                ops.append(float(m.group(2)))
                pos = m.end()
            elif k == 1:
                ops.append(_name(m.group(1)[1:]))
                pos = m.end()
            elif k == 3:
                s, pos = _lit(data, m.start(3))
                ops.append(s)
            elif k == 5:
                s, pos = _hex(data, m.start(5))
                ops.append(s)
            elif k in (4, 6):
                v, pos = _value(data, m.start(k), refs=False)
                ops.append(v)
            elif k == 9:
                op, pos = m.group(9), m.end()
                if op == b"Tj":
                    if ops:
                        show(ops[-1])
                elif op == b"TJ":
                    for item in (ops[-1] if ops and isinstance(ops[-1], list) else ()):
                        if isinstance(item, (int, float)):
                            sh = -item / 1000.0 * size * th
                            tm = (tm[0], tm[1], tm[2], tm[3], sh * tm[0] + tm[4], sh * tm[1] + tm[5])
                        else:
                            show(item)
                elif op in (b"Td", b"TD", b"T*", b"'", b'"'):
                    if op in (b"Td", b"TD"):
                        if len(ops) >= 2 and isinstance(ops[-1], float) and isinstance(ops[-2], float):
                            tx, ty = ops[-2], ops[-1]
                            if op == b"TD":
                                lead = -ty
                        else:
                            tx = ty = 0.0
                    else:
                        if op == b'"' and len(ops) >= 3 and isinstance(ops[-3], float) and isinstance(ops[-2], float):
                            tw, tc = ops[-3], ops[-2]
                        tx, ty = 0.0, -lead
                    tlm = (tlm[0], tlm[1], tlm[2], tlm[3], tx * tlm[0] + ty * tlm[2] + tlm[4], tx * tlm[1] + ty * tlm[3] + tlm[5])
                    tm = tlm
                    if op in (b"'", b'"') and ops:
                        show(ops[-1])
                elif op == b"Tm":
                    six = _six(ops)
                    if six:
                        tm = tlm = six
                elif op == b"Tf":
                    if len(ops) >= 2 and isinstance(ops[-1], float):
                        font, size = self.font(res, ops[-2]), ops[-1]
                elif op == b"BT":
                    tm = tlm = _IDENT
                elif op in (b"Tc", b"Tw", b"Tz", b"TL", b"Ts", b"Tr"):
                    if ops and isinstance(ops[-1], float):
                        v = ops[-1]
                        if op == b"Tc":
                            tc = v
                        elif op == b"Tw":
                            tw = v
                        elif op == b"Tz":
                            th = v / 100.0
                        elif op == b"TL":
                            lead = v
                        elif op == b"Ts":
                            rise = v
                        else:
                            tr = int(v)
                elif op == b"cm":
                    six = _six(ops)
                    if six:
                        ctm = _mul(six, ctm)
                elif op == b"q":
                    stack.append((ctm, font, size, tc, tw, th, lead, rise, tr))
                elif op == b"Q":
                    if stack:
                        ctm, font, size, tc, tw, th, lead, rise, tr = stack.pop()
                elif op == b"Do":
                    xo = get(res.get("XObject")) if isinstance(res, dict) else None
                    ref = xo.get(str(ops[-1])) if isinstance(xo, dict) and ops else None
                    form = get(ref)
                    key = ref if isinstance(ref, Ref) else id(form)
                    if isinstance(form, _Stream) and form.dict.get("Subtype") == "Form" and key not in self.active and depth < 8:
                        self.active.add(key)
                        try:
                            mx = get(form.dict.get("Matrix"))
                            mx = _six([float(get(x)) for x in mx]) if isinstance(mx, list) and len(mx) == 6 else None
                            sub = get(form.dict.get("Resources"))
                            self.run(self.pdf.stream(form), sub if isinstance(sub, dict) else res, _mul(mx, ctm) if mx else ctm, depth + 1)
                        except (PdfError, TypeError, ValueError, RecursionError):
                            pass
                        self.active.discard(key)
                elif op == b"BI":
                    a = _ID.search(data, pos - 1)
                    b = _EI.search(data, a.end() - 1) if a else None
                    pos = b.end() if b else n
                ops = []
            else:
                pos = m.end()
            if len(ops) > 400:
                del ops[:-12]


def _layout(glyphs):
    """찍힌 순서의 글자들 → 줄(붙어 있는 글의 한 토막 — 표의 한 칸)마다 낱말 [글, x, y, 너비, 높이] (쪽 왼쪽 위 기준, 포인트)."""
    lines, cur, word, prev, pending, seen = [], None, None, None, False, {}
    for ch, x0, x1, base, hh, asc, desc in glyphs:
        blank = not ch.strip()
        if not blank:
            q = max(0.3, 0.1 * hh)
            kx, ky = int(x0 // q), int(base // q)
            if any(abs(x0 - px) <= q and abs(base - py) <= q
                   for i in (-1, 0, 1) for j in (-1, 0, 1) for px, py in seen.get((ch, kx + i, ky + j), ())):
                continue
            seen.setdefault((ch, kx, ky), []).append((x0, base))
        same = (prev is not None and abs(base - prev[2]) <= 0.3 * max(hh, prev[3]) and 0.6 <= hh / prev[3] <= 1.67
                and -0.5 * hh <= x0 - prev[1] <= 1.5 * hh)
        if blank:
            if same:
                pending, prev = True, (prev[0], max(prev[1], x1), prev[2], prev[3])
            continue
        top, bot = base - asc * hh, base + desc * hh
        if not same:
            cur, word = [], None
            lines.append(cur)
        if word is None or pending or (same and x0 - prev[1] > 0.25 * hh):
            word = [ch, x0, top, x1, bot]
            cur.append(word)
        else:
            word[0] += ch
            word[2], word[3], word[4] = min(word[2], top), max(word[3], x1), max(word[4], bot)
        pending, prev = False, (x0, x1, base, hh)
    return [[[w[0], w[1], w[2], max(0.1, w[3] - w[1]), w[4] - w[2]] for w in ln] for ln in lines if ln]


def _box(pdf, v):
    v = pdf.get(v)
    if isinstance(v, list) and len(v) == 4:
        try:
            x0, y0, x1, y1 = (float(pdf.get(x)) for x in v)
        except (TypeError, ValueError):
            return None
        if abs(x1 - x0) > 1 and abs(y1 - y0) > 1:
            return min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1)
    return None


def read(data):
    """PDF 바이트 → 쪽 목록 [{n, w, h, rotate, chars, bad, lines: [[[낱말, x, y, 너비, 높이], …], …]}]. bad = 글꼴에 글자표가 없어 풀지 못한 글자(�) 수.
    자리는 화면에 보이는 쪽(돌리고 자른 뒤)의 왼쪽 위에서 잰 포인트다. 읽을 수 없으면(PDF가 아님 · 암호 · 쪽 없음) 빈 목록."""
    data = bytes(data or b"")
    if b"%PDF" not in data[:1024]:
        return []
    try:
        pdf = _File(data)
    except (PdfError, RecursionError, MemoryError):
        return []
    if "Encrypt" in pdf.trailer:
        return []
    root = pdf.get(pdf.trailer.get("Root"))
    found, seen = [], set()

    def walk(node_ref, inherit, depth):
        node = pdf.get(node_ref)
        key = node_ref if isinstance(node_ref, Ref) else id(node)
        if not isinstance(node, dict) or key in seen or depth > 40 or len(found) >= 3000:
            return
        seen.add(key)
        attrs = dict(inherit)
        for k in ("Resources", "MediaBox", "CropBox", "Rotate"):
            if k in node:
                attrs[k] = node[k]
        kids = pdf.get(node.get("Kids"))
        if isinstance(kids, list):
            for kid in kids:
                walk(kid, attrs, depth + 1)
        elif node.get("Type") == "Page" or "Contents" in node:
            found.append((node, attrs))

    walk(root.get("Pages") if isinstance(root, dict) else None, {}, 0)
    out = []
    for n, (node, attrs) in enumerate(found, 1):
        media = _box(pdf, attrs.get("MediaBox")) or (0.0, 0.0, 612.0, 792.0)
        crop = _box(pdf, attrs.get("CropBox"))
        if crop:
            crop = (max(crop[0], media[0]), max(crop[1], media[1]), min(crop[2], media[2]), min(crop[3], media[3]))
        x0, y0, x1, y1 = crop if crop and crop[2] - crop[0] > 1 and crop[3] - crop[1] > 1 else media
        rot = pdf.get(attrs.get("Rotate"))
        rot = int(rot) % 360 if isinstance(rot, (int, float)) else 0
        u = pdf.get(node.get("UserUnit"))
        u = float(u) if isinstance(u, (int, float)) and u > 0 else 1.0
        if rot == 90:
            disp, w, h = (0.0, u, u, 0.0, -y0 * u, -x0 * u), (y1 - y0) * u, (x1 - x0) * u
        elif rot == 180:
            disp, w, h = (-u, 0.0, 0.0, u, x1 * u, -y0 * u), (x1 - x0) * u, (y1 - y0) * u
        elif rot == 270:
            disp, w, h = (0.0, -u, -u, 0.0, y1 * u, x1 * u), (y1 - y0) * u, (x1 - x0) * u
        else:
            disp, w, h = (u, 0.0, 0.0, -u, -x0 * u, y1 * u), (x1 - x0) * u, (y1 - y0) * u
        page = _Page(pdf, w, h)
        try:
            cont = pdf.get(node.get("Contents"))
            parts = cont if isinstance(cont, list) else [cont]
            body = b"\n".join(pdf.stream(s) for s in (pdf.get(p) for p in parts) if isinstance(s, _Stream))
            res = pdf.get(attrs.get("Resources"))
            page.run(body, res if isinstance(res, dict) else {}, disp)
        except (PdfError, TypeError, ValueError, IndexError, RecursionError, zlib.error):
            pass
        lines = _layout(page.glyphs)
        out.append({"n": n, "w": w, "h": h, "rotate": rot, "chars": sum(len(x[0]) for ln in lines for x in ln),
                    "bad": sum(x[0].count("\ufffd") for ln in lines for x in ln), "lines": lines})
    return out


def _plain(ch):
    o = ord(ch)
    return (0x20 <= o < 0x7F or 0xAC00 <= o <= 0xD7A3 or 0x3130 <= o <= 0x318F or 0x4E00 <= o <= 0x9FFF or 0xA0 <= o <= 0x17F
            or 0x2000 <= o <= 0x2BFF or 0x3000 <= o <= 0x303F or 0x3200 <= o <= 0x33FF or 0xFF00 <= o <= 0xFFEF) and o != 0xFFFD


def _pairs(xs, ys, tol):
    """ys ≈ a·xs + b 로 맞춘다 → (a, b, 맞는 짝의 비율). 동떨어진 짝은 한 번 덜어 내고 다시 맞춘다."""
    def fit(px, py):
        n = len(px)
        mx, my = sum(px) / n, sum(py) / n
        var = sum((x - mx) ** 2 for x in px)
        a = sum((x - mx) * (y - my) for x, y in zip(px, py)) / var if var > 1e-6 else 1.0
        return a, my - a * mx

    a, b = 1.0, statistics.median(y - x for x, y in zip(xs, ys))
    for _ in range(2):
        keep = [(x, y) for x, y in zip(xs, ys) if abs(a * x + b - y) <= tol]
        if len(keep) < 3:
            break
        a, b = fit([x for x, _ in keep], [y for _, y in keep])
    good = sum(1 for x, y in zip(xs, ys) if abs(a * x + b - y) <= tol)
    return a, b, good / len(xs)


def _fit(layer, page):
    """글자층의 한 쪽을 그 쪽 그림의 픽셀 자리로 바꾼다. 글자 인식 결과와 맞지 않으면(글자가 다르게 풀렸거나 자리가 어긋나면) None."""
    W, H = float(page["w"]), float(page["h"])
    tw = [w for ln in layer["lines"] for w in ln]
    text = "".join(w[0] for w in tw)
    if len(text) < 4 or not layer["w"] or not layer["h"]:
        return None
    bad = sum(1 for ch in text if not _plain(ch)) / len(text)
    if bad > 0.08:
        return None
    kx, ky = W / layer["w"], H / layer["h"]
    ow = [w for ln in page.get("lines") or [] for w in ln if len(w) >= 5 and str(w[0]).strip()]
    ax, bx, ay, by = 1.0, 0.0, 1.0, 0.0
    if len(ow) < 3:
        if len(text) < 20 or bad > 0.02:
            return None
    else:
        seen = "".join(str(w[0]) for w in ow)
        g1 = {text[i:i + 2] for i in range(len(text) - 1)}
        g2 = {seen[i:i + 2] for i in range(len(seen) - 1)}
        share = len(g1 & g2) / max(1, min(len(g1), len(g2)))
        if share < 0.3:
            return None
        ct, co = {}, {}
        for w in tw:
            ct.setdefault(w[0], []).append(w)
        for w in ow:
            co.setdefault(str(w[0]), []).append(w)
        both = [(ct[t][0], co[t][0]) for t in ct if len(t) >= 2 and len(ct[t]) == 1 and len(co.get(t, ())) == 1]
        if len(both) >= 4:
            xs, xo = [(a[1] + a[3] / 2) * kx for a, _ in both], [b[1] + b[3] / 2 for _, b in both]
            ys, yo = [(a[2] + a[4] / 2) * ky for a, _ in both], [b[2] + b[4] / 2 for _, b in both]
            ax, bx, okx = _pairs(xs, xo, 0.012 * W)
            ay, by, oky = _pairs(ys, yo, 0.012 * H)
            if okx < 0.85 or oky < 0.85 or not 0.5 <= ax <= 2.0 or not 0.5 <= ay <= 2.0:
                return None
        elif share < 0.5:
            return None
    out = []
    for ln in layer["lines"]:
        row = []
        for t, x, y, w, h in ln:
            px, py = ax * x * kx + bx, ay * y * ky + by
            pw, ph = max(2.0, ax * w * kx), max(2.0, ay * h * ky)
            if px + pw < 0 or py + ph < 0 or px > W or py > H:
                continue
            row.append([t, int(round(px)), int(round(py)), int(round(pw)), int(round(ph))])
        if row:
            out.append(row)
    return out or None


def overlay(pages, data):
    """글자 인식이 낸 쪽 목록(pages)에서, PDF에 글자가 들어 있는 쪽의 낱말을 그 글자로 바꾼다 → 바꾼 쪽 수.
    바꾼 쪽에는 src = 'text'를 적는다. 쪽 그림과 크기는 그대로 둔다. 글자층이 없거나 믿을 수 없는 쪽은 손대지 않는다."""
    try:
        layer = {p["n"]: p for p in read(data)}
    except Exception:
        return 0
    done = 0
    for page in pages or []:
        got = layer.get(page.get("n"))
        if not got or page.get("failed") or not page.get("w") or not page.get("h"):
            continue
        try:
            lines = _fit(got, page)
        except Exception:
            lines = None
        if lines:
            page["lines"], page["src"], page["angle"] = lines, "text", 0.0
            done += 1
    return done
