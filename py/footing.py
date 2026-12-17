"""⑬ 감사보고서 검산 — 감사보고서 숫자를 네 가지로 맞춰 본다.

  합계검증  표 안의 합계·소계 칸 = 더하는 칸들의 합, 재무제표끼리 이어지는 숫자 (자산총계 = 부채와자본총계 …)
  전기대사  올해 보고서의 전기 숫자 = 작년 보고서의 당기 숫자 (재무제표는 행 이름, 주석은 주석 제목·행·열 이름으로 짝)
  주석대사  재무제표 '주석' 칸이 가리키는 주석의 표에 같은 금액이 있는가
  버전비교  같은 보고서의 두 판(초안·최종, 정정 전·후)을 칸마다 견준다
  (합계검증 안의 '표 안 계산식' — 변동표·장부금액·주식 수 산정표·주당이익·유효세율, 기록 종류 F)

근거 잇기: relations()가 검사마다 칸 목록과 계산 과정을 만들어 화면이 칸에서 칸으로 따라가게 한다
  (더한 칸, 작년 보고서의 짝 칸, 같은 금액의 주석 칸, 주식 수 산정표 ↔ 주당이익 표, 중단영업 주석).

읽는 것
  공시: 사업보고서에 붙은 감사보고서(…_00760.xml)·연결감사보고서(…_00761.xml). 사업보고서가 없는 회사는 감사보고서 공시 본문.
        공시 한 건에 DART를 한 번 부르고 data/cache에 둔다 (목록 1~2회 + 올해·작년 원문 = 회사당 3~5회).
        표 제목 → DART 링크: DART 공시 화면(dart.fss.or.kr)의 왼쪽 목차를 보고서마다 1~2번 읽는다 (OpenAPI가 아니라 하루 호출 한도와 상관없음, data/cache에 둠).
  PC 파일: DART XML·HTML·ZIP·DSD — 이 PC의 프로그램(웹은 브라우저 안)에서만 읽고 저장하지 않는다.
판정 기준은 criteria() 한 곳에 적어 화면 기준표와 같이 쓴다. 합계검증 규칙은 공시 감사보고서 37건으로 시험해 고친 것이다.
"""
import base64
import bisect
import datetime as dt
import difflib
import html
import io
import json
import math
import os
import re
import sys
import time
import zipfile
from collections import OrderedDict
from urllib.parse import quote

import dart

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MAX_BYTES = 40 * 1048576
KEEP = 6
SHOW = 1500

CELL = re.compile(r"<(TD|TH|TE|TU)\b([^>]*)>(.*?)</\1>", re.S | re.I)
TOK = re.compile(r"<TABLE\b.*?</TABLE>|<(?:P|TITLE)\b[^>]*>.*?</(?:P|TITLE)>", re.S | re.I)
NUMCELL = re.compile(r"^\(?[-−△▲]?\d[\d,]*(?:\.\d+)?\)?%?$")
NUMTOK = re.compile(r"(?<![\d.,])\d[\d,]*(?:\.\d+)?")
UNIT = re.compile(r"(?<![가-힣A-Za-z0-9]\()(?<![가-힣A-Za-z0-9])단\s*위\s*[:：]?\s*(백만원|천원|억원|원|천주|주|천USD|USD|천달러|달러|%|시간|명)")
UNITP = re.compile(r"(?<![가-힣A-Za-z0-9])단\s*위\s*[:：]?\s*(백만원|천원|억원|원|천주|주|천USD|USD|천달러|달러|%|시간|명)")
INUNIT = re.compile(r"^\(?\s*([\d,]+(?:\.\d+)?)\s*(백만원|천원|억원|원)\s*\)?$")
UCAP = re.compile(r"^[\(\[]?\s*단\s*위\s*[:：]?\s*[^()\[\]]{0,20}[\)\]]?$")
RESTATE = re.compile(r"재작성|오류\s*수정|오류의\s*수정|수정\s*사항|소급\s*(?:적용|재작성|수정)|(?:정정|수정|변경|조정)\s*전")
BULLET = re.compile(r"^\s*[-–—·ㆍ•∙]")
NUMRE = re.compile(r"^(\()?\s*([-−△▲]\s*)?((?:\d{1,3}(?:,\d{3})+)|\d+)(\.\d+)?\s*(\))?$")
FOOT = re.compile(r"\s*\((?:\*|주|註)\s*[\d,\s]*\)|\s*\*\d*$")
TOTAL = {"합계", "총계", "계", "총합계", "합계금액"}
DEDUCT = re.compile(r"차감|대손충당금|손실충당금|누계액|할인차금|전환권조정|신주인수권조정|교환권조정|현재가치할인|정부보조금|기대손실|기대신용손실|손상차손|진행청구액")
COUNT = re.compile(r"주식\s*수|주식의\s*수|1\s*주당|주당|수량|인원")
ROMAN = r"(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]+|[IVX]{1,4}|\d{1,2}|[가나다라마바사아자차카타파하])"
NOT_SUB = ("회계", "관계", "단계", "체계", "설계", "기계", "세계", "경계", "연계", "위계", "통계", "추계", "상계", "인계", "한계", "생계", "직계", "가계")
SECNUM = re.compile(r"^\s*(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]+|[IVXl]{1,5})\s*\.")
CUR = re.compile(r"\b(KRW|USD|EUR|JPY|CNY|RMB|GBP|AED|VND|HKD|SGD|TWD|INR|THB|IDR|MYR|PHP|CAD|AUD|CHF|RUB|MXN|BRL|SAR|QAR|KWD|TRY|PLN|HUF|CZK)\b")
UF = {"원": 1, "천원": 1000, "백만원": 1000000, "억원": 100000000}
SUBLIKE = re.compile(r"계$|계\s*\(|합|효과|순액|소계|총|잔액|차감후|차감 후|이후")
HEADRE = re.compile(r"(?:^|(?<=[^\d.][.。])|(?<=[^\d.][.。]\s))\s*(\d{1,2})\s*\.\s*([^\d\s.][^.]{0,40})")
RUNHEAD = re.compile(r"^.{0,60}?(?:주\s*석|감사보고서|재\s*무\s*제\s*표)\s*[-–—]\s*계\s*속\s*,?\s*")
SECNAME = {"BS": "재무상태표", "IS": "손익계산서", "CF": "현금흐름표", "SCE": "자본변동표"}
_BAL = r"(?:금액|잔액|장부금액|장부가액|순장부금액|평가충당금|평가손실충당금|손실충당금|대손충당금|원가)?"
BEG = re.compile(r"^(?:당기|전기)?기초" + _BAL + r"$|^(?:당기|전기)초(?:잔액|금액)?$")
END = re.compile(r"^(?:당기|전기)?기말" + _BAL + r"$|^(?:당기|전기)말(?:잔액|금액)?$")
DECR = re.compile(r"처분|감소|상각|손상|매각|폐기|제각|사용|상환|감가|환입|지급|회수|전출|대체출|차감|소멸|행사|취소|만료|매도|해지|정산|배당|감액")
VALCH = re.compile(r"평가|손익|이익|손실|환산|환율|공정가치")
COST = re.compile(r"^(?:취득원가|취득가액|총장부금액|장부금액\(총액\)|총액|원가|액면금액|채권금액|명목금액)$")
DEDC = re.compile(r"누계액|충당금|정부보조금|국고보조금|평가손실|할인차금|손상|평가충당|대손|기대신용손실|현재가치할인|감액")
NETC = re.compile(r"^(?:순)?장부금액(?:\(순액\))?$|^장부가액$|^순액$|^기말(?:순)?장부금액$")
PNAME = ("당기", "전기")


def tx(s):
    s = re.sub(r"<[^>]+>", " ", s.replace("&cr;", " "))
    return re.sub(r"\s+", " ", html.unescape(s).replace("\xa0", " ")).strip()


def val(s):
    """칸 글 → 숫자. (1,000)·△1,000·-1,000은 음수, '-'는 0, 숫자가 아니면 None"""
    s = FOOT.sub("", s or "").strip()
    if s in ("-", "－", "–", "—", "−"):
        return 0.0
    m = NUMRE.match(s)
    if not m or bool(m.group(1)) != bool(m.group(5)):
        return None
    v = float(m.group(3).replace(",", "") + (m.group(4) or ""))
    return -v if (m.group(1) or m.group(2)) else v


def nl(s):
    """행 이름을 견줄 수 있게 — 공백·번호·'(손실)' 같은 꼬리를 뗀다"""
    s = re.sub(r"\s+", "", FOOT.sub("", s or ""))
    s = re.sub(r"^\(?" + ROMAN + r"[.)]", "", s)
    s = re.sub(r"^[①-⑳]", "", s)
    s = re.sub(r"\((?:손실|수익|이익|결손금|감소|증가|비용|부|순손실|순이익|손익)\)", "", s)
    s = re.sub(r"[:：]$", "", s)
    for a in ("부채와자본", "자본과부채", "자본및부채"):
        s = s.replace(a, "부채및자본")
    return s


def build(tab):
    """표 → 칸 격자 [(글, 원래칸인가)] (병합 칸은 머리글처럼 펼치되 숫자는 원래 칸에만)."""
    thead = re.search(r"<THEAD\b.*?</THEAD>", tab, re.S | re.I)
    G, HEAD, carry = [], [], {}
    for r, m in enumerate(re.finditer(r"<TR\b.*?</TR>", tab, re.S | re.I)):
        row = {}
        for k in [k for k in carry if k[0] == r]:
            row[k[1]] = (carry.pop(k), False)
        c, ths, cells = 0, 0, list(CELL.finditer(m.group()))
        for cm in cells:
            a, t = cm.group(2), tx(cm.group(3))
            cs = re.search(r'COLSPAN\s*=\s*["\']?(\d+)', a, re.I)
            rs = re.search(r'ROWSPAN\s*=\s*["\']?(\d+)', a, re.I)
            cs, rs = min(int(cs.group(1)) if cs else 1, 60), min(int(rs.group(1)) if rs else 1, 400)
            ths += cm.group(1).upper() == "TH"
            while c in row:
                c += 1
            for k in range(cs):
                row[c + k] = (t, k == 0)
                for j in range(1, rs):
                    carry[(r + j, c + k)] = t
            c += cs
        G.append([row.get(i, ("", False)) for i in range((max(row) + 1) if row else 0)])
        HEAD.append(bool(thead and thead.start() <= m.start() < thead.end()) or (bool(cells) and ths == len(cells)))
    w = max((len(x) for x in G), default=0)
    return [x + [("", False)] * (w - len(x)) for x in G], HEAD


class Table:
    def __init__(self, raw):
        self.G, H = build(raw)
        G = self.G
        self.w = len(G[0]) if G else 0
        head = [i for i, h in enumerate(H) if h]
        if not head:
            for i, r in enumerate(G):
                if any(o and val(t) is not None for t, o in r[1:]):
                    break
                head.append(i)
        hs = set(head)
        self.data = [i for i in range(len(G)) if i not in hs]
        self.hl, self.hu = [], []
        for j in range(self.w):
            parts, raw = [], []
            for i in head:
                t = G[i][j][0]
                if t and (not raw or raw[-1] != t):
                    raw.append(t)
                if t and not UCAP.match(t) and (not parts or parts[-1] != t):
                    parts.append(t)
            self.hl.append(parts)
            self.hu.append(raw)
        self.lab = []
        for j in range(self.w):
            h = "".join(self.hl[j])
            ne = [G[i][j][0] for i in self.data if G[i][j][0] and G[i][j][1]]
            fr = (sum(val(t) is not None for t in ne) / len(ne)) if ne else 0.0
            if re.search(r"주\s*석", h) or fr < 0.5:
                self.lab.append(j)
            else:
                break
        self.vcols = [j for j in range(len(self.lab), self.w) if not re.search(r"주\s*석", "".join(self.hl[j]))]

    def v(self, i, j):
        t, o = self.G[i][j]
        return val(t) if o else None

    def label(self, i):
        out = []
        for j in self.lab:
            t = self.G[i][j][0]
            if t and not re.fullmatch(r"[\d,\s]+", t) and t not in out:
                out.append(t)
        return out

    def text(self):
        return " ".join(t for r in self.G for t, o in r if o and t)

    def notecol(self):
        """재무제표의 '주석' 열"""
        for j in self.lab:
            if re.search(r"주\s*석", "".join(self.hl[j])):
                return j
        return None

    def view(self, cut=90):
        """화면에 그릴 격자 — 병합으로 펼친 칸은 None, h = 머리글 줄"""
        return {"rows": [[(t[:cut] if o else None) for t, o in r] for r in self.G],
                "h": [i for i in range(len(self.G)) if i not in set(self.data)]}


def curs(lab):
    """행 이름에 적힌 통화 코드들"""
    return frozenset(c for x in lab for c in CUR.findall(x)) | frozenset(x.strip() for x in lab if re.fullmatch(r"[A-Z]{3}", x.strip()))


NOADD = r"일\s*수|가중치|행사\s*가격|전환\s*가격|교환\s*가격|발행\s*가격|단위당|주당|내용\s*연수|기간\s*\(\s*(?:일|월|개월|년)\s*\)"


def noadd(b):
    """열 이름(맨 아래 칸)이 더하면 뜻이 없는 값인가 — 일수·가중치·주당 금액·행사가격. '30일 미만'처럼 기간 구간을 말하는 열은 금액이라 뺀다"""
    b = re.sub(r"\(\s*단\s*위[^)]*\)", "", b or "")
    return bool(re.search(NOADD, b)) and not re.search(r"\d+\s*(?:일|개월|월|년)", b)


def ratecol(h, b=None):
    """세로로 더하지 않는 열 (이자율·지분율·비율·주식 수·날짜 / 맨 아래 열 이름 b가 일수·가중치·주당 금액·행사가격·내용연수)"""
    if re.search(r"%|지분율|비율|만기|일자|단가|주가|주식\s*수|주식의\s*수|수량|\(단위\s*:\s*주\)|이자율\s*\(|연이자율|이자율$", h) or noadd(h if b is None else b):
        return not re.search(r"상각|비용|수익", h)
    return False


def totword(x):
    """정리한 이름이 합계·소계·총계 줄(열)인가"""
    return x in TOTAL or x.endswith(("합계", "소계", "총계")) or ctrlname(x)


def ctrlname(n):
    return not n.startswith("비지배") and (n.startswith("지배") or "지배기업" in n or "소유주" in n)


def subword(x, orig):
    """'매출채권 계'·'순액'처럼 묶음 소계로 쓰는 이름 (회계·관계처럼 '계'로 끝나는 낱말은 뺀다)"""
    if x in ("순액", "순장부금액") or re.search(r"\(\s*순\s*액\s*\)\s*$|순액$", orig.strip()):
        return True
    if re.search(r"\s계$", orig.strip()):
        return True
    return len(x) >= 3 and x.endswith("계") and not x.endswith(NOT_SUB)


def neg(name):
    """매출원가 계산에서 빼는 줄 (기말재고·타계정으로 대체)"""
    return bool(re.search(r"기말.{0,6}재고|타계정(?:으로|\s*대체)", name)) and not re.search(r"타계정에서|대체입", name)


def collapse(items, loose=False, signed=False):
    """items [(값, 이름, 행)] — 위 행이 바로 아래 몇 행의 합이면(부모 행) 아래 행을, 아래 행이 바로 위 몇 행의 합이면(중간 소계) 위 행을 걷어낸다 → [(값, 행)].
    loose면 '이연법인세부채'처럼 이름에 '계'가 없는 중간 소계도 셈이 맞으면 소계로 본다."""
    names = [" ".join(lb) for _, lb, _ in items]
    vs = [(-abs(v) if (signed and neg(nm)) else v) for (v, _, _), nm in zip(items, names)]
    ids = [i for _, _, i in items]
    out, k, changed = [], 0, False
    while k < len(vs):
        hit = 0
        for m in range(2, 31):
            ch = vs[k + 1:k + 1 + m]
            if len(ch) == m and any(ch) and abs(sum(ch) - vs[k]) < 0.5:
                hit = m
                break
        out.append((vs[k], ids[k]))
        if hit:
            k += hit + 1
            changed = True
            continue
        lo = 1 if (not loose and SUBLIKE.search(names[k])) else 2
        for m in range(lo, min(31, len(out)) if (loose or SUBLIKE.search(names[k]) or not names[k].strip()) else 0):
            pre = out[-1 - m:-1]
            if any(v for v, _ in pre) and abs(sum(v for v, _ in pre) - out[-1][0]) < 0.5:
                out[-1 - m:] = [out[-1]]
                changed = True
                break
        k += 1
    return out if changed else None


def balance(lb):
    """기초·기말 잔액 행인가 (변동표에서 소계에 들지 않는 행)"""
    for x in lb:
        x = nl(x)
        if x in ("기초", "기말", "당기초", "전기초", "당기말", "전기말") or x.endswith("잔액") or re.match(r"^\(?\d{4}[.년]", x):
            return True
    return False


def tol(n):
    """더한 값이 n개면 표시 단위로 (n+1)//2까지 — 값 n개와 합계가 저마다 반 단위까지 반올림될 수 있어서"""
    return (n + 1) // 2


def H(v, n, cells=(), why="", terms=None):
    """합이 맞을 수 있는 묶음 하나 — (합, 더한 값 수, 설명, 더한 칸들 [(표, 행, 열)], 칸마다 쓴 값).
    terms가 없으면 칸에 적힌 값을 그대로 더한 것. 칸에 없는 값(정부보조금 같은)은 끝에 (값, 이름)으로 붙인다."""
    return (v, n, why, tuple(cells), tuple(terms) if terms is not None else None)


def pv(r, g):
    return r[2][g][0] if g < len(r[2]) else None


def pc(r, g):
    return r[2][g][3] if g < len(r[2]) else None


PER_WORD = re.compile(r"(?<![가-힣])(전전|당|전)\s*(?:사업\s*)?(?:기|연도|년도)(?:\s*(말|초|중))?(?=$|[^가-힣]|잔액|금액|현재|누적|까지|와|과|및|의|에|는|은|를|을|도|부터|분)")
PER_NO = re.compile(r"제\s*(\d{1,3})\s*(?:\(\s*(당|전)\s*\)\s*)?기(?:\s*(말|초))?(?![가-힣])")
PER_DATE = re.compile(r"(?<!\d)(\d{4})\s*[.년\-/]\s*(\d{1,2})\s*[.월\-/]\s*(\d{1,2})\s*일?")
PER_YEAR = re.compile(r"(?<!\d)((?:19|20)\d{2})\s*(?:년도|년|사업연도)(?:\s*(말|초))?(?!\s*\d{1,2}\s*월)")
FYRE = re.compile(r"(\d{4})\s*(?:년|\.)\s*(\d{1,2})\s*(?:월|\.)\s*(\d{1,2})\s*(?:일|\.)?\s*(?:현재|까지)")
NORE = re.compile(r"제\s*(\d{1,3})\s*(?:\(\s*당\s*\)\s*)?기(?![가-힣])")
SUF = {"말": "말", "초": "초"}
FILL = {"", "잔액", "금액", "현재", "말", "초", "중", "기초", "기말", "기초잔액", "기말잔액", "누계", "누적", "까지", "부터", "부터까지", "일현재"}


def unper(s):
    """글에서 기간 표현을 뺀다"""
    for r in (PER_DATE, PER_NO, PER_WORD, PER_YEAR):
        s = r.sub(" ", s or "")
    return s


def eff(t):
    """잔액 기준 연도 — '초'는 앞 연도 끝과 같다"""
    return t[0] - 1 if t[1] == "초" else t[0]


def kn(s):
    """짝을 짓는 열쇠 글 — 기간·각주 표시·번호·공백을 뺀다"""
    s = unper(FOOT.sub("", s or ""))
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"^\(?" + ROMAN + r"[.)]", "", s)
    s = re.sub(r"^[①-⑳]", "", s)
    s = re.sub(r"\(\)|\[\]|<>", "", s)
    return s.strip(":：-–—~·,.")


def capnorm(s):
    s = kn(s)
    s = re.sub(r"(은|는|이|가)?다음과같(습니다|음)\.?$", "", s)
    return s[:40]


def word_in(s, text):
    """글 text에 s가 한 낱말로 들어 있나 — 브라우저의 글자 찾기(#:~:text=)처럼 앞뒤에 영문·숫자가 붙거나 1,234처럼 쉼표·점으로 숫자가 이어지면 다른 낱말.
    '1,000원'처럼 한글이 붙은 곳은 브라우저가 칠하지 않을 수도 있지만 칠한다고 보고 센다 (그러면 옆 칸 글을 붙여 더 좁힌다 — 틀린 칸을 칠하지 않으려고)"""
    i = text.find(s)
    while i >= 0:
        e = i + len(s)
        a, a2 = text[i - 1:i], text[max(i - 2, 0):max(i - 1, 0)]
        b, b2 = text[e:e + 1], text[e + 1:e + 2]
        left = not s[0].isalnum() or not ((a.isascii() and a.isalnum()) or (a in (",", ".") and a2.isdigit()))
        right = not s[-1].isalnum() or not ((b.isascii() and b.isalnum()) or (b in (",", ".") and b2.isdigit()))
        if left and right:
            return True
        i = text.find(s, i + 1)
    return False


class Doc:
    def __init__(self, name, xml, kind="", label=""):
        self.name, self.kind, self.label = name, kind, label or name
        self.checks, self.tables, self.paras, self.cap = [], [], [], []
        self.sec, self.note, self.nno, self.unit = "앞부분", "", 0, "?"
        self.secname, self.kth, self.dates, self.nos = {}, {}, {}, []
        self.st = {"BS": [], "IS": [], "CF": [], "SCE": []}
        self.ws, self.eps, self.rfs, self.links = [], [], [], []
        self.grants = []
        self.ntab = 0
        self.flow, self.nodes, self.atoc, self.toc, self._ni = [], {}, None, {}, None
        for m in TOK.finditer(xml):
            raw = m.group()
            if raw[:6].upper() == "<TABLE":
                self.table(raw)
            else:
                a = re.match(r"<TITLE\b[^>]*\bATOCID=[\"']?(\d+)", raw, re.I)
                if a:
                    self.atoc = a.group(1)
                    self.nodes.setdefault(self.atoc, len(self.flow))
                p = tx(raw)
                if p:
                    self.flow.append(p)
                self.para(p)
        self.period()
        self.statements()
        self.crosslinks()

    def seen(self, t):
        for y, m, d in FYRE.findall(t):
            self.dates.setdefault((int(m), int(d)), []).append(int(y))
        if self.sec not in ("주석", "외부감사 실시내용"):
            self.nos += [int(x) for x in NORE.findall(t)]

    def mark(self, t):
        n = re.sub(r"\s+", "", t)
        u = UNITP.search(t)
        if u:
            self.unit = u.group(1)
        if len(n) <= 40:
            late = self.sec == "외부감사 실시내용" or (self.sec == "주석" and self.nno > 0)
            new = None
            if "외부감사실시내용" in n:
                self.sec, self.note = "외부감사 실시내용", ""
            elif not late and re.search(r"재무상태표|대차대조표", n) and len(n) < 25:
                new = "BS"
            elif not late and re.search(r"손익계산서", n) and len(n) < 25:
                new = "IS"
            elif not late and "자본변동표" in n and len(n) < 25:
                new = "SCE"
            elif not late and "현금흐름표" in n and len(n) < 25:
                new = "CF"
            elif (n == "주석" or (n.startswith("주석") and len(n) < 12)) and "계속" not in n:
                self.sec, self.note = "주석", ""
            if new:
                if new == "BS" and self.sec != "BS" and any(self.st.values()):
                    self.st = {"BS": [], "IS": [], "CF": [], "SCE": []}
                self.sec = new
                nm = re.sub(r"\s+", " ", re.sub(r"[^가-힣 ]", "", t)).strip()
                if nm:
                    self.secname[new] = nm[:20]

    def para(self, t):
        t = RUNHEAD.sub("", t or "")
        if not t:
            return
        self.seen(t)
        self.mark(t)
        cap = t
        if self.sec in ("주석", "CF"):
            for m in HEADRE.finditer(t):
                n = int(m.group(1))
                first = m.start() == 0
                if self.sec == "CF":
                    ok = first and n == 1
                else:
                    ok = (self.nno == 0 and n <= 3 and first) or self.nno < n <= self.nno + 2
                if not ok:
                    continue
                if self.sec == "CF":
                    self.sec = "주석"
                self.nno = n
                title = re.split(r"\(\s*\d{1,2}\s*\)|(?<![\d.])\d{1,2}\)|\(이하|①|(?<![가-힣])가\.", m.group(2))[0].strip()
                self.note = f"{n}. {title[:30]}"
                self.cap = []
                cap = t[m.start():].strip()
        self.paras.append((self.sec, self.note, t))
        self.cap.append(cap)

    def caption(self):
        """표 바로 앞 문단 (단위 줄은 건너뜀) — 화면에 표 설명으로 보이고, 전기대사에서 표를 가르는 데 쓴다"""
        for t in reversed(self.cap):
            if len(t) < 40 and UNITP.search(t):
                continue
            if not re.search(r"[가-힣A-Za-z0-9]", t):
                continue
            return t[:150]
        return ""

    def table(self, raw):
        T = Table(raw)
        t = T.text()
        self.seen(t[:3000])
        small = len(T.G) <= 5 and not any(T.v(i, j) is not None and abs(T.v(i, j)) >= 1000 for i in T.data for j in T.vcols)
        if small and (any(totword(nl(h[-1])) for h in T.hl if h) or any(totword(nl(" ".join(T.label(i)))) for i in T.data)):
            small = False
        if small:
            for line in [tx(r) for r in re.findall(r"<TR\b.*?</TR>", raw, re.S | re.I)]:
                self.mark(line)
        u = UNIT.search(t[:200]) or UNIT.search(t[-200:])
        unit = u.group(1) if u else self.unit
        key = (self.sec, self.note)
        self.kth[key] = self.kth.get(key, 0) + 1
        f0 = len(self.flow)
        self.flow += [c for r in T.G for c, o in r if o and c]
        w = dict(sec=self.sec, note=self.note, t=len(self.tables), unit=unit, cap=self.caption(), k=self.kth[key], data=False,
                 atoc=self.atoc, f0=f0, f1=len(self.flow))
        self.tables.append((T, w))
        if small or not T.vcols or not T.data:
            return
        self.cap = []
        w["data"] = True
        self.ntab += 1
        for i in T.data:
            if "정부보조금" in nl(" ".join(T.label(i))):
                for j in T.vcols:
                    x = T.v(i, j)
                    if x:
                        self.grants.append(abs(x) * UF.get(unit, 0))
        if self.sec in self.st and len(T.data) >= 6:
            self.st[self.sec].append((T, w))
        self.vertical(T, w)
        self.horizontal(T, w)
        if self.sec == "주석" and not RESTATE.search(f'{w.get("note") or ""} {w.get("cap") or ""}'):
            self.formulas(T, w)

    def _numidx(self):
        """글 속 숫자 → 그 숫자가 든 글 조각 번호들 (화면 순서)"""
        if self._ni is None:
            ni = {}
            for k, s in enumerate(self.flow):
                for m in NUMTOK.finditer(s):
                    ni.setdefault(m.group().rstrip(","), []).append(k)
            self._ni = ni
        return self._ni

    def marks(self, t):
        """표 t의 칸을 DART 화면(그 표가 든 목차 한 쪽)에서 칠하는 방법 — 비어 있지 않은 원래 칸마다 한 글자, 줄 순서 (footing.js dartHref가 같은 순서로 읽는다).
        브라우저의 글자 칠하기(#:~:text=)는 그 쪽에서 처음 나오는 곳을 칠한다 → 앞에 같은 숫자가 있으면 바로 앞·뒤 칸 글을 붙여 이 칸에서만 맞게 한다.
          0 숫자만 · p 앞 칸 글을 붙임 · s 뒤 칸 글을 붙임 · b 둘 다 · x 칠하지 않음 (금액 칸이 아니거나 — 머리글·이름·주석 번호 칸 — 붙여도 앞에 같은 곳이 있음)"""
        T, w = self.tables[t]
        n0 = self.nodes.get(w.get("atoc"))
        if n0 is None or w.get("f0") is None:
            return ""
        f0, f1, fl, ni = w["f0"], w["f1"], self.flow, self._numidx()
        cells = [(i, j) for i, r in enumerate(T.G) for j, (c, o) in enumerate(r) if o and c]
        rows, cols = set(T.data), set(T.vcols)

        def ctx(s):
            return 0 < len(s) <= 90 and " " not in s
        out = []
        for k in range(f0, f1):
            s, (i, j) = fl[k], cells[k - f0]
            if len(s) > 90 or not NUMCELL.match(s) or i not in rows or j not in cols:
                out.append("x")
                continue
            lst = ni.get(NUMTOK.search(s).group().rstrip(","), [])
            before = lst[bisect.bisect_left(lst, n0):bisect.bisect_left(lst, k)]
            if not any(word_in(s, fl[q]) for q in before):
                out.append("0")
                continue
            p = fl[k - 1] if k - 1 >= f0 and ctx(fl[k - 1]) else None
            x = fl[k + 1] if k + 1 < f1 and ctx(fl[k + 1]) else None
            got = "x"
            for code, pre, suf in (("p", p, None), ("s", None, x), ("b", p, x)):
                if (code != "s" and pre is None) or (code != "p" and suf is None):
                    continue
                want = " ".join(z for z in (pre, s, suf) if z)
                if not any(want in " ".join(fl[max(q - 1, 0):q + 2]) for q in before):
                    got = code
                    break
            out.append(got)
        return "".join(out)

    def place(self, w):
        s = w["sec"]
        if s in SECNAME:
            return self.secname.get(s) or SECNAME[s]
        if s == "주석":
            return f"주석 {w['note']}" if w["note"] else "주석"
        return "감사보고서 앞부분" if s == "앞부분" else s

    def period(self):
        """사업연도 끝 — 'YYYY년 MM월 DD일 현재·까지'에 가장 많이 쓰인 월·일, 그 가운데 가장 늦은 해. 당기 기수 = 앞부분·본표의 '제 N 기' 가운데 가장 큰 수"""
        self.known = bool(self.dates)
        if self.known:
            (m, d), ys = max(self.dates.items(), key=lambda kv: (len(kv[1]), max(kv[1])))
            self.fy = (max(ys), m, d)
        else:
            self.fy = (0, 12, 31)
        self.n0 = max(self.nos) if self.nos else None

    def dtag(self, d):
        fm, fd = self.fy[1], self.fy[2]
        if (d.month, d.day) == (fm, fd):
            return (d.year, "말")
        p = d - dt.timedelta(days=1)
        if (p.month, p.day) == (fm, fd):
            return (p.year + 1, "초")
        return (d.year, "")

    def fyear(self, d):
        return d.year if (d.month, d.day) <= (self.fy[1], self.fy[2]) else d.year + 1

    def tag(self, s):
        """글 속 기간 → (사업연도, '말'|'초'|'') — 당기·전기·전전기, 제N기, 날짜, 'YYYY년'. 다른 기간이 섞이면 None"""
        if not s:
            return None
        y0 = self.fy[0]
        found = []
        for m in PER_WORD.finditer(s):
            found.append((y0 - {"당": 0, "전": 1, "전전": 2}[m.group(1)], SUF.get(m.group(2) or "", "")))
        for m in PER_NO.finditer(s):
            n = int(m.group(1))
            if self.n0:
                found.append((y0 - (self.n0 - n), SUF.get(m.group(3) or "", "")))
            elif m.group(2):
                found.append((y0 - (0 if m.group(2) == "당" else 1), SUF.get(m.group(3) or "", "")))
        if self.known:
            ds = []
            for a, b, c in PER_DATE.findall(s):
                try:
                    ds.append(dt.date(int(a), int(b), int(c)))
                except ValueError:
                    pass
            if len(set(ds)) >= 2:
                found.append((self.fyear(max(ds)), ""))
            elif ds:
                found.append(self.dtag(ds[0]))
            for m in PER_YEAR.finditer(s):
                found.append((int(m.group(1)), SUF.get(m.group(2) or "", "")))
        if not found or len({eff(t) for t in found}) > 1:
            return None
        return found[0]

    def periodonly(self, s):
        """행 이름이 기간만 말하는가 ('당기초', '전기말 잔액', '2024.12.31 현재', '<당기>')"""
        if self.tag(s) is None:
            return False
        rest = re.sub(r"^\s*(?:\(?\d{1,2}[).]|[①-⑳]|[가-하][.)])", "", unper(s))
        rest = re.sub(r"[\s()\[\]<>{}:：,.\-–—~∼·*\d]", "", rest)
        return rest in FILL

    def coltag(self, T, j):
        for part in T.hl[j]:
            t = self.tag(part)
            if t is not None:
                return t
        return None

    def period_groups(self, T):
        """본표 금액 열을 기간별로 묶는다 — 머리글의 당기·전기·제N기·날짜로 (최근 기간 먼저). 못 읽으면 맨 위 머리글이 같은 열끼리"""
        tags = [self.coltag(T, j) for j in T.vcols]
        if T.vcols and all(t is not None for t in tags) and len({eff(t) for t in tags}) >= 2:
            order = sorted({eff(t) for t in tags}, reverse=True)
            return [[j for j, t in zip(T.vcols, tags) if eff(t) == y] for y in order]
        groups = []
        for j in T.vcols:
            top = T.hl[j][0] if T.hl[j] else str(j)
            if groups and groups[-1][0] == top:
                groups[-1][1].append(j)
            else:
                groups.append((top, [j]))
        return [c for _, c in groups]

    def cv(self, c):
        """칸 (표, 행, 열) → 적힌 값"""
        return self.tables[c[0]][0].v(c[1], c[2]) if c else None

    def rec(self, kind, w, row, col, written, hyps, n, at):
        """hyps: 맞을 수 있는 합들. 하나라도 같으면 일치, 반올림 범위 안이면 단수차이, 아니면 불일치.
        고른 합의 항목별 값은 terms [(연산, 값, 칸, 이름)]으로 남겨 화면의 '계산 과정'에 쓴다."""
        best = min(hyps, key=lambda h: abs(written - h[0]))
        diff = written - best[0]
        lim = tol(best[1] if best[1] else n)
        res = "일치" if abs(diff) < 1e-6 else ("단수차이" if abs(diff) <= lim + 1e-9 else "불일치")
        tv = best[4] if len(best) > 4 else None
        terms = []
        for k, c in enumerate(best[3]):
            u = tv[k] if (tv is not None and k < len(tv) and not isinstance(tv[k], tuple)) else self.cv(c)
            if c and u is not None:
                terms.append(("+", u, c, None))
        if tv is not None:
            terms += [("+", x[0], None, x[1]) for x in tv[len(best[3]):] if isinstance(x, tuple)]
        self.checks.append(dict(kind=kind, w=w, row=row, col=col, a=written, b=best[0], diff=diff, n=best[1], tol=lim,
                                res=res, why=best[2], cells=[c for c in best[3] if c], at=at, terms=terms))

    def continued(self, T, w):
        """쪽이 넘어가며 나뉜 표인가 — 같은 주석 안 바로 앞 자료 표와 머리글이 같고, 그 표가 합계 줄로 끝나지 않음"""
        if not any(T.hl) or (w["cap"] and "계속" not in w["cap"]):
            return False
        for k in range(w["t"] - 1, max(-1, w["t"] - 4), -1):
            P, pw = self.tables[k]
            if pw["sec"] != w["sec"] or pw["note"] != w["note"]:
                return False
            if not pw["data"]:
                continue
            if P.hl != T.hl or not P.data:
                return False
            last = nl(" ".join(P.label(P.data[-1])))
            return not (last in TOTAL or last.endswith(("합계", "총계", "소계")) or subword(last, last))
        return False

    def frec(self, w, at, written, got, terms, say, ok, mid=None, why="", unit=None):
        """계산식 기록 하나 — |적힌 값 − 계산한 값|이 ok 이하면 일치, mid 이하면 단수차이, 넘으면 불일치.
        terms: [(연산 ''·'+'·'×'·'÷', 값, 칸 (표, 행, 열) 또는 None, 이름 또는 None)]
        unit: 표 단위와 다른 값일 때 (주당이익 원, 유효세율 %, 주식 수 주 — 적수처럼 단위를 말할 수 없으면 '')"""
        T = self.tables[at[0]][0]
        d = written - got
        res = "일치" if abs(d) <= ok else ("단수차이" if mid is not None and abs(d) <= mid else "불일치")
        self.checks.append(dict(kind="F", w=w, row=" / ".join(T.label(at[1])), col=" ".join(T.hl[at[2]]) or f"{at[2] + 1}열",
                                a=written, b=got, diff=d, n=len(terms), tol=(mid if mid is not None else ok), res=res,
                                why=why or say, cells=[x[2] for x in terms if x[2]], at=at, terms=terms, say=say, unit=unit))

    def formulas(self, T, w):
        """주석 표의 계산식 — 표 꼴을 읽고, 셈이 꼭 맞는 줄(열)이 하나라도 있을 때만 그 표에 쓴다 (맞는 곳이 없으면 다른 꼴의 표로 본다)"""
        done = {c["at"] for c in self.checks if c["w"] is w}
        self.f_rf(T, w)
        self.f_ca(T, w, done)
        self.f_ws(T, w, done)
        self.f_eps(T, w)
        self.f_etr(T, w)

    def chain(self, T, w, inst, say, neg):
        """inst: [(끝 칸 (행, 열), 처음 칸, [증감 칸들])] — 끝 = 처음 + Σ증감 (적힌 부호대로, 또는 neg(이름)인 증감은 빼서).
        셈이 꼭 맞는 묶음(증감이 0이 아닌)이 하나도 없으면 이 꼴이 아닌 표로 보고 아무것도 적지 않는다 → 적은 수"""
        tid, out, good = w["t"], [], False
        for end, beg, moves in inst:
            wv, bv = T.v(*end), T.v(*beg)
            if wv is None or bv is None:
                continue
            mv = [(c, T.v(*c)) for c in moves if T.v(*c) is not None]
            if not mv:
                continue

            def nm(c):
                s = " ".join(T.hl[c[1]]) if c[0] == end[0] else " ".join(T.label(c[0]))
                return nl(re.sub(r"\([^)]*\)", "", s))
            tops = [(c, v) for c, v in mv if not (c[0] != end[0] and T.label(c[0]) and BULLET.match(T.label(c[0])[0]))]
            hyps = []
            for part in ([mv, tops] if 0 < len(tops) < len(mv) else [mv]):
                b0 = [("", bv, beg)]
                hyps.append(b0 + [("+", v, c) for c, v in part])
                hyps.append(b0 + [("+", (-abs(v) if neg(nm(c)) else v), c) for c, v in part])
                hyps.append(b0 + [("+", (-v if neg(nm(c)) else v), c) for c, v in part])
                hyps.append(b0 + [("+", (-v if VALCH.search(nm(c)) else v), c) for c, v in part])
            best = min(hyps, key=lambda h: abs(wv - sum(x[1] for x in h)))
            got = sum(x[1] for x in best)
            if abs(wv - got) < 1e-6 and any(x[1] for x in best[1:]):
                good = True
            out.append((end, wv, got, best))
        if not good:
            return 0
        for end, wv, got, best in out:
            terms = [(op, v, (tid,) + c, None) for op, v, c in best]
            self.frec(w, (tid,) + end, wv, got, terms, say, 1e-6, tol(len(terms)))
        return len(out)

    def f_rf(self, T, w):
        """변동표 — 기말 = 기초 + 증감 (행이 기초…기말인 세로 꼴, 열이 기초…기말인 가로 꼴)"""
        labs = {i: nl(" ".join(T.label(i))) for i in T.data}
        cols = [j for j in T.vcols if not ratecol(" ".join(T.hu[j]), T.hl[j][-1] if T.hl[j] else "")]
        say = "변동표: 기말 = 기초 + 증감"
        rows, k = T.data, 0
        while k < len(rows):
            if not BEG.match(labs[rows[k]]):
                k += 1
                continue
            e = next((m for m in range(k + 1, len(rows)) if END.match(labs[rows[m]])), None)
            if e is None:
                break
            mids = [rows[m] for m in range(k + 1, e) if labs[rows[m]] and not totword(labs[rows[m]]) and not BEG.match(labs[rows[m]])]
            if mids and self.chain(T, w, [((rows[e], j), (rows[k], j), [(i, j) for i in mids]) for j in cols], say, DECR.search):
                self.rfs.append(dict(t=w["t"], o="v", b=rows[k], e=rows[e]))
            k = e + 1
        heads = [(j, nl(" ".join(T.hl[j]))) for j in cols]
        k = 0
        while k < len(heads):
            if not BEG.match(heads[k][1]):
                k += 1
                continue
            e = next((m for m in range(k + 1, len(heads)) if END.match(heads[m][1])), None)
            if e is None:
                break
            mids = [heads[m][0] for m in range(k + 1, e) if not totword(heads[m][1]) and not BEG.match(heads[m][1])]
            if mids and self.chain(T, w, [((i, heads[e][0]), (i, heads[k][0]), [(i, j) for j in mids]) for i in T.data], say, DECR.search):
                self.rfs.append(dict(t=w["t"], o="h", b=heads[k][0], e=heads[e][0]))
            k = e + 1

    def f_ca(self, T, w, done):
        """장부금액 = 취득원가 − 차감 항목 (상각·손상누계액, 충당금, 정부보조금) — 가로(열)·세로(행) 꼴. 이미 합계로 본 칸은 빼고"""
        say = "장부금액 = 취득원가 − 차감 항목"
        tid, vc = w["t"], T.vcols
        bot = {j: nl(T.hl[j][-1]) if T.hl[j] else "" for j in vc}
        for p, r in enumerate(vc):
            if not NETC.match(bot[r]):
                continue
            q, deds = p - 1, []
            while q >= 0 and DEDC.search(bot[vc[q]]) and not COST.match(bot[vc[q]]):
                deds.insert(0, vc[q])
                q -= 1
            if deds and q >= 0 and COST.match(bot[vc[q]]):
                self.chain(T, w, [((i, r), (i, vc[q]), [(i, d) for d in deds]) for i in T.data if (tid, i, r) not in done], say, lambda n: True)
        labs = {i: nl(re.sub(r"^\s*[-–—·ㆍ•∙]\s*", "", " ".join(T.label(i)))) for i in T.data}
        cols = [j for j in vc if not ratecol(" ".join(T.hu[j]), T.hl[j][-1] if T.hl[j] else "")]
        rows = T.data
        for p, r in enumerate(rows):
            if not NETC.match(labs[r]):
                continue
            got, aft = None, rows[p + 1:]
            if aft and COST.match(labs[aft[0]]):
                deds = []
                for x in aft[1:]:
                    if not (DEDC.search(labs[x]) and not COST.match(labs[x])):
                        break
                    deds.append(x)
                if deds:
                    got = (aft[0], deds)
            if got is None:
                q, deds = p - 1, []
                while q >= 0 and DEDC.search(labs[rows[q]]) and not COST.match(labs[rows[q]]):
                    deds.insert(0, rows[q])
                    q -= 1
                if deds and q >= 0 and COST.match(labs[rows[q]]):
                    got = (rows[q], deds)
            if got:
                self.chain(T, w, [((r, j), (got[0], j), [(x, j) for x in got[1]]) for j in cols if (tid, r, j) not in done], say, lambda n: True)

    def f_ws(self, T, w, done):
        """가중평균유통보통주식수 산정표 (K-IFRS 1033 문단 19·20) — 적수 = 주식수 × 일수, 유통보통주식수 = 주식수 × 일수 ÷ 기간일수
        (일수 대신 0~1 가중치면 주식수 × 가중치). 기간일수는 '환산일수' 열이 있으면 그 값, 없으면 표의 가장 긴 일수(기초 주식은 한 해 내내 유통)."""
        hd = {j: nl(" ".join(T.hl[j])) for j in T.vcols}

        def share(j):
            return bool(re.search(r"주식수|주식의수", hd[j])) and not re.search(r"적수|가중평균|\*|×|일수", hd[j])

        def days(j):
            return bool(re.search(r"일수|가중치|유통기간", hd[j])) and not re.search(r"환산일수|총일수|기간일수", hd[j])
        dl = [j for j in T.vcols if days(j)]
        if not dl:
            return
        ss = [j for j in T.vcols if share(j)]
        if len(ss) >= 2 and len(dl) >= 2:
            for k, js in enumerate(ss):
                hi = ss[k + 1] if k + 1 < len(ss) else 10 ** 9
                self.ws_one(T, w, done, js, [j for j in T.vcols if js <= j < hi])
        else:
            self.ws_one(T, w, done, None, T.vcols)

    def ws_one(self, T, w, done, js, cols):
        """주식 수 산정표의 한 묶음 (cols 안의 주식수·일수·적수·유통보통주식수 열)"""
        tid = w["t"]
        hd = {j: nl(" ".join(T.hl[j])) for j in cols}
        jd = next((j for j in cols if re.search(r"일수|가중치|유통기간", hd[j]) and not re.search(r"환산일수|총일수|기간일수", hd[j])), None)
        if jd is None:
            return

        def share(j):
            return bool(re.search(r"주식수|주식의수", hd[j])) and not re.search(r"적수|가중평균|\*|×|일수", hd[j])
        if js is None:
            js = next((j for j in reversed(cols) if j < jd and share(j)), None)
            if js is None:
                js = next((j for j in cols if j > jd and share(j)), None)
        if js is None:
            return
        lo = max(js, jd)
        jp = next((j for j in cols if j > lo and re.search(r"적수|\*|×", hd[j])), None)
        jq = next((j for j in cols if re.search(r"환산일수|총일수|기간일수", hd[j])), None)
        jr = next((j for j in reversed(cols) if j > lo and j not in (jp, jq) and re.search(r"유통보통주식수|유통주식수|가중평균", hd[j])), None)
        if jp is None and jr is None:
            return
        labs = {i: nl(" ".join(T.label(i))) for i in T.data}
        tots = [i for i in T.data if totword(labs[i]) or re.search(r"가중평균|보고기간말|^기말", labs[i])]
        body = [i for i in T.data if i not in tots and T.v(i, js) is not None and T.v(i, jd) is not None]
        if not body:
            return
        ds = [abs(T.v(i, jd)) for i in body]
        frac = all(0 < x <= 1 for x in ds)
        base = None if frac else (max(ds) if 28 <= max(ds) <= 366 else None)
        brow = next((i for i in T.data if i not in body and jp is not None and re.fullmatch(r"(?:유통)?일수|기간일수|총일수|환산일수", labs[i])
                     and T.v(i, jp) and 28 <= T.v(i, jp) <= 366), None)
        bcell = (tid, brow, jp) if brow is not None else None
        if bcell:
            base = T.v(brow, jp)
        K = "K-IFRS 1033 문단 19·20"
        out = []
        for i in body:
            s, d = T.v(i, js), T.v(i, jd)
            cs, cd = (tid, i, js), (tid, i, jd)
            if jp is not None and T.v(i, jp) is not None:
                out.append(((tid, i, jp), T.v(i, jp), s * d, [("", s, cs, None), ("×", d, cd, None)], "적수 = 주식수 × 일수", 0.5, 1))
                q = T.v(i, jq) if (jq is not None and T.v(i, jq)) else base
                if jr is not None and T.v(i, jr) is not None and q:
                    out.append(((tid, i, jr), T.v(i, jr), T.v(i, jp) / q,
                                [("", T.v(i, jp), (tid, i, jp), None), ("÷", q, (tid, i, jq) if (jq is not None and T.v(i, jq)) else bcell, "기간일수")],
                                "유통주식수 = 적수 ÷ 기간일수", 0.999999, 2))
            elif jr is not None and T.v(i, jr) is not None:
                if frac:
                    out.append(((tid, i, jr), T.v(i, jr), s * d, [("", s, cs, None), ("×", d, cd, None)], "유통보통주식수 = 주식수 × 가중치", 0.999999, 2))
                elif base:
                    out.append(((tid, i, jr), T.v(i, jr), s * d / base, [("", s, cs, None), ("×", d, cd, None), ("÷", base, bcell, "기간일수")],
                                "유통보통주식수 = 주식수 × 일수 ÷ 기간일수", 0.999999, 2))
        if jp is not None and base:
            for t0 in tots:
                tp = T.v(t0, jp)
                for i in T.data:
                    if i > t0 and re.search(r"가중평균", labs[i]) and tp and T.v(i, jp):
                        out.append(((tid, i, jp), T.v(i, jp), tp / base, [("", tp, (tid, t0, jp), None), ("÷", base, bcell, "기간일수")],
                                    "가중평균유통보통주식수 = 적수 합계 ÷ 기간일수", 0.999999, 2))
        if not any(abs(a - b) <= ok for _, a, b, _, _, ok, _ in out):
            return
        for at, a, b, terms, say, ok, mid in out:
            self.frec(w, at, a, b, terms, f"{say} ({K})", ok, mid, unit="" if say.startswith("적수") else "주")
        for jx in (js, jp, jr):
            done = done | {c["at"] for c in self.checks if c["w"] is w}
            if jx is None:
                continue
            prev = -1
            for t0 in tots:
                wv = T.v(t0, jx)
                part = [i for i in body if prev < i < t0 and T.v(i, jx) is not None]
                prev = t0
                if wv is None or len(part) < 1 or (tid, t0, jx) in done or (len(part) == 1 and wv == 0):
                    continue
                if jx == jp and re.search(r"가중평균", labs[t0]):
                    continue
                self.rec("V", w, " / ".join(T.label(t0)), " ".join(T.hl[jx]) or f"{jx + 1}열", wv,
                         [H(sum(T.v(i, jx) for i in part), len(part), [(tid, i, jx) for i in part])], len(part), (tid, t0, jx))
        self.ws.append(dict(t=tid, r=jr if jr is not None else jp, tots=tots, base=base))

    def f_eps(self, T, w):
        """주당이익 = 보통주 귀속 순이익 ÷ 가중평균유통보통주식수 (K-IFRS 1033 문단 10) — 행이 순이익·주식 수·주당이익인 표.
        계속·중단영업, 기본·희석을 이름으로 맞춘다. 짝이 둘 이상이고 값이 다르면 그 칸은 보지 않는다."""
        f = UF.get(w["unit"])
        if not f:
            return
        tid = w["t"]
        labs = {i: nl(" ".join(T.label(i))) for i in T.data}
        per = re.compile(r"주당(?!기)")
        E = [i for i in T.data if per.search(labs[i]) and re.search(r"이익|손익|손실", labs[i]) and not re.search(r"주식수|주식의수|계산에사용|사용된", labs[i])]
        N = [i for i in T.data if re.search(r"주식수|주식의수", labs[i]) and re.search(r"가중평균|유통", labs[i]) and not re.search(r"기초|기말", labs[i])]
        P = [i for i in T.data if re.search(r"순이익|순손익|순손실|당기이익|당기손익|당기손실", labs[i]) and not re.search(r"주당이익$|주당손익$|주당손실$|주당순이익$|주당순손실$|주식수|주식의수|조정|효과", labs[i])
             and not (per.search(labs[i]) and not re.search(r"계산|사용", labs[i]))]
        if not (E and N and P):
            return

        def qual(s):
            return "계속" if "계속" in s else ("중단" if "중단" in s else "")

        def pick(cands, e, same_q):
            c = [i for i in cands if (not same_q or qual(labs[i]) == qual(labs[e]))]
            dil = "희석" in labs[e]
            return [i for i in c if ("희석" in labs[i]) == dil] or ([i for i in c if "희석" not in labs[i] and "기본" not in labs[i]] if dil else [])
        out, good = [], False
        for e in E:
            ps, ns = pick(P, e, True), pick(N, e, False)
            for j in T.vcols:
                wv = T.v(e, j)
                vp = {T.v(i, j) for i in ps if T.v(i, j) is not None}
                vn = {T.v(i, j) for i in ns if T.v(i, j)}
                if wv is None or len(vp) != 1 or len(vn) != 1:
                    continue
                ip = next(i for i in ps if T.v(i, j) is not None)
                iN = next(i for i in ns if T.v(i, j))
                p, n = vp.pop(), vn.pop()
                raw = p * f / n
                got = math.copysign(abs(raw), wv) if wv else raw
                why = "주당이익 = 보통주 귀속 순이익 ÷ 가중평균유통보통주식수 (K-IFRS 1033 문단 10)" + (" — 부호 표시만 다름" if wv and raw and (wv > 0) != (raw > 0) else "")
                terms = [("", p, (tid, ip, j), None)] + ([("×", f, None, f"단위 {w['unit']} → 원")] if f != 1 else []) + [("÷", n, (tid, iN, j), None)]
                good = good or abs(wv - got) < 2
                out.append(((tid, e, j), wv, got, terms, why))
        if not good:
            return
        for at, a, b, terms, why in out:
            self.frec(w, at, a, b, terms, "주당이익 = 순이익 ÷ 가중평균유통보통주식수", 0.999999, 1.999999, why, unit="원")
        self.eps.append(dict(t=tid, N=N))

    def f_etr(self, T, w):
        """평균유효세율 = 법인세비용 ÷ 법인세비용차감전순이익 (K-IFRS 1012 문단 86) — 적힌 소수 자리까지"""
        labs = {i: nl(" ".join(T.label(i))) for i in T.data}
        R = [i for i in T.data if re.search(r"유효세율|유효법인세율", labs[i])]
        if not R:
            return
        r, tid = R[0], w["t"]
        pb = [i for i in T.data if i < r and "차감전" in labs[i] and re.search(r"이익|손익|손실", labs[i])]
        tx = [i for i in T.data if i < r and re.match(r"^법인세(?:비용|수익|등)", labs[i]) and not re.search(r"적용|세율|에따른|차감전", labs[i])]
        if not pb or not tx:
            return
        out, good = [], False
        for j in T.vcols:
            t = FOOT.sub("", T.G[r][j][0]).strip() if T.G[r][j][1] else ""
            m = re.fullmatch(r"(\()?\s*([-−△])?\s*(\d+(?:\.(\d+))?)\s*%?\s*(\))?", t)
            pbt, tax = T.v(pb[0], j), T.v(tx[-1], j)
            if not m or not pbt or tax is None:
                continue
            x = float(m.group(3)) * (-1 if (m.group(1) or m.group(2)) else 1)
            k = len(m.group(4) or "")
            raw = tax / pbt * 100
            got = math.copysign(abs(raw), x) if x else raw
            why = "평균유효세율 = 법인세비용 ÷ 법인세비용차감전순이익 (K-IFRS 1012 문단 86)" + (" — 부호 표시만 다름" if x and raw and (x > 0) != (raw > 0) else "")
            ok = 0.5 * 10 ** -k + 1e-9
            good = good or abs(x - got) <= ok
            out.append(((tid, r, j), x, got, [("", tax, (tid, tx[-1], j), None), ("÷", pbt, (tid, pb[0], j), None), ("×", 100, None, "퍼센트(%)로")], why, ok, 10 ** -k + 1e-9))
        if not good:
            return
        for at, a, b, terms, why, ok, mid in out:
            self.frec(w, at, a, b, terms, "유효세율 = 법인세비용 ÷ 법인세비용차감전순이익", ok, mid, why, unit="%")

    def crosslinks(self):
        """표 사이를 잇는 칸 (같은 값일 때만) — 주식 수 산정표 합계 ↔ 주당이익 표의 가중평균유통보통주식수, 당기 변동표 기초 ↔ 전기 변동표 기말"""
        for ws in self.ws:
            T, w = self.tables[ws["t"]]
            if ws["r"] is None:
                continue
            for t0 in ws["tots"]:
                v = T.v(t0, ws["r"])
                if not v:
                    continue
                cand = []
                for ep in self.eps:
                    E, we = self.tables[ep["t"]]
                    if we["note"] != w["note"]:
                        continue
                    ns = [i for i in ep["N"] if "희석" not in nl(" ".join(E.label(i)))] or ep["N"]
                    cand += [(ep["t"], i, j) for i in ns for j in E.vcols if E.v(i, j) == v]
                tags = {self.coltag(self.tables[c[0]][0], c[2]) for c in cand}
                if len({eff(t) if t else None for t in tags}) > 1:
                    tg = self.tag(w["cap"])
                    cand = [c for c in cand if tg is not None and self.coltag(self.tables[c[0]][0], c[2]) is not None
                            and eff(self.coltag(self.tables[c[0]][0], c[2])) == eff(tg)]
                if cand and len({(c[0], c[2]) for c in cand}) == len({c[0] for c in cand}):
                    self.links.append(dict(s="가중평균유통보통주식수 = 산정표 합계", x=[(ws["t"], t0, ws["r"])] + cand))
        pt = self.pairtags()
        by = {}
        for rf in self.rfs:
            by.setdefault(self.tables[rf["t"]][1]["note"], []).append(rf)
        for note, lst in by.items():
            tg = {}
            for rf in lst:
                w = self.tables[rf["t"]][1]
                t = pt.get(rf["t"]) or self.tag(w["cap"])
                if t is not None:
                    tg[rf["t"]] = eff(t) if t[1] == "말" else t[0]
            cur = [rf for rf in lst if tg.get(rf["t"]) == self.fy[0]]
            old = [rf for rf in lst if tg.get(rf["t"]) == self.fy[0] - 1]
            for a in cur:
                for b in old:
                    if a["o"] != b["o"]:
                        continue
                    A, B = self.tables[a["t"]][0], self.tables[b["t"]][0]
                    if a["o"] == "v":
                        hb = {"/".join(kn(x) for x in B.hl[j]): j for j in B.vcols}
                        pairs = [((a["t"], a["b"], j), (b["t"], b["e"], hb.get("/".join(kn(x) for x in A.hl[j])))) for j in A.vcols]
                    else:
                        lb = {kn(" ".join(B.label(i))): i for i in B.data}
                        pairs = [((a["t"], i, a["b"]), (b["t"], lb.get(kn(" ".join(A.label(i)))), b["e"])) for i in A.data]
                    for ca, cb in pairs:
                        if None in cb:
                            continue
                        va, vb = A.v(ca[1], ca[2]), B.v(cb[1], cb[2])
                        if va is not None and vb is not None and va and abs(va - vb) < 1e-6:
                            self.links.append(dict(s="당기 기초 = 전기 기말 (같은 보고서의 두 변동표)", x=[ca, cb]))

    def vertical(self, T, w):
        tid = w["t"]
        rows = [(i, T.label(i)) for i in T.data]
        if w["sec"] in self.st:
            return
        if RESTATE.search(f'{w.get("note") or ""} {w.get("cap") or ""}'):
            return
        cont = self.continued(T, w)
        if any(re.search(r"(부채|자본|차입금|레버리지).*비율", nl(" ".join(lab))) for _, lab in rows):
            return
        kind_of = []
        for i, lab in rows:
            n = [nl(x) for x in lab]
            tw = [x for x in n if x in TOTAL]
            if tw and len(n) == 1:
                kind_of.append("T")
            elif tw or any(x.endswith("소계") or ((x.endswith("합계") or x.endswith("총계")) and x not in TOTAL) or subword(x, o) for x, o in zip(n, lab)):
                kind_of.append("S")
            else:
                kind_of.append("")
        mixed = len({curs(lab) for _, lab in rows} - {frozenset()}) >= 2
        for j in [c for c in T.vcols if not ratecol(" ".join(T.hu[c]), T.hl[c][-1] if T.hl[c] else "")]:
            fxcol = mixed and bool(re.search(r"외화", " ".join(T.hl[j]))) and not re.search(r"환산|원화", " ".join(T.hl[j]))

            def S(h):
                return H(sum(v for v, _, _ in h), len(h), [(tid, i2, j) for _, _, i2 in h])
            for p, (i, lab) in enumerate(rows):
                if kind_of[p] not in ("T", "S"):
                    continue
                wv = T.v(i, j)
                if wv is None:
                    continue
                stop = ("T",) if kind_of[p] == "T" else ("T", "S")
                q = p - 1
                while q >= 0 and kind_of[q] not in stop:
                    q -= 1
                if cont and q < 0:
                    continue
                blk = list(range(q + 1, p))
                nxt = p + 1
                while nxt < len(rows) and kind_of[nxt] not in ("T", "S"):
                    nxt += 1
                after = list(range(p + 1, nxt))
                cur = curs(lab)
                if fxcol and not cur:
                    continue
                if "이연법인세" in nl(" ".join(lab)) and any(kind_of[x] == "T" for x in range(p)):
                    continue
                cnt = any(COUNT.search(y) for y in lab)
                big = any(nl(y) in ("자산총계", "부채총계", "자본총계") for y in lab)

                def vals(ps, keep):
                    return [(T.v(rows[x][0], j), rows[x][1], rows[x][0]) for x in ps
                            if keep(x) and T.v(rows[x][0], j) is not None and (not cur or curs(rows[x][1]) == cur)
                            and (cnt or not big or not any(COUNT.search(y) for y in rows[x][1]))]
                h1 = vals(blk, lambda x: kind_of[x] == "")
                h3 = vals(blk, lambda x: kind_of[x] != "T")
                last_s = max([x for x in blk if kind_of[x] == "S"], default=None)
                h2 = vals(blk, lambda x: kind_of[x] == "S" or (last_s is not None and x > last_s and kind_of[x] == ""))
                h5 = vals(after, lambda x: True) if nl(lab[0]) not in ("자산총계", "부채총계", "자본총계", "순자산") else []
                grp = re.sub(r"(합계|소계|총계|계)$", "", nl(lab[0])) if lab else None
                hg = vals(blk, lambda x: grp is not None and kind_of[x] == "" and rows[x][1] and nl(rows[x][1][0]) == grp)
                h1b = [x for x in h1 if not balance(x[1])]
                h3b = [x for x in h3 if not balance(x[1])]
                hyps = []
                if q >= 0 and T.v(rows[q][0], j) is not None and not cur:
                    run = [(T.v(rows[q][0], j), rows[q][1], rows[q][0])] + vals(blk, lambda x: kind_of[x] == "")
                    if len(run) >= 2:
                        cells = [(tid, x[2], j) for x in run]
                        t2 = [run[0][0]] + [-v for v, _, _ in run[1:]]
                        t3 = [run[0][0]] + [(-abs(v) if any(DEDUCT.search(nl(x)) for x in lb) else v) for v, lb, _ in run[1:]]
                        hyps.append(H(sum(v for v, _, _ in run), len(run), cells))
                        hyps.append(H(sum(t2), len(run), cells, terms=t2))
                        hyps.append(H(sum(t3), len(run), cells, terms=t3))
                if last_s is not None and T.v(rows[last_s][0], j) is not None and not cur:
                    tail = [(T.v(rows[x][0], j), rows[x][1], rows[x][0]) for x in blk if x > last_s and kind_of[x] == "" and T.v(rows[x][0], j) is not None]
                    if tail:
                        s0 = T.v(rows[last_s][0], j)
                        cells = [(tid, rows[last_s][0], j)] + [(tid, x[2], j) for x in tail]
                        t2 = [s0] + [-v for v, _, _ in tail]
                        hyps += [H(s0 + sum(v for v, _, _ in tail), len(tail) + 1, cells), H(sum(t2), len(tail) + 1, cells, terms=t2)]
                tl = nl(" ".join(lab))
                if ("채권" in tl) != ("채무" in tl):
                    lo = max([x for x in range(p) if kind_of[x] == "T"], default=-1)
                    pool = vals(range(lo + 1, p), lambda x: kind_of[x] == "")
                    pick = [x for x in pool if bool(re.search(r"채무|매입|미지급|차입|예수|선수|리스부채", " ".join(x[1]))) == ("채무" in tl)]
                    if pick:
                        hyps.append(S(pick))
                h1c = [x for x in h1 if not any(COUNT.search(y) for y in x[1])]
                h1d = [h1[k] for k in range(len(h1)) if not (k and h1[k][0] == h1[k - 1][0] and h1[k][0] != 0)]
                cut = max([x for x in blk if all(T.v(rows[x][0], jj) is None for jj in T.vcols)], default=None)
                hs = vals([x for x in blk if cut is not None and x > cut], lambda x: kind_of[x] == "")
                if len(h1) == 1 and not big:
                    hyps.append(S(h1))
                if len(h1) >= 2:
                    two = [(tid, h1[-2][2], j), (tid, h1[-1][2], j)]
                    hyps.append(H(h1[-2][0] - h1[-1][0], 2, two, terms=[h1[-2][0], -h1[-1][0]]))
                    hyps.append(H(h1[-2][0] - abs(h1[-1][0]), 2, two, terms=[h1[-2][0], -abs(h1[-1][0])]))
                    t2 = [(-abs(v) if any(re.search(r"비용|손실|차손", nl(x)) for x in lb) else v) for v, lb, _ in h1]
                    hyps.append(H(sum(t2), len(h1), [(tid, i2, j) for _, _, i2 in h1], terms=t2))
                    num = [x for x in h1 if x[1] and (re.match(r"^\s*\d{1,2}\s*\.", x[1][0]) or SECNUM.match(x[1][0]))]
                    if len(num) >= 2:
                        hyps.append(S(num))
                    hc = collapse(h1)
                    if hc is not None:
                        hyps.append(H(sum(v for v, _ in hc), len(hc), [(tid, i2, j) for _, i2 in hc], terms=[v for v, _ in hc]))
                for h in (h1, h2, h3, h5, hg, h1b, h3b, h1c, h1d, hs):
                    if len(h) >= 2:
                        hyps.append(S(h))
                        d = [(-abs(v) if (v > 0 and any(DEDUCT.search(nl(x)) for x in lb)) else v) for v, lb, _ in h]
                        hyps.append(H(sum(d), len(h), [(tid, i2, j) for _, _, i2 in h], terms=d))
                me = nl(" ".join(lab))
                qt = p - 1
                while qt >= 0 and kind_of[qt] != "T" and not (kind_of[qt] == "S" and nl(" ".join(rows[qt][1])) == me):
                    qt -= 1
                wide = vals(range(qt + 1, p), lambda x: kind_of[x] != "T") if kind_of[p] == "S" else h3
                pos = {rows[x][0]: x for x in range(len(rows))}
                ss = [x for x in wide if kind_of[pos[x[2]]] == "S"]
                if len(ss) == 2:
                    two = [(tid, x[2], j) for x in ss]
                    hyps += [H(ss[0][0] + ss[1][0], 2, two), H(ss[0][0] - ss[1][0], 2, two, terms=[ss[0][0], -ss[1][0]])]
                if grp:
                    hd = max([x for x in range(p) if all(T.v(rows[x][0], jj) is None for jj in T.vcols) and rows[x][1] and nl(rows[x][1][0]) == grp], default=None)
                    if hd is not None:
                        hb = vals(range(hd + 1, p), lambda x: kind_of[x] != "T")
                        hb1 = [x for x in hb if kind_of[pos[x[2]]] == ""]
                        if hb1:
                            hyps.append(S(hb1))
                        hc = collapse(hb, False) if len(hb) >= 2 else None
                        if hc:
                            hyps.append(H(sum(v for v, _ in hc), len(hc), [(tid, i2, j) for _, i2 in hc], terms=[v for v, _ in hc]))
                for hh, loose in ((wide, False), (wide, True), (h1, True)):
                    hc = collapse(hh, loose) if len(hh) >= 2 else None
                    if hc is not None and len(hc) >= 2:
                        hyps.append(H(sum(v for v, _ in hc), len(hc), [(tid, i2, j) for _, i2 in hc], terms=[v for v, _ in hc]))
                        if len(hc) == 2:
                            hyps.append(H(hc[0][0] - hc[1][0], 2, [(tid, i2, j) for _, i2 in hc], terms=[hc[0][0], -hc[1][0]]))
                if len(hs) == 1:
                    hyps.append(S(hs))
                for hh in (h1, wide):
                    hc = collapse(hh, False, True) if len(hh) >= 2 else None
                    if hc is not None and len(hc) >= 2:
                        hyps.append(H(sum(v for v, _ in hc), len(hc), [(tid, i2, j) for _, i2 in hc], terms=[v for v, _ in hc]))
                sg, acc, flip = 1, [], set()
                for x in blk:
                    i2 = rows[x][0]
                    if all(T.v(i2, jj) is None for jj in T.vcols):
                        t2 = nl(" ".join(rows[x][1]))
                        if "부채" in t2:
                            sg = -1
                            flip.add(-1)
                        elif "자산" in t2:
                            sg = 1
                            flip.add(1)
                    elif kind_of[x] == "" and T.v(i2, j) is not None:
                        acc.append((sg * T.v(i2, j), (tid, i2, j)))
                if flip == {1, -1} and acc:
                    hyps.append(H(sum(v for v, _ in acc), len(acc), [c for _, c in acc], terms=[v for v, _ in acc]))
                if "순자산" in me:
                    an = [x for x in blk if T.v(rows[x][0], j) is not None and "자산" in nl(" ".join(rows[x][1])) and "순자산" not in nl(" ".join(rows[x][1]))]
                    ln = [x for x in blk if T.v(rows[x][0], j) is not None and "부채" in nl(" ".join(rows[x][1]))]
                    for a2 in an[:6]:
                        for b2 in [y for y in ln if y > a2][:6]:
                            hyps.append(H(T.v(rows[a2][0], j) - T.v(rows[b2][0], j), 2, [(tid, rows[a2][0], j), (tid, rows[b2][0], j)],
                                          terms=[T.v(rows[a2][0], j), -T.v(rows[b2][0], j)]))
                if len(lab) >= 2:
                    key = nl(lab[-1])
                    hk = vals([x for x in range(qt + 1, p) if kind_of[x] == "" and len(rows[x][1]) >= 2 and nl(rows[x][1][-1]) == key], lambda x: True)
                    if hk:
                        hyps.append(S(hk))
                nb = [x for x in h1 if not (x[1] and BULLET.match(x[1][0]))]
                if len(nb) >= 2 and len(nb) < len(h1):
                    hyps.append(S(nb))
                if not hyps:
                    continue
                self.rec("V", w, " / ".join(lab), " ".join(T.hl[j]) or f"{j + 1}열", wv, hyps, len(h1) or len(h3), (tid, i, j))

    def horizontal(self, T, w):
        tid = w["t"]
        bottom = [nl(h[-1]) if h else "" for h in T.hl]
        tot = [j for j in T.vcols if bottom[j] in TOTAL or bottom[j].endswith("합계") or bottom[j].endswith("총계")]
        sub = {j for j in T.vcols if bottom[j].endswith("소계") or ctrlname(bottom[j])}
        skip = {j for j in T.vcols if re.search(r"율|%|만기|일자|기간|단가|주가|이자|주식\s*수|주식의\s*수|수량|\(단위\s*:\s*주\)", "".join(T.hu[j]))
                or noadd(T.hl[j][-1] if T.hl[j] else "")}

        def istot(x):
            return x in TOTAL or x.endswith(("합계", "소계", "총계")) or ctrlname(x)

        def gsum(cols, d):
            """머리글 d단에서 묶음별로 — 묶음에 제 합계 열(한 단 짧은 열 또는 '계' 열)이 있으면 그 열만, 없으면 아래 단으로"""
            groups = OrderedDict()
            for j in cols:
                groups.setdefault(T.hl[j][d] if len(T.hl[j]) > d else None, []).append(j)
            out = []
            for key, cs in groups.items():
                if key is None or len(cs) == 1:
                    out += cs
                    continue
                own = [j for j in cs if len(T.hl[j]) == d + 1]
                tc = own or [j for j in cs if istot(nl(T.hl[j][d + 1]))]
                out += tc[-1:] if tc else gsum(cs, d + 1)
            return out
        for t in tot:
            if bottom[t] in ("부채총계", "자본총계") and any("자산" in bottom[j] for j in T.vcols if j < t):
                continue
            prev = max([x for x in tot if x < t], default=(T.lab[-1] if T.lab else -1))
            nxt = min([x for x in tot if x > t], default=T.w)
            before = [j for j in T.vcols if prev < j < t and j not in skip]
            same = [j for j in before if T.hl[j][:1] == T.hl[t][:1] and len(T.hl[t]) > 1]
            after = [j for j in T.vcols if t < j < nxt and j not in skip and T.hl[j][:max(1, len(T.hl[t]) - 1)] == T.hl[t][:max(1, len(T.hl[t]) - 1)]] if len(T.hl[t]) > 1 else \
                    [j for j in T.vcols if t < j < nxt and j not in skip and len(T.hl[j]) == 1]
            nob = [j for j in before if not re.search(r"장부금액|계약상", "".join(T.hl[j]))]
            hassub = any(j in sub for j in before)
            maxsub = max([x for x in before if x in sub], default=10 ** 9)
            dd = len(T.hl[t]) - 1
            tree = []
            if dd >= 0:
                par = T.hl[t][:dd]
                lo = max([x for x in tot if x < t and len(T.hl[x]) == dd + 1 and T.hl[x][:dd] == par], default=-1)
                tree = gsum([j for j in T.vcols if lo < j < t and j not in skip and len(T.hl[j]) > dd and T.hl[j][:dd] == par], dd)
            for i in T.data:
                wv = T.v(i, t)
                if wv is None:
                    continue
                hyps = []
                for cols, single in ((before, False), (same, False), (nob, False), ([j for j in before if j not in sub], hassub),
                                     ([j for j in before if j in sub or j > maxsub], hassub), (after, False)):
                    got = [j for j in cols if T.v(i, j) is not None]
                    if len(got) >= 2 or (single and len(got) == 1):
                        hyps.append(H(sum(T.v(i, j) for j in got), len(got), [(tid, i, j) for j in got]))
                if prev in tot and T.v(i, prev) is not None:
                    got = [j for j in before if T.v(i, j) is not None]
                    hyps.append(H(T.v(i, prev) + sum(T.v(i, j) for j in got), len(got) + 1, [(tid, i, prev)] + [(tid, i, j) for j in got]))
                got = [j for j in tree if T.v(i, j) is not None]
                if len(got) >= 2 or (len(got) == 1 and dd >= 1 and len(tree) == 1):
                    hyps.append(H(sum(T.v(i, j) for j in got), len(got), [(tid, i, j) for j in got]))
                if hyps:
                    self.rec("H", w, " / ".join(T.label(i)), " ".join(T.hl[t]), wv, hyps, hyps[0][1], (tid, i, t))

    def rows_of(self, sec):
        """본표 자료 표들의 행 → [(정리한 이름, 원래 이름, [당기, 전기] 각 (값, 몇째 칸, 칸 수, (표, 행, 열)), where)]"""
        out = []
        for T, w in self.st[sec]:
            groups = self.period_groups(T)
            for i in T.data:
                lab = T.label(i)
                per = []
                for cols in groups[:2]:
                    got = [(T.v(i, j), p, j) for p, j in enumerate(cols) if T.v(i, j) is not None]
                    per.append((got[-1][0], got[-1][1], len(cols), (w["t"], i, got[-1][2])) if got else (None, None, len(cols), None))
                out.append((nl(" ".join(lab)), " ".join(lab), per, w))
        return out

    def held(self, rows, g, word):
        """'매각예정' 자산(또는 부채) 행 값의 합 (구분 합계 밖에 따로 적는 회사가 있다)"""
        hit = [r for r in rows if "매각예정" in r[0] and word in r[0] and pv(r, g) is not None]
        return sum(pv(r, g) for r in hit), [pc(r, g) for r in hit]

    def ident(self, kind, rows, total, parts, sign_free=False):
        """total = Σ parts (이름으로 찾은 행). sign_free면 빼기/더하기 둘 다 견줌."""
        idx = {}
        for k, r in enumerate(rows):
            idx.setdefault(r[0], k)

        def find(names):
            for nm in names:
                if nm in idx:
                    return idx[nm]
            return None
        kt = find(total)
        ks = [find(p) for p in parts]
        if kt is None or any(k is None for k in ks):
            return
        for g in range(2):
            wv = pv(rows[kt], g)
            vs = [pv(rows[k], g) for k in ks]
            if wv is None or any(v is None for v in vs):
                continue
            cells = [pc(rows[k], g) for k in ks]
            hyps = [H(sum(vs), len(vs), cells)]
            if kind == "BS" and total[0] in ("자산총계", "부채총계"):
                hv, hc = self.held(rows, g, "자산" if total[0] == "자산총계" else "부채")
                if hv:
                    hyps.append(H(sum(vs) + hv, len(vs) + 1, cells + hc))
                lo = max([k for k in range(kt) if rows[k][0] in ("자산총계", "부채총계")], default=-1)
                rom = [k for k in range(lo + 1, kt) if SECNUM.match(rows[k][1].strip()) and pv(rows[k], g) is not None]
                if len(rom) > len(vs):
                    hyps.append(H(sum(pv(rows[k], g) for k in rom), len(rom), [pc(rows[k], g) for k in rom]))
            if sign_free and len(vs) == 2:
                hyps += [H(vs[0] - vs[1], 2, cells, terms=[vs[0], -vs[1]]), H(abs(vs[0]) - abs(vs[1]), 2, cells, terms=[abs(vs[0]), -abs(vs[1])]),
                         H(vs[0] + abs(vs[1]), 2, cells, terms=[vs[0], abs(vs[1])])]
            self.rec(kind, rows[kt][3], rows[kt][1], PNAME[g], wv, hyps, len(vs), pc(rows[kt], g))

    def statements(self):
        bs = self.rows_of("BS")
        if bs:
            for tot, parts in ((["자산총계"], [["유동자산"], ["비유동자산"]]),
                               (["부채총계"], [["유동부채"], ["비유동부채"]]),
                               (["부채및자본총계"], [["부채총계"], ["자본총계"]]),
                               (["자본총계"], [["지배기업소유주지분", "지배기업의소유주에게귀속되는자본", "지배기업소유지분", "지배기업소유주에게귀속되는자본", "지배기업의소유주지분", "지배주주지분"], ["비지배지분", "비지배주주지분"]])):
                self.ident("BS", bs, tot, parts)
            self.ident("BS", bs, ["자산총계"], [["부채및자본총계"]])
            self.bs_blocks(bs)
        isr = self.rows_of("IS")
        if isr:
            self.is_checks(isr)
        cf = self.rows_of("CF")
        if cf:
            self.cf_checks(cf, bs)
        if bs:
            self.sce_checks(bs)

    def bs_blocks(self, rows):
        none = (None, None, 2, None)
        for g in range(2):
            ncol = [r[2][g][2] for r in rows if g < len(r[2])]
            if not ncol:
                continue
            if max(ncol) == 2:
                for k, (n, lab, per, where) in enumerate(rows):
                    if g >= len(per) or per[g][0] is None or per[g][1] != 1:
                        continue
                    if n == "부채및자본총계":
                        continue
                    totlike = "총계" in n or "합계" in n
                    if not totlike:
                        blk = []
                        for q in range(k + 1, len(rows)):
                            x = rows[q][2][g] if g < len(rows[q][2]) else none
                            if x[0] is not None and x[1] == 1:
                                break
                            if "총계" in rows[q][0] or "합계" in rows[q][0]:
                                break
                            if x[0] is not None:
                                blk.append((x[0], x[3]))
                        if blk:
                            self.rec("BS", where, lab, PNAME[g], per[g][0], [H(sum(v for v, _ in blk), len(blk), [c for _, c in blk])], len(blk), per[g][3])
                        elif SECNUM.match(lab.strip()) or ctrlname(n):
                            b2 = []
                            for q in range(k + 1, len(rows)):
                                n2, lab2 = rows[q][0], rows[q][1]
                                x = rows[q][2][g] if g < len(rows[q][2]) else none
                                if (SECNUM.match(lab2.strip()) and not ctrlname(n)) or n2.startswith("비지배") or "총계" in n2 or "합계" in n2:
                                    break
                                if x[0] is not None and x[1] == 1:
                                    b2.append((x[0], x[3]))
                            if len(b2) >= 2:
                                self.rec("BS", where, lab, PNAME[g], per[g][0], [H(sum(v for v, _ in b2), len(b2), [c for _, c in b2])], len(b2), per[g][3])
                    else:
                        rs, ls = [], []
                        for q in range(k - 1, -1, -1):
                            n2 = rows[q][0]
                            x = rows[q][2][g] if g < len(rows[q][2]) else none
                            if ("총계" in n2 or "합계" in n2) and x[1] == 1:
                                break
                            if x[0] is None:
                                continue
                            (rs if x[1] == 1 else ls).append((x[0], n2, rows[q][1], x[3]))
                        blk = rs or ls
                        if len(blk) >= 2:
                            hy = [H(sum(x[0] for x in blk), len(blk), [x[3] for x in blk])]
                            rom = [x for x in rs if SECNUM.match(x[2].strip())]
                            if rom:
                                hy.append(H(sum(x[0] for x in rom), len(rom), [x[3] for x in rom]))
                            cn = [x for x in rs if ctrlname(x[1]) or x[1].startswith("비지배")]
                            if cn:
                                hy.append(H(sum(x[0] for x in cn), len(cn), [x[3] for x in cn]))
                            self.rec("BS", where, lab, PNAME[g], per[g][0], hy, len(blk), per[g][3])
            else:
                names = [r[0] for r in rows]

                def at(nm, start=0):
                    for k in range(start, len(names)):
                        if names[k] == nm:
                            return k
                    return None
                for head, nxt in (("유동자산", "비유동자산"), ("비유동자산", "자산총계"), ("유동부채", "비유동부채"), ("비유동부채", "부채총계")):
                    a = at(head)
                    b = at(nxt, (a or 0) + 1) if a is not None else None
                    if a is None or b is None:
                        continue
                    if SECNUM.match(rows[a][1].strip()):
                        b = next((q for q in range(a + 1, b) if SECNUM.match(rows[q][1].strip())), b)
                    wv = pv(rows[a], g)
                    blk = [q for q in range(a + 1, b) if pv(rows[q], g) is not None]
                    nh = [q for q in blk if "매각예정" not in rows[q][0]]
                    if wv is not None and len(blk) >= 2:
                        self.rec("BS", rows[a][3], rows[a][1], PNAME[g], wv,
                                 [H(sum(pv(rows[q], g) for q in blk), len(blk), [pc(rows[q], g) for q in blk]),
                                  H(sum(pv(rows[q], g) for q in nh), len(nh), [pc(rows[q], g) for q in nh])], len(blk), pc(rows[a], g))
                a, b = at("부채총계"), at("자본총계")
                if a is not None and b is not None and b > a:
                    ks = [q for q in range(a + 1, b) if pv(rows[q], g) is not None]
                    ctrl = [q for q in ks if ctrlname(names[q])]
                    nci = [q for q in ks if names[q].startswith("비지배")]
                    wv = pv(rows[b], g)
                    if ctrl and nci and nci[0] > ctrl[0]:
                        c0 = ctrl[0]
                        items = [q for q in ks if c0 < q < nci[0]]
                        if len(items) >= 2:
                            self.rec("BS", rows[c0][3], rows[c0][1], PNAME[g], pv(rows[c0], g),
                                     [H(sum(pv(rows[q], g) for q in items), len(items), [pc(rows[q], g) for q in items])], len(items), pc(rows[c0], g))
                    elif wv is not None and len(ks) >= 2:
                        self.rec("BS", rows[b][3], rows[b][1], PNAME[g], wv,
                                 [H(sum(pv(rows[q], g) for q in ks), len(ks), [pc(rows[q], g) for q in ks])], len(ks), pc(rows[b], g))

    def is_checks(self, rows):
        names = [r[0] for r in rows]

        def at(pred, start=0):
            for k in range(start, len(names)):
                if pred(names[k]):
                    return k
            return None

        def between(a, b, g):
            return [q for q in range(a + 1, b) if pv(rows[q], g) is not None]
        rev = at(lambda n: n in ("매출액", "매출", "수익", "영업수익", "수익(매출액)", "매출액(수익)") or n.startswith("매출액"))
        cogs = at(lambda n: n.startswith("매출원가"))
        gp = at(lambda n: n.startswith("매출총이익") or n.startswith("매출총손익"))
        op = at(lambda n: n.startswith("영업이익") or n.startswith("영업손익") or n.startswith("영업손실"))
        pbt = at(lambda n: "차감전" in n and ("순이익" in n or "순손익" in n or "계속영업" in n or "순손실" in n))
        tax = at(lambda n: n.startswith("법인세비용") or n.startswith("법인세수익") or n == "법인세등")
        cont = at(lambda n: n.startswith("계속영업이익") or n.startswith("계속영업순이익") or n.startswith("계속영업손익"))
        ni = at(lambda n: n.startswith("당기순이익") or n.startswith("당기순손익") or n.startswith("당기순손실"))
        oci = at(lambda n: n.startswith("기타포괄손익") or n.startswith("기타포괄이익") or n.startswith("기타포괄손실"))
        tci = at(lambda n: n.startswith("총포괄") or n.startswith("당기총포괄"))
        for g in range(2):
            def v(k):
                return pv(rows[k], g) if k is not None else None

            def c(k):
                return pc(rows[k], g) if k is not None else None

            def chk(tk, a, b):
                if None in (tk, a, b) or None in (v(tk), v(a), v(b)):
                    return
                A, B = v(a), v(b)
                cells = [c(a), c(b)]
                hy = [H(A - B, 2, cells, terms=[A, -B]), H(A + B, 2, cells), H(abs(A) - abs(B), 2, cells, terms=[abs(A), -abs(B)]),
                      H(A - abs(B), 2, cells, terms=[A, -abs(B)])]
                if "손실" in rows[tk][0] or "손실" in rows[a][0]:
                    hy += [H(abs(v(tk)), 2, cells, "손실 줄 — 부호 표시만 다름", h[4] if h[4] is not None else [A, B]) for h in list(hy) if abs(abs(h[0]) - abs(v(tk))) < 0.5]
                self.rec("IS", rows[tk][3], rows[tk][1], PNAME[g], v(tk), hy, 2, c(tk))
            if rev is not None and cogs is not None and gp is not None and rev < cogs < gp:
                chk(gp, rev, cogs)
            if gp is not None and op is not None and gp < op and len(between(gp, op, g)) == 1:
                chk(op, gp, between(gp, op, g)[0])
            if pbt is not None and tax is not None and pbt < tax:
                tgt = cont if (cont is not None and cont > tax) else ni
                if tgt is not None and tgt > tax and len(between(pbt, tgt, g)) == 1:
                    chk(tgt, pbt, tax)
            if ni is not None and oci is not None and tci is not None and ni < oci < tci and v(oci) is not None:
                if v(tci) is not None and v(ni) is not None:
                    cells = [c(ni), c(oci)]
                    hy = [H(v(ni) + v(oci), 2, cells), H(v(ni) - v(oci), 2, cells, terms=[v(ni), -v(oci)])]
                    if "손실" in rows[tci][0] or "손실" in rows[ni][0]:
                        hy += [H(abs(v(tci)), 2, cells, "손실 줄 — 부호 표시만 다름", h[4] if h[4] is not None else [v(ni), v(oci)])
                               for h in list(hy) if abs(abs(h[0]) - abs(v(tci))) < 0.5]
                    self.rec("IS", rows[tci][3], rows[tci][1], PNAME[g], v(tci), hy, 2, c(tci))

    def cf_checks(self, rows, bs):
        names = [r[0] for r in rows]

        def at(pred):
            for k, n in enumerate(names):
                if pred(n):
                    return k
            return None
        op = at(lambda n: n.startswith("영업활동") and "현금흐름" in n)
        inv = at(lambda n: n.startswith("투자활동") and "현금흐름" in n)
        fin = at(lambda n: n.startswith("재무활동") and "현금흐름" in n)
        net = at(lambda n: "현금및현금성자산의" in n and re.search(r"순증|증감|순감|증가|감소", n) and "기초" not in n and "기말" not in n)
        fx = next((k for k in range((fin if fin is not None else -1) + 1, len(names))
                   if re.search(r"환율변동|외화환산|외화표시|환산차이|환율차이", names[k]) and not re.search(r"손실|이익|손익", names[k])), None)
        beg = at(lambda n: "기초" in n and "현금" in n)
        end = at(lambda n: "기말" in n and "현금" in n)
        cash = None
        for n, lab, per, where in bs:
            if n == "현금및현금성자산":
                cash = per
                break
        for g in range(2):
            def v(k):
                return pv(rows[k], g) if k is not None else None

            def c(k):
                return pc(rows[k], g) if k is not None else None
            if None not in (op, inv, fin, net) and None not in (v(op), v(inv), v(fin), v(net)):
                s = v(op) + v(inv) + v(fin)
                base = [c(op), c(inv), c(fin)]
                hyps = [H(s, 3, base)] + ([H(s + v(fx), 4, base + [c(fx)])] if v(fx) is not None else [])
                ex = [q for q in range(fin + 1, net) if v(q) is not None and q != fx and re.search(r"연결범위|연결실체|매각예정|사업결합|종속기업|분할", names[q])]
                if ex:
                    e = sum(v(q) for q in ex)
                    xc = [c(q) for q in ex]
                    hyps += [H(s + e, 3 + len(ex), base + xc)] + ([H(s + v(fx) + e, 4 + len(ex), base + [c(fx)] + xc)] if v(fx) is not None else [])
                self.rec("CF", rows[net][3], rows[net][1], PNAME[g], v(net), hyps, 3, c(net))
            if None not in (beg, net, end) and None not in (v(beg), v(net), v(end)):
                s = v(beg) + v(net)
                base = [c(beg), c(net)]
                hyps = [H(s, 2, base)] + ([H(s + v(fx), 3, base + [c(fx)])] if v(fx) is not None else [])
                self.rec("CF", rows[end][3], rows[end][1], PNAME[g], v(end), hyps, 2, c(end))
            if end is not None and v(end) is not None and cash is not None and g < len(cash) and cash[g][0] is not None:
                f = UF.get(rows[end][3]["unit"], 0)
                hy = [H(cash[g][0], 1, [cash[g][3]])] + [H(cash[g][0] + gv / f, 1, [cash[g][3]], "재무상태표 현금이 정부보조금을 뺀 금액",
                                                            [cash[g][0], (gv / f, "정부보조금")]) for gv in (self.grants if f else [])]
                self.rec("CF-BS", rows[end][3], rows[end][1] + " ↔ 재무상태표 현금및현금성자산", PNAME[g], v(end), hy, 1, c(end))

    def sce_checks(self, bs):
        te = tw = None
        for n, lab, per, where in bs:
            if n == "자본총계":
                te, tw = per, where
                break
        if te is None or not self.st["SCE"]:
            return
        ends = []
        for T, where in self.st["SCE"]:
            bottom = [nl(h[-1]) if h else "" for h in T.hl]
            tc = [j for j in T.vcols if bottom[j] in TOTAL or bottom[j].endswith("총계") or bottom[j].endswith("합계") or bottom[j].startswith("총")]
            if not tc:
                continue
            for i in T.data:
                lab = nl(" ".join(T.label(i)))
                if "기말" in lab or re.search(r"\d{4}\.\d{1,2}\.\d{1,2}|\d{4}년\d{1,2}월\d{1,2}일", lab):
                    x = T.v(i, tc[-1])
                    if x is not None:
                        ends.append((x, (where["t"], i, tc[-1])))
        if not ends:
            return
        for g in range(2):
            if g < len(te) and te[g][0] is not None:
                wv = te[g][0]
                best = min(ends, key=lambda e: abs(e[0] - wv))
                self.rec("SCE-BS", tw, "재무상태표 자본총계 ↔ 자본변동표 기말 총계", PNAME[g], wv, [H(best[0], 1, [best[1]])], 1, te[g][3])

    def note_no(self, w):
        m = re.match(r"(\d{1,2})\.", w["note"] or "")
        return int(m.group(1)) if m else None

    def pairtags(self):
        """'당기와 전기 중 …' 설명 아래 머리글이 같은 표 둘 → {표: (사업연도, '')}.
        한 표의 기초가 다른 표의 기말과 같으면(기초 = 전기말) 기초 쪽 표가 당기 — 숫자로 맞춰 볼 수 있을 때만 정한다."""
        out = {}
        data = [(T, w) for T, w in self.tables if w["data"] and w["sec"] == "주석"]

        def col(T, pat):
            return next((j for j in T.vcols if T.hl[j] and re.search(pat, nl(T.hl[j][-1]))), None)

        def agree(X, lx, Y, ly, jb, je):
            n = ok = 0
            for k, i in lx.items():
                if k in ly:
                    a, b = X.v(i, jb), Y.v(ly[k], je)
                    if a is not None and b is not None and (a or b):
                        n += 1
                        ok += abs(a - b) < 0.5
            return n >= 2 and ok >= 0.8 * n
        for (A, wa), (B, wb) in zip(data, data[1:]):
            if wa["note"] != wb["note"] or A.hl != B.hl or wa["t"] in out:
                continue
            if self.tag(wa["cap"]) is not None or not PER_WORD.search(wa["cap"] or ""):
                continue
            if wb["cap"] and "계속" not in wb["cap"] and wb["cap"] != wa["cap"]:
                continue
            jb, je = col(A, r"^기초|기초(?:금액|잔액)$|^전기말"), col(A, r"^기말|기말(?:금액|잔액)$|^당기말")
            if jb is None or je is None:
                continue
            la = {kn(" ".join(A.label(i))): i for i in A.data}
            lb = {kn(" ".join(B.label(i))): i for i in B.data}
            y = self.fy[0]
            if agree(A, la, B, lb, jb, je):
                out[wa["t"]], out[wb["t"]] = (y, ""), (y - 1, "")
            elif agree(B, lb, A, la, jb, je):
                out[wa["t"]], out[wb["t"]] = (y - 1, ""), (y, "")
        for (A, wa), (B, wb) in zip(data, data[1:]):
            if wa["note"] != wb["note"] or A.hl != B.hl or wa["t"] in out:
                continue
            if self.tag(wa["cap"]) is not None or not re.search(r"당\s*기", wa["cap"] or ""):
                continue
            tb = self.tag(wb["cap"])
            if tb is not None and tb[0] == self.fy[0] - 1 and self.periodonly(wb["cap"]):
                out[wa["t"]] = (self.fy[0], tb[1])
        return out

    def cellkeys(self, want):
        """주석 표의 금액 칸 → {(주석 제목, 표 설명, 행, 열, 말·초): [(값, 단위, 칸, 행 이름, 열 이름, where)]}.
        want='prior'면 이 보고서의 전기 칸, 'current'면 당기 칸. 칸의 기간은 열 머리 → 기간만 적힌 행 이름 → 위쪽 기간 줄 → 표 설명 순으로 읽는다."""
        y0 = self.fy[0] - (1 if want == "prior" else 0)
        out, self.unread = {}, 0
        pt = self.pairtags()
        for T, w in self.tables:
            if w["sec"] != "주석" or not w["data"]:
                continue
            title = kn(w["note"].split(".", 1)[-1]) if w["note"] else ""
            cap = capnorm(w["cap"])
            ct = pt.get(w["t"]) or self.tag(w["cap"])
            ctags = {j: self.coltag(T, j) for j in T.vcols}
            cpath = {j: "/".join(x for x in (kn(p) for p in T.hl[j]) if x) for j in T.vcols}
            block, hit = None, False
            for i in T.data:
                lab = T.label(i)
                lt = " ".join(lab)
                rt = self.tag(lt) if lab and self.periodonly(lt) else None
                vals = [(j, T.v(i, j)) for j in T.vcols if T.v(i, j) is not None]
                if rt is not None and not vals:
                    block = rt[0] + 1 if rt[1] == "말" else rt[0]
                    continue
                rpath = kn(lt)
                for j, v in vals:
                    t = ctags[j]
                    if t is None:
                        t = rt if rt is not None else ((block, "") if block is not None else ct)
                    if t is None:
                        continue
                    hit = True
                    if t[0] != y0:
                        continue
                    out.setdefault((title, cap, rpath, cpath[j], t[1]), []).append((v, w["unit"], (w["t"], i, j), lt, " ".join(T.hl[j]), w))
                if rt is not None:
                    block = rt[0] + 1 if rt[1] == "말" else rt[0]
            if not hit:
                self.unread += 1
        return out

    def notecells(self):
        """주석 표의 모든 금액 칸 → [(값, 단위, (표, 행, 열), 주석 번호)]"""
        out = []
        for T, w in self.tables:
            if w["sec"] != "주석":
                continue
            no = self.note_no(w)
            for i in range(len(T.G)):
                for j in range(T.w):
                    t, o = T.G[i][j]
                    if not o or not t:
                        continue
                    v = T.v(i, j) if (i in T.data and j in T.vcols) else None
                    if v:
                        out.append((v, w["unit"], (w["t"], i, j), no))
                        continue
                    m = INUNIT.match(t.strip())
                    if m:
                        x = float(m.group(1).replace(",", ""))
                        if x:
                            out.append((x, m.group(2), (w["t"], i, j), no))
        return out


def same(a, ua, b, ub):
    """두 금액 → (결과, 차이, 허용 차이, 설명) — 단위가 다르면 원으로 바꿔 큰 단위의 반까지 단수차이. 견줄 수 없는 단위면 None"""
    if ua == ub:
        A, B, lim = a, b, 0
    elif ua in UF and ub in UF:
        A, B, lim = a * UF[ua], b * UF[ub], max(UF[ua], UF[ub])
    else:
        return None
    d = A - B
    if abs(d) < 1e-6:
        return "일치", 0.0, lim, ""
    if ua == ub and abs(d) <= 1 + 1e-9:
        return "단수차이", d, 1, "끝자리 1 차이 (반올림을 다시 함)"
    if abs(abs(A) - abs(B)) < 1e-6:
        return "일치", 0.0, lim, "부호 표시만 다름"
    if lim and abs(d) < lim:
        return "일치", d, lim, "단위가 달라 큰 단위로 견줌 (반올림·끝자리 버림)"
    return "불일치", d, lim, ""


PART = {"BS": re.compile(r"(?:비)?유동(?:자산|부채)|자본"),
        "CF": re.compile(r"(영업|투자|재무)활동.*현금")}


def occ(rows, sec=None):
    """본표 행 → {(구역, 이름, 구역 안에서 몇째 같은 이름): 행}. 구역은 재무상태표의 유동·비유동 자산·부채·자본,
    현금흐름표의 영업·투자·재무활동 — 같은 이름의 줄(예: 투자활동과 재무활동의 '정부보조금의 상환')은 같은 구역 안에서만 짝짓는다."""
    seen, out, part = {}, {}, None
    pat = PART.get(sec)
    for r in rows:
        if not r[0]:
            continue
        if pat is not None:
            m = pat.fullmatch(r[0]) if sec == "BS" else pat.match(r[0])
            if m:
                part = m.group(1) if sec == "CF" else r[0]
        c = seen.get((part, r[0]), 0)
        seen[(part, r[0])] = c + 1
        out[(part, r[0], c)] = r
    return out


def prior(cur, prev):
    """올해 보고서의 전기 숫자 ↔ 작년 보고서의 당기 숫자 → (기록들, 셈)"""
    out, st = [], {"짝 없음": 0, "모호": 0}
    for sec in ("BS", "IS", "CF"):
        A, B = occ(cur.rows_of(sec), sec), occ(prev.rows_of(sec), sec)
        na, nb = {}, {}
        for k in A:
            na[k[1]] = na.get(k[1], 0) + 1
        for k in B:
            nb[k[1]] = nb.get(k[1], 0) + 1
        for key, ra in A.items():
            va = pv(ra, 1)
            if va is None:
                continue
            rb = B.get(key)
            if rb is None and na[key[1]] == 1 and nb.get(key[1]) == 1:
                rb = next(v for k, v in B.items() if k[1] == key[1])
            if rb is None or pv(rb, 0) is None:
                st["짝 없음"] += 1
                continue
            r = same(va, ra[3]["unit"], pv(rb, 0), rb[3]["unit"])
            if r is None:
                continue
            out.append(dict(cat="prior", res=r[0], w=ra[3], row=ra[1], col="전기 ↔ 작년 당기", a=va, b=pv(rb, 0), diff=r[1], tol=r[2], why=r[3],
                            unit=ra[3]["unit"], ub=rb[3]["unit"], pw=rb[3], refs=[("cur", pc(ra, 1), []), ("prev", pc(rb, 0), [])]))
    A, B = cur.cellkeys("prior"), prev.cellkeys("current")
    B2 = {}
    for (t, c, r, col, suf), lst in B.items():
        B2.setdefault((t, r, col, suf), []).extend(lst)
    ra = {w["t"]: {kn(" ".join(T.label(i))) for i in T.data} for T, w in cur.tables}
    rb = {w["t"]: {kn(" ".join(T.label(i))) for i in T.data} for T, w in prev.tables}

    def like(wa, wb):
        """두 표의 행 이름이 6할 넘게 같다 — 표 설명이 해마다 달라도 같은 표"""
        a, b = ra[wa["t"]], rb[wb["t"]]
        return len(a & b) >= 0.6 * max(1, len(a | b))
    for key, la in A.items():
        for x in la:
            lb = B.get(key) or [y for y in B2.get((key[0],) + key[2:], []) if like(x[5], y[5])]
            if not lb:
                st["짝 없음"] += 1
                continue
            hits = [same(x[0], x[1], y[0], y[1]) for y in lb]
            ok = [k for k, h in enumerate(hits) if h and h[0] == "일치"] or [k for k, h in enumerate(hits) if h and h[0] == "단수차이"]
            if ok:
                k = ok[0]
            elif len(la) == 1 and len(lb) == 1 and hits[0]:
                k = 0
            else:
                st["모호"] += 1
                continue
            y, h = lb[k], hits[k]
            out.append(dict(cat="prior", res=h[0], w=x[5], row=x[3], col=x[4], a=x[0], b=y[0], diff=h[1], tol=h[2], why=h[3],
                            unit=x[1], ub=y[1], pw=y[5], pcol=y[4], prow=y[3], refs=[("cur", x[2], []), ("prev", y[2], [])]))
    return out, st


def refs(s):
    """'주석' 칸 글 → 주석 번호들 ('4,5' '5(1)' '2.3' '4~6')"""
    s = re.sub(r"\(\s*\d{1,2}\s*\)", "", s or "")
    s = re.sub(r"(\d{1,2})\s*\.\s*(\d{1,2})", lambda m: f"{m.group(1)},{m.group(2)}" if int(m.group(2)) > int(m.group(1)) else m.group(1), s)
    out = []
    for a, sep, b in re.findall(r"(\d{1,3})\s*(?:([~∼\-])\s*(\d{1,3}))?", s):
        a = int(a)
        if b and 0 < int(b) - a <= 6:
            out += list(range(a, int(b) + 1))
        else:
            out.append(a)
            if b:
                out.append(int(b))
    return [x for x in dict.fromkeys(out) if 0 < x < 100]


def cindex(cells):
    """주석 칸 찾기 표 — 원 단위 금액, 천 원·백만 원으로 묶은 금액, 단위를 모를 때는 적힌 숫자"""
    ix = {"raw": {}, 1: {}, 1000: {}, 1000000: {}}
    for c in cells:
        v, u = abs(c[0]), c[1]
        ix["raw"].setdefault((v, u), []).append(c)
        f = UF.get(u)
        if f:
            B = v * f
            ix[1].setdefault(round(B), []).append(c)
            for g in (1000, 1000000):
                ix[g].setdefault(round(B / g), []).append(c)
    return ix


def lookup(ix, v, u, ok):
    """금액 v(단위 u)와 같은 주석 칸 → ('일치', 칸) — 같은 금액 먼저, 다음은 단위가 다른 표에서 큰 단위로 반올림하면 같은 금액"""
    v = abs(v)
    for c in ix["raw"].get((v, u), []):
        if ok(c[3]):
            return "일치", c
    f = UF.get(u)
    if not f:
        return None
    A = v * f
    for c in ix[1].get(round(A), []):
        if ok(c[3]) and abs(abs(c[0]) * UF[c[1]] - A) < 0.5:
            return "일치", c
    for g in (1000, 1000000):
        k = round(A / g)
        for kk in (k - 1, k, k + 1):
            for c in ix[g].get(kk, []):
                fc = UF[c[1]]
                if fc != f and ok(c[3]) and abs(abs(c[0]) * fc - A) < max(fc, f):
                    return "일치", c
    return None


FIXED = (
    ("IS", r"주당(?!기)", r"주당"),
    ("IS", r"^법인세(?:비용|수익|등)", r"법인세"),
    ("BS", r"^유형자산$", r"유형자산"),
    ("BS", r"^무형자산$|^영업권및무형자산$|^무형자산및영업권$", r"무형자산"),
    ("BS", r"^투자부동산$", r"투자부동산"),
    ("BS", r"^사용권자산$", r"사용권자산|리스"),
    ("BS", r"^(?:유동|비유동)?리스부채$", r"리스"),
    ("BS", r"^(?:유동|비유동)?(?:충당부채|장기충당부채|단기충당부채)$", r"충당부채"),
    ("BS", r"^재고자산$", r"재고자산"),
    ("BS", r"^(?:유동|비유동)?(?:매출채권|매출채권및기타채권|매출채권및기타수취채권)$", r"매출채권"),
    ("BS", r"^(?:유동|비유동)?(?:단기차입금|장기차입금|차입금)$", r"차입금"),
    ("BS", r"^(?:유동|비유동)?전환사채$", r"사채"),
    ("BS", r"^현금및현금성자산$", r"현금"),
    ("IS", r"^매출원가$", r"비용의성격|성격별|매출원가"),
    ("IS", r"^판매비와관리비$|^판매비및관리비$", r"판매비|비용의성격|성격별"),
)


def notecheck(doc):
    """재무제표 '주석' 칸 번호 → 그 주석 표에 같은 금액이 있는가 → 기록들.
    번호가 없는 줄은 FIXED의 제목으로 찾은 주석에서 같은 금액을 찾았을 때만 '일치'로 적는다 (어느 주석인지 단정할 수 없어 못 찾음은 적지 않음)."""
    out = []
    nos = {doc.note_no(w) for _, w in doc.tables if w["sec"] == "주석"} - {None}
    if not nos:
        return out
    titles = {}
    for _, w in doc.tables:
        no = doc.note_no(w)
        if w["sec"] == "주석" and no is not None and no not in titles:
            titles[no] = kn(w["note"].split(".", 1)[-1])
    ix = cindex(doc.notecells())
    for sec in ("BS", "IS", "CF"):
        for T, w in doc.st[sec]:
            jn = T.notecol()
            groups = doc.period_groups(T)
            for i in T.data:
                txt, orig = T.G[i][jn] if jn is not None else ("", False)
                rf = refs(txt) if orig else []
                fixed = None
                if not rf:
                    name = nl(" ".join(T.label(i)))
                    rx = next((t for s, r, t in FIXED if s == sec and re.search(r, name)), None)
                    fixed = [no for no, t in titles.items() if rx and re.search(rx, t)]
                    if not fixed:
                        continue
                for g, cols in enumerate(groups[:2]):
                    got = [(T.v(i, j), j) for j in cols if T.v(i, j)]
                    if not got:
                        continue
                    v, j = got[-1]
                    unit = "원" if re.search(r"주당(?!기)", " ".join(T.label(i))) else w["unit"]
                    if fixed:
                        hit = lookup(ix, v, unit, lambda no: no in fixed)
                        if hit:
                            f = hit[1]
                            out.append(dict(cat="notes", res="일치", w=w, row=" ".join(T.label(i)), col=PNAME[g], a=v, b=f[0], diff=None, tol=None,
                                            why=f"재무제표에 주석 번호가 없어 제목으로 찾은 주석 {f[3]}({titles.get(f[3], '')})에 같은 금액", unit=unit, ub=f[1],
                                            note="", fw=doc.tables[f[2][0]][1], refs=[("cur", (w["t"], i, j), []), ("cur", f[2], [])]))
                        continue
                    hit = lookup(ix, v, unit, lambda no: no in rf)
                    why, found = "", None
                    if hit:
                        res, found = hit
                        why = "단위가 달라 큰 단위로 견줌 (반올림·끝자리 버림)" if found[1] != unit else ""
                    else:
                        big = abs(v) * UF[unit] >= 1e6 if unit in UF else abs(v) >= 1000
                        other = lookup(ix, v, unit, lambda no: no is not None and no not in rf) if big else None
                        if other:
                            res, found = "다른 주석에서 찾음", other[1]
                            why = f"적힌 번호({', '.join(map(str, rf))})가 아닌 주석 {found[3]}에 같은 금액"
                        else:
                            res = "못 찾음"
                            gone = [n for n in rf if n not in nos]
                            why = (f"이 보고서에서 주석 {', '.join(map(str, gone))}을(를) 찾지 못함" if gone else
                                   f"주석 {', '.join(map(str, rf))}의 표에 같은 금액이 없음 — 나눠 적었거나 합계 줄이 없을 수 있음")
                    out.append(dict(cat="notes", res=res, w=w, row=" ".join(T.label(i)), col=PNAME[g], a=v, b=(found[0] if found else None),
                                    diff=None, tol=None, why=why, unit=unit, ub=(found[1] if found else None), note=txt,
                                    fw=(doc.tables[found[2][0]][1] if found else None),
                                    refs=[("cur", (w["t"], i, j), [])] + ([("cur", found[2], [])] if found else [])))
    return out


def lookall(ix, v, u, cap=8):
    """금액 v(단위 u)와 같은 주석 칸 모두 (lookup과 같은 견줌) — cap개를 넘으면 흔한 숫자로 보고 []"""
    v, out, seen = abs(v), [], set()
    f = UF.get(u)

    def put(c):
        if c[2] not in seen:
            seen.add(c[2])
            out.append(c)
    for c in ix["raw"].get((v, u), []):
        put(c)
    if f:
        A = v * f
        for c in ix[1].get(round(A), []):
            if abs(abs(c[0]) * UF[c[1]] - A) < 0.5:
                put(c)
        for g in (1000, 1000000):
            k = round(A / g)
            for kk in (k - 1, k, k + 1):
                for c in ix[g].get(kk, []):
                    fc = UF[c[1]]
                    if fc != f and abs(abs(c[0]) * fc - A) < max(fc, f):
                        put(c)
    return out if len(out) <= cap else []


def discont(d):
    """'중단영업' 제목 주석의 자료 표들 → (주석 제목, [(T, w)]) 또는 None"""
    tabs = [(T, w) for T, w in d.tables if w["sec"] == "주석" and w["data"] and "중단영업" in (w["note"] or "")]
    return (tabs[0][1]["note"], tabs) if tabs else None


def disc_cells(d, tabs, row):
    """중단영업 주석의 전기 표에서 손익계산서 줄과 이름이 같은 줄 → (칸들, 합, 단위) 또는 None. 합계 열이 있으면 그 열만"""
    key = kn(row)
    for T, w in tabs:
        tg = d.tag(w["cap"])
        if tg is None or eff(tg) != d.fy[0] - 1:
            continue
        for i in T.data:
            if kn(" ".join(T.label(i))) != key:
                continue
            tot = [j for j in T.vcols if totword(nl(T.hl[j][-1] if T.hl[j] else ""))]
            cols = tot[-1:] or [j for j in T.vcols if not ratecol(" ".join(T.hu[j]))]
            cells = [(w["t"], i, j) for j in cols if T.v(i, j) is not None]
            if cells:
                return cells, sum(T.v(c[1], c[2]) for c in cells), w["unit"]
    return None


SAYK = {"V": "합계 = 항목의 합", "H": "합계 열 = 칸들의 합", "BS": "재무상태표 구분 합계", "IS": "손익계산서 셈", "CF": "현금흐름표 셈",
        "CF-BS": "현금흐름표 기말 현금 = 재무상태표 현금및현금성자산", "SCE-BS": "재무상태표 자본총계 = 자본변동표 기말 총계"}


def calc_of(r, role="cur"):
    """기록 → 계산 과정 {t: [[연산, 값, 칸 (문서, 표, 행, 열) | None, 이름 | '']], g: 계산한 값, w: 적힌 값, d: 차이, tol, u: 단위, s: 식, n: 덧붙임}.
    칸 이름은 화면이 표에서 읽는다 — 이름은 칸이 없는 상수(기간일수·%)와 전기대사의 두 쪽에만 적는다."""
    cat = r["cat"]
    if cat == "foot":
        out = []
        for k, (op, v, c, lb) in enumerate(r.get("terms") or []):
            if k == 0:
                o, vv = "", v
            elif op in ("+", ""):
                o, vv = ("−", abs(v)) if v < 0 else ("+", v)
            else:
                o, vv = op, v
            out.append([o, vv, [role] + list(c) if c else None, lb or ""])
        return {"t": out, "g": r["b"], "w": r["a"], "d": r["diff"], "tol": r["tol"], "u": r["w"]["unit"] if r.get("unit") is None else r["unit"],
                "s": r.get("say") or SAYK.get(r.get("kind"), "합계 = 항목의 합"), "n": r["why"] if r["why"] and r["why"] != r.get("say") else ""}
    if cat == "prior":
        cur, prev = r["refs"][0][1], r["refs"][1][1]
        u, ub = r["unit"], r["ub"]
        if u != ub and u in UF and ub in UF:
            t = [["", r["a"] * UF[u], f"올해 보고서의 전기 ({u} → 원)", ["cur"] + list(cur)], ["−", r["b"] * UF[ub], f"작년 보고서의 당기 ({ub} → 원)", ["prev"] + list(prev)]]
            U = "원"
        else:
            t = [["", r["a"], "올해 보고서의 전기", ["cur"] + list(cur)], ["−", r["b"], "작년 보고서의 당기", ["prev"] + list(prev)]]
            U = u
        return {"t": [[o, v, c, lb] for o, v, lb, c in t], "g": t[0][1] - t[1][1], "w": None, "d": r["diff"], "tol": r["tol"], "u": U,
                "s": "올해 보고서의 전기 − 작년 보고서의 당기", "n": r["why"]}
    if cat == "notes":
        t = [["", r["a"], ["cur"] + list(r["refs"][0][1]), f"재무제표 ({r['unit']})"]]
        if r["b"] is not None:
            t.append(["=", r["b"], ["cur"] + list(r["refs"][1][1]), f"주석 표 ({r['ub']})"])
        return {"t": t, "g": None, "w": None, "d": None, "tol": None, "u": r["unit"], "s": "같은 금액이 주석 표에 있는가 (부호는 보지 않음)", "n": r["why"]}
    return None


def relations(docs, recs, dc=None):
    """기록과 칸을 잇는 근거 목록 → (목록, 중단영업 주석을 이은 전기대사 수).
    한 근거: {c: 검사, r: 결과, k: 기록 열쇠, s: 무엇, x: [[문서, 표, 행, 열, 구실]], f: 계산 과정 {t: [[연산, 값, x 번호, 이름?]], g, w, d, tol, u, n}}.
    구실: a = 맞춰 본 칸, h = 더한 칸·계산에 쓴 칸, p = 짝지은 칸, t = 표만 (행·열 −1). 작년 보고서·견줄 판 안의 검산과 표 사이 같은 값도 길잡이로 싣는다 (기록 열쇠 없음)."""
    rel, pairs = [], set()

    def pack(c, r, k, s, x, f=None):
        if f:
            t = []
            for op, v, cell, lb in f["t"]:
                xi = -1
                if cell:
                    xi = next((n for n, y in enumerate(x) if y[:4] == cell), -1)
                    if xi < 0:
                        x.append(cell + ["h"])
                        xi = len(x) - 1
                t.append([op, v, xi] + ([lb] if lb else []))
            f = {a: b for a, b in dict(f, t=t).items() if b is not None and b != ""}
            if f.get("s") == s:
                f.pop("s")
        e = {"c": c, "r": r, "s": s, "x": x}
        if k:
            e["k"] = k
        if f:
            e["f"] = f
        rel.append(e)
        return len(rel) - 1

    def x_of(r):
        x = []
        for n, (role, at, hot) in enumerate(r["refs"]):
            if at:
                x.append([role, at[0], at[1], at[2], "a" if n == 0 else "p"])
            x += [[role, c[0], c[1], c[2], "h"] for c in hot if c]
        return x
    SAY = {"prior": "올해 보고서의 전기 = 작년 보고서의 당기", "notes": "재무제표 금액 = 주석 표 금액", "ver": "두 판의 같은 칸"}
    for r in recs:
        x = x_of(r)
        if not x:
            continue
        s = r.get("say") or SAYK.get(r.get("kind"), "") if r["cat"] == "foot" else SAY.get(r["cat"], "")
        r["ri"] = pack(r["cat"], r["res"], r["key"], s, x, calc_of(r))
        if r["cat"] == "notes" and len(r["refs"]) > 1:
            pairs.add((r["refs"][0][1], r["refs"][1][1]))
    for role in ("prev", "other"):
        d = docs.get(role)
        if d is None:
            continue
        for c in d.checks:
            if not c["at"]:
                continue
            x = [[role, c["at"][0], c["at"][1], c["at"][2], "a"]] + [[role, y[0], y[1], y[2], "h"] for y in c["cells"] if y]
            pack("foot", c["res"], "", c.get("say") or SAYK.get(c["kind"], ""), x, calc_of(dict(c, cat="foot"), role))
    for role, d in docs.items():
        if d is None:
            continue
        for L in d.links:
            pack("link", "같은 값", "", L["s"], [[role, c[0], c[1], c[2], "a" if n == 0 else "p"] for n, c in enumerate(L["x"])])
    d = docs["cur"]
    ix = cindex(d.notecells())
    for sec in ("BS", "IS", "CF"):
        for T, w in d.st[sec]:
            if w["unit"] not in UF:
                continue
            for i in T.data:
                for j in T.vcols:
                    v = T.v(i, j)
                    if not v or abs(v) * UF[w["unit"]] < 1e6:
                        continue
                    me = (w["t"], i, j)
                    hits = [c for c in lookall(ix, v, w["unit"]) if (me, c[2]) not in pairs]
                    if hits:
                        pack("link", "같은 금액", "", "재무제표 금액과 같은 금액이 있는 주석 칸 (번호·제목과 상관없이 금액으로 찾음)",
                             [["cur", w["t"], i, j, "a"]] + [["cur", c[2][0], c[2][1], c[2][2], "p"] for c in hits])
    n = 0
    if dc:
        for r in recs:
            if r["cat"] != "prior" or r["res"] != "불일치" or r["w"].get("sec") != "IS":
                continue
            got = disc_cells(d, dc[1], r["row"])
            x = [["cur"] + list(r["refs"][0][1]) + ["a"], ["prev"] + list(r["refs"][1][1]) + ["p"]]
            f = None
            if got:
                cells, sm, u = got
                dw = abs(r["diff"]) * (1 if r["unit"] != r["ub"] else UF.get(r["unit"], 1))
                sw = abs(sm) * UF.get(u, 1)
                f = {"t": [["+" if k else "", d.cv(c), ["cur"] + list(c), ""] for k, c in enumerate(cells)], "g": sm, "u": u,
                     "s": f"중단영업 주석 전기 표의 '{r['row'][:20]}' 합",
                     "n": ("전기대사 차이와 같은 금액" if abs(dw - sw) < max(UF.get(u, 1), UF.get(r["unit"], 1)) else
                           f"전기대사 차이 {abs(r['diff']):,.0f}{'원' if r['unit'] != r['ub'] else r['unit']}과 다름 — 차이의 일부만 설명하거나 다른 까닭이 있을 수 있음")}
            else:
                x.append(["cur", dc[1][0][1]["t"], -1, -1, "t"])
            r.setdefault("rx", []).append(pack("re", "주석", "", f"올해 보고서의 중단영업 주석 ({dc[0][:30]}) — 중단영업으로 나눈 사업의 전기 손익", x, f))
            n += 1
    return rel, n


def vsig(T, w):
    return f"{w['sec']}|{kn(w['note'].split('.', 1)[-1]) if w['note'] else ''}|" + "/".join(kn(" ".join(T.label(i)))[:20] for i in T.data[:6])


def cellt(T, i, j):
    return re.sub(r"\s+", " ", T.G[i][j][0]).strip() if j < T.w and T.G[i][j][1] else ""


def versions(old, new, cap=3000):
    """두 판 견주기 (old = 견줄 판, new = 이 판) → 기록들 (추가·수정·삭제)"""
    out = []

    def add(res, w, row, col, a, b, rn=None, ro=None):
        if len(out) < cap:
            out.append(dict(cat="ver", res=res, w=w, row=row, col=col, a=a, b=b, diff=None, tol=None, why="", unit=None,
                            refs=([("cur", rn, [])] if rn else []) + ([("other", ro, [])] if ro else [])))
    A, B = old.tables, new.tables
    sm = difflib.SequenceMatcher(None, [vsig(T, w) for T, w in A], [vsig(T, w) for T, w in B], autojunk=False)
    for op, a1, a2, b1, b2 in sm.get_opcodes():
        n = min(a2 - a1, b2 - b1) if op in ("equal", "replace") else 0
        for x, y in zip(range(a1, a1 + n), range(b1, b1 + n)):
            (Ta, wa), (Tb, wb) = A[x], B[y]
            la = [kn(" ".join(Ta.label(i))) or f"#{k}" for k, i in enumerate(Ta.data)]
            lb = [kn(" ".join(Tb.label(i))) or f"#{k}" for k, i in enumerate(Tb.data)]
            ha = " | ".join(" ".join(h) for h in Ta.hl)
            hb = " | ".join(" ".join(h) for h in Tb.hl)
            if ha != hb:
                add("수정", wb, "(머리글)", "", ha, hb, (wb["t"], 0, 0), (wa["t"], 0, 0))
            rm = difflib.SequenceMatcher(None, la, lb, autojunk=False)
            for op2, c1, c2, d1, d2 in rm.get_opcodes():
                m = min(c2 - c1, d2 - d1) if op2 in ("equal", "replace") else 0
                for p, q in zip(range(c1, c1 + m), range(d1, d1 + m)):
                    ia, ib = Ta.data[p], Tb.data[q]
                    for j in range(max(Ta.w, Tb.w)):
                        ta, tb = cellt(Ta, ia, j), cellt(Tb, ib, j)
                        if ta != tb:
                            col = " ".join(Tb.hl[j]) if j < Tb.w else " ".join(Ta.hl[j])
                            add("수정" if ta and tb else ("추가" if tb else "삭제"), wb, " ".join(Tb.label(ib)) or " ".join(Ta.label(ia)), col, ta, tb,
                                (wb["t"], ib, min(j, Tb.w - 1)), (wa["t"], ia, min(j, Ta.w - 1)))
                for p in range(c1 + m, c2):
                    ia = Ta.data[p]
                    add("삭제", wb, " ".join(Ta.label(ia)), "(줄)", " · ".join(cellt(Ta, ia, j) for j in range(Ta.w) if cellt(Ta, ia, j)), "", None, (wa["t"], ia, 0))
                for q in range(d1 + m, d2):
                    ib = Tb.data[q]
                    add("추가", wb, " ".join(Tb.label(ib)), "(줄)", "", " · ".join(cellt(Tb, ib, j) for j in range(Tb.w) if cellt(Tb, ib, j)), (wb["t"], ib, 0), None)
        for x in range(a1 + n, a2):
            Ta, wa = A[x]
            if wa["data"]:
                add("삭제", wa, "(표)", "", wa["cap"] or vsig(Ta, wa), "", None, (wa["t"], 0, 0))
        for y in range(b1 + n, b2):
            Tb, wb = B[y]
            if wb["data"]:
                add("추가", wb, "(표)", "", "", wb["cap"] or vsig(Tb, wb), (wb["t"], 0, 0), None)
    pa = [p for p in old.paras if len(p[2]) >= 2]
    pb = [p for p in new.paras if len(p[2]) >= 2]
    pm = difflib.SequenceMatcher(None, [p[2] for p in pa], [p[2] for p in pb], autojunk=False)
    for op, a1, a2, b1, b2 in pm.get_opcodes():
        if op == "equal":
            continue
        n = min(a2 - a1, b2 - b1) if op == "replace" else 0
        for x, y in zip(range(a1, a1 + n), range(b1, b1 + n)):
            add("수정", dict(sec=pb[y][0], note=pb[y][1], t=None, unit=None, cap="", k=0, data=False), "(문단)", "", pa[x][2][:300], pb[y][2][:300])
        for x in range(a1 + n, a2):
            add("삭제", dict(sec=pa[x][0], note=pa[x][1], t=None, unit=None, cap="", k=0, data=False), "(문단)", "", pa[x][2][:300], "")
        for y in range(b1 + n, b2):
            add("추가", dict(sec=pb[y][0], note=pb[y][1], t=None, unit=None, cap="", k=0, data=False), "(문단)", "", "", pb[y][2][:300])
    return out


RANK = {"불일치": 0, "다른 주석에서 찾음": 1, "단수차이": 2, "못 찾음": 3, "수정": 4, "추가": 5, "삭제": 6, "일치": 9}
CATS = (("foot", "합계검증"), ("prior", "전기대사"), ("notes", "주석대사"), ("ver", "버전비교"))
ROLE = {"cur": "올해 보고서", "prev": "작년 보고서", "other": "견줄 판"}
_LAST = OrderedDict()


def foot_records(d):
    out = []
    for c in d.checks:
        rf = OrderedDict()
        if c["at"]:
            rf[c["at"][0]] = ["cur", c["at"], []]
        for x in c["cells"]:
            rf.setdefault(x[0], ["cur", None, []])[2].append(x)
        out.append(dict(cat="foot", res=c["res"], w=c["w"], row=c["row"], col=c["col"], a=c["a"], b=c["b"], diff=c["diff"], tol=c["tol"],
                        why=c["why"], unit=(c["w"]["unit"] if c.get("unit") is None else c["unit"]), n=c["n"], kind=c["kind"], refs=[tuple(v) for v in rf.values()],
                        at=c["at"], terms=c.get("terms") or [], say=c.get("say", "")))
    return out


def docinfo(d, role, src="", url=""):
    bsu = [w["unit"] for _, w in d.st["BS"]]
    return {"role": role, "label": ROLE[role], "name": d.label, "src": src, "url": url,
            "fy": f"{d.fy[0]}-{d.fy[1]:02d}-{d.fy[2]:02d}" if d.known else "", "unit": (bsu[0] if bsu else d.unit),
            "tables": d.ntab, "notes": len({d.note_no(w) for _, w in d.tables if w["sec"] == "주석"} - {None})}


def restated(d):
    """전기 숫자를 바꿔 적었다는 문단 → (무엇, 어디). '재작성하였습니다'처럼 한 일로 적은 문단만 — '…경우 재작성합니다' 같은 회계정책 글은 빼려고"""
    for sec, note, t in d.paras:
        if len(t) >= 600 or not re.search(r"전기|비교표시|비교 표시", t):
            continue
        for m in re.finditer(r"(재작성|재분류|재표시|구분하여\s*표시|구분\s*표시|다시\s*표시)\s*(?:하였|했|되었|됐)", t):
            if m.group(1) in ("재작성", "재분류", "재표시"):
                what = "재작성·재분류했다고"
            elif "중단영업" in t:
                what = "중단영업을 떼어 전기 손익을 다시 표시했다고"
            else:
                continue
            return what, (f"주석 {note}" if note else d.place(dict(sec=sec, note=note)))
    return None


def assemble(pairs, head):
    """pairs: [{"kind", "cur": Doc, "prev": Doc|None, "other": Doc|None, "src": {역할: (출처, 주소)}, "say": [..]}] → 화면용 결과 (엑셀용 전체는 메모리에)"""
    rid = f"{int(time.time() * 1000):x}"
    full, groups = [], []
    for gi, p in enumerate(pairs):
        cur, prev, other = p["cur"], p.get("prev"), p.get("other")
        docs = {"cur": cur, "prev": prev, "other": other}
        say = list(p.get("say") or [])
        if not cur.known:
            say.append("사업연도 끝('YYYY년 MM월 DD일 현재')을 읽지 못해 날짜로 적힌 기간은 쓰지 않았습니다.")
        if not cur.st["BS"]:
            say.append("재무상태표를 찾지 못해 재무제표 사이 검산·전기대사·주석대사의 재무상태표 부분이 빠졌습니다.")
        recs = foot_records(cur)
        pst = None
        if prev is not None:
            if cur.known and prev.known and prev.fy[0] != cur.fy[0] - 1:
                say.append(f"작년 보고서의 사업연도({prev.fy[0]}년)가 올해 보고서의 전기({cur.fy[0] - 1}년)와 달라 전기대사를 하지 않았습니다.")
            else:
                pr, pst = prior(cur, prev)
                recs += pr
                r = restated(cur)
                if r:
                    say.append(f"회사가 전기 숫자를 {r[0]} 적었습니다 ({r[1]}) — 전기대사 불일치 가운데 일부는 그 때문일 수 있습니다.")
                if getattr(cur, "unread", 0):
                    say.append(f"기간(당기·전기)을 읽지 못한 주석 표 {cur.unread}개는 전기대사에서 빠졌습니다.")
        nr = notecheck(cur)
        if not nr and not any(w["sec"] == "주석" and cur.note_no(w) for _, w in cur.tables):
            say.append("주석 제목('1. 일반사항' 같은 번호 제목)을 읽지 못해 주석대사를 하지 않았습니다.")
        recs += nr
        if other is not None:
            recs += versions(other, cur)
        for k, r in enumerate(recs):
            r["key"] = f"{gi}.{k}"
            r["g"] = gi
        dc = discont(cur) if prev is not None else None
        rel, n = relations(docs, recs, dc)
        if n:
            say.append(f"올해 보고서에 중단영업 주석({dc[0][:30]})이 있습니다 — 중단영업으로 분류한 사업의 손익은 비교 표시하는 전기 손익계산서에서도 "
                       f"따로 떼어 다시 적습니다(K-IFRS 1105 문단 34). 손익계산서 전기대사 불일치 {n}곳에 그 주석 표를 이어 두었습니다.")
        count = {c: {} for c, _ in CATS}
        for r in recs:
            count[r["cat"]][r["res"]] = count[r["cat"]].get(r["res"], 0) + 1
        if pst:
            count["prior"].update({k: v for k, v in pst.items() if v})
        shown = sorted([r for r in recs if r["res"] != "일치"], key=lambda r: (RANK.get(r["res"], 8), [c for c, _ in CATS].index(r["cat"])))
        items, grids = [], {}

        def grid(role, t):
            gk = f"{role}:{t}"
            if gk not in grids:
                d = docs[role]
                T, w = d.tables[t]
                G = dict(T.view(), title=d.place(w), cap=w["cap"], unit=w["unit"], k=w["k"], lc=min(T.vcols) if T.vcols else 1)
                u = d.toc.get(w.get("atoc") or "")
                if u:
                    G["du"], G["dq"] = u, d.marks(t)
                grids[gk] = G
        for role, d in docs.items():
            if d is not None:
                for T, w in d.tables:
                    if w["data"]:
                        grid(role, w["t"])
        for e in rel:
            for x in e["x"]:
                grid(x[0], x[1])
        for r in shown[:SHOW]:
            it = item(r, docs)
            for x in it["refs"]:
                grid(x["doc"], x["t"])
            items.append(it)
        info = [docinfo(d, role, *(p.get("src", {}).get(role) or ("", ""))) for role, d in docs.items() if d is not None]
        groups.append(dict(kind=p["kind"], docs=info, count=count, items=items, grids=grids, rel=rel, more=max(0, len(shown) - SHOW), say=say,
                           has={"prior": prev is not None, "other": other is not None}))
        full.append(dict(kind=p["kind"], docs=info, count=count, say=say, recs=[flat(r, docs) for r in recs]))
    out = dict(head, id=rid, made=dt.datetime.now().strftime("%Y-%m-%d %H:%M"), groups=groups)
    _LAST[rid] = dict(head, made=out["made"], groups=full)
    while len(_LAST) > KEEP:
        _LAST.popitem(last=False)
    return out


def place_of(docs, role, w):
    if not w:
        return ""
    return docs[role].place(w) if docs.get(role) else ""


def item(r, docs):
    """기록 하나 → 화면 줄 (칸 위치는 표 번호·행·열)"""
    rf = []
    for role, at, hot in r["refs"]:
        if not at:
            continue
        rf.append({"doc": role, "t": at[0], "at": [at[1], at[2]], "hot": [[c[1], c[2]] for c in hot if c and c[0] == at[0]]})
        for c in hot:
            if c and c[0] != at[0] and not any(x["t"] == c[0] and x["doc"] == role for x in rf):
                rf.append({"doc": role, "t": c[0], "at": None, "hot": [[y[1], y[2]] for y in hot if y and y[0] == c[0]]})
    w = r["w"] or {}
    return dict(key=r["key"], cat=r["cat"], res=r["res"], place=place_of(docs, "cur", w), cap=w.get("cap", ""), row=r["row"], col=r["col"],
                ri=r.get("ri"), rx=r.get("rx", []), kind=r.get("kind", ""),
                a=r["a"], b=r["b"], diff=r["diff"], tol=r["tol"], why=r["why"], unit=r.get("unit"), ub=r.get("ub"),
                note=r.get("note"), refs=rf, other=(place_of(docs, "prev", r.get("pw")) if r["cat"] == "prior" else
                                                    place_of(docs, "cur", r.get("fw")) if r["cat"] == "notes" else ""))


def flat(r, docs):
    """엑셀 한 줄에 쓸 값만"""
    w = r["w"] or {}
    return dict(key=r["key"], cat=r["cat"], res=r["res"], place=place_of(docs, "cur", w), t=(w.get("k") if w.get("t") is not None else None),
                cap=w.get("cap", ""), row=r["row"], col=r["col"], a=r["a"], b=r["b"], diff=r["diff"], tol=r["tol"], why=r["why"],
                unit=r.get("unit"), ub=r.get("ub"), n=r.get("n"), note=r.get("note"),
                other=(place_of(docs, "prev", r.get("pw")) if r["cat"] == "prior" else place_of(docs, "cur", r.get("fw")) if r["cat"] == "notes" else ""))


def decode(raw):
    if raw[:3] == b"\xef\xbb\xbf":
        return raw[3:].decode("utf-8", "replace")
    m = re.search(rb'(?:encoding|charset)\s*=\s*["\']?([\w-]+)', raw[:600], re.I)
    tries = ([m.group(1).decode("ascii", "ignore")] if m else []) + ["utf-8", "cp949", "euc-kr"]
    for enc in tries:
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return raw.decode("utf-8", "replace")


def htmlish(t):
    return "<DOCUMENT" not in t[:3000].upper() and bool(re.search(r"<html|<body|<table", t[:200000], re.I))


def flatten_html(t):
    """일반 HTML → 문단(<P>)과 표(<TABLE>)만 남긴 글 (DART XML은 그대로 쓴다)"""
    t = re.sub(r"<(script|style)\b.*?</\1>", " ", t, flags=re.S | re.I)
    tabs = []

    def keep(m):
        tabs.append(m.group())
        return f"\x00{len(tabs) - 1}\x00"
    t = re.sub(r"<table\b.*?</table>", keep, t, flags=re.S | re.I)
    t = re.sub(r"<br\s*/?>|</?(?:p|div|h[1-6]|li|title|section|article)\b[^>]*>", "\n", t, flags=re.I)
    t = re.sub(r"<[^>]+>", " ", t)
    out = []
    for line in t.split("\n"):
        for k, part in enumerate(line.split("\x00")):
            if k % 2:
                out.append(tabs[int(part)])
            elif part.strip():
                out.append(f"<P>{html.escape(part.strip())}</P>")
    return "\n".join(out)


def kind_of(name, text):
    if re.search(r"_00761", name or ""):
        return "연결"
    if re.search(r"_00760", name or ""):
        return "별도"
    head = re.sub(r"\s+", "", tx(text[:40000]))[:2500]
    return "연결" if ("연결재무제표에대한감사보고서" in head or "연결감사보고서" in head[:400]) else "별도"


def file_docs(f):
    """화면이 보낸 파일 {"name", "b64"} → [(이름, 종류, 글)] — ZIP(DART 원문 묶음·DSD)은 안의 XML·HTML 가운데 표가 있는 것"""
    try:
        data = base64.b64decode(f.get("b64") or "", validate=True)
    except ValueError:
        raise ValueError("파일을 받지 못했습니다 — 다시 넣어 주세요.")
    if not data:
        raise ValueError("빈 파일입니다.")
    if len(data) > MAX_BYTES:
        raise ValueError(f"파일이 너무 큽니다 — {MAX_BYTES // 1048576}MB까지 읽습니다.")
    name = str(f.get("name") or "파일")
    out = []
    if data[:2] == b"PK":
        z = zipfile.ZipFile(io.BytesIO(data))
        mem = [n for n in z.namelist() if re.search(r"\.(xml|html?)$", n, re.I) and not n.endswith("/")]
        aud = [n for n in mem if re.search(r"_0076[01]\.xml$", n, re.I)]
        for n in (aud or mem):
            t = decode(z.read(n))
            if "<TABLE" not in t.upper():
                continue
            if htmlish(t):
                t = flatten_html(t)
            if not aud and not re.search(r"재무상태표|대차대조표|감사보고서", tx(t[:200000])):
                continue
            out.append((n.rsplit("/", 1)[-1], kind_of(n, t), t))
        if not out:
            raise ValueError(f"{name}: 묶음 안에서 표가 든 감사보고서를 찾지 못했습니다 (XML·HTML 파일을 찾음).")
        return out
    t = decode(data)
    if "<TABLE" not in t.upper():
        raise ValueError(f"{name}: 표를 찾지 못했습니다 — DART XML·HTML·ZIP·DSD 파일인지 확인해 주세요 (PDF·한글·워드는 읽지 않습니다).")
    if htmlish(t):
        t = flatten_html(t)
    return [(name, kind_of(name, t), t)]


def from_files(st):
    cur = file_docs(st.get("cur") or {})
    prev = file_docs(st["prev"]) if (st.get("prev") or {}).get("b64") else []
    other = file_docs(st["other"]) if (st.get("other") or {}).get("b64") else []
    pairs = []
    for k in ("연결", "별도"):
        mine = [x for x in cur if x[1] == k]
        if not mine:
            continue
        n, _, t = mine[0]
        d = Doc(n, t, k, f"{k}감사보고서" if k == "연결" else "감사보고서")
        say = []
        pd = od = None
        pm = [x for x in prev if x[1] == k]
        if pm:
            pd = Doc(pm[0][0], pm[0][2], k, d.label)
        elif prev:
            say.append(f"작년 파일에 같은 종류({k}) 보고서가 없어 전기대사를 하지 않았습니다.")
        else:
            say.append("작년 보고서를 넣지 않아 전기대사는 하지 않았습니다.")
        om = [x for x in other if x[1] == k]
        if om:
            od = Doc(om[0][0], om[0][2], k, d.label)
        elif other:
            say.append(f"견줄 판에 같은 종류({k}) 보고서가 없어 버전비교를 하지 않았습니다.")
        src = {"cur": (f"파일 {n}", ""), "prev": (f"파일 {pm[0][0]}", "") if pm else None, "other": (f"파일 {om[0][0]}", "") if om else None}
        pairs.append(dict(kind=k, cur=d, prev=pd, other=od, src=src, say=say))
    if not pairs:
        raise ValueError("올해 보고서 파일에서 감사보고서를 찾지 못했습니다.")
    return assemble(pairs, {"mode": "file", "corp": str(st.get("corp") or "")})


RE_REP = re.compile(r"(사업보고서|연결감사보고서|감사보고서)\s*\((\d{4})\.(\d{2})\)")


def reports(corp_code):
    """최근 4년 정기공시(없으면 외부감사관련 공시)에서 감사보고서가 든 공시 → [{kind '사업'|'연결'|'별도', y, rcept_no, date, nm}] (최신순), 회사 이름"""
    end = dt.date.today()
    bgn = end - dt.timedelta(days=365 * 4)
    out, name = [], ""
    for ty in ("A", "F"):
        j = dart._json("list.json", corp_code=corp_code, bgn_de=bgn.strftime("%Y%m%d"), end_de=end.strftime("%Y%m%d"), pblntf_ty=ty, page_count=100)
        for d in j.get("list") or []:
            nm = re.sub(r"\s+", " ", d.get("report_nm", "")).strip()
            m = RE_REP.search(nm)
            if not m:
                continue
            name = name or d.get("corp_name", "")
            kind = {"사업보고서": "사업", "연결감사보고서": "연결", "감사보고서": "별도"}[m.group(1)]
            out.append(dict(kind=kind, y=int(m.group(2)), mo=int(m.group(3)), rcept_no=d["rcept_no"], date=dart._iso(d["rcept_dt"]), nm=nm))
        if any(o["kind"] == "사업" for o in out):
            break
    out.sort(key=lambda o: o["rcept_no"], reverse=True)
    return out, name


def audit_xml(rcept_no, main_ok):
    """공시 한 건의 감사보고서 원문 → {"별도": 글, "연결": 글}. 사업보고서는 붙임(_00760·_00761), 감사보고서 공시(main_ok)는 본문.
    DART는 한 번만 부르고 data/cache에 둔다 (본문은 다른 탭과 같은 {접수번호}.xml)."""
    if not re.fullmatch(r"\d{14}", str(rcept_no)):
        raise ValueError("접수번호 형식 오류")
    mk = os.path.join(dart.CACHE, f"{rcept_no}_aud.json")
    if os.path.exists(mk):
        got = json.load(open(mk, encoding="utf-8"))
        out = {k: open(os.path.join(dart.CACHE, fn), encoding="utf-8").read() for k, fn in got.items() if os.path.exists(os.path.join(dart.CACHE, fn))}
        if len(out) == len(got):
            return out
    r = dart._get("document.xml", rcept_no=rcept_no)
    try:
        z = zipfile.ZipFile(io.BytesIO(r.content))
    except zipfile.BadZipFile:
        if dart._LIMIT.search(r.content[:300]):
            raise RuntimeError("오늘 DART 조회 한도를 다 썼습니다 — 내일 다시 하거나 PC 파일로 넣어 주세요.")
        raise RuntimeError(f"DART 원문을 받지 못했습니다 (접수번호 {rcept_no}).")
    names = sorted(z.namelist(), key=lambda n: (len(n), n))
    main = names[0]
    texts = {n: decode(z.read(n)) for n in names}
    mp = os.path.join(dart.CACHE, f"{rcept_no}.xml")
    if not os.path.exists(mp):
        open(mp, "w", encoding="utf-8").write(texts[main])
    got = {}
    for n in names:
        if re.search(r"_00761\.xml$", n):
            got["연결"] = n
        elif re.search(r"_00760\.xml$", n):
            got["별도"] = n
    if not got and main_ok and "<TABLE" in texts[main].upper():
        got[kind_of(main, texts[main])] = main
    files = {}
    for k, n in got.items():
        fn = f"{rcept_no}.xml" if n == main else f"{rcept_no}_{'00761' if k == '연결' else '00760'}.xml"
        p = os.path.join(dart.CACHE, fn)
        if not os.path.exists(p):
            open(p, "w", encoding="utf-8").write(texts[n])
        files[k] = fn
    json.dump(files, open(mk, "w", encoding="utf-8"))
    return {k: texts[n] for k, n in got.items()}


def load_period(lst, y):
    """사업연도 y의 감사보고서 → {"연결"|"별도": (글, 공시)} — 사업보고서(정정본 먼저), 없으면 감사보고서 공시"""
    got = {}
    for o in [o for o in lst if o["y"] == y and o["kind"] == "사업"]:
        files = audit_xml(o["rcept_no"], False)
        if files:
            return {k: (x, o) for k, x in files.items()}
    for k in ("연결", "별도"):
        for o in [o for o in lst if o["y"] == y and o["kind"] == k]:
            files = audit_xml(o["rcept_no"], True)
            if files:
                got[k] = (files.get(k) or next(iter(files.values())), o)
                break
    return got


DARTWEB = "https://dart.fss.or.kr/dsaf001/main.do"
VIEWER = "https://dart.fss.or.kr/report/viewer.do"
TOCKEY = ("rcpNo", "dcmNo", "eleId", "offset", "length", "dtd")
WEBPY = sys.platform == "emscripten"


def toc_nodes(page):
    """DART 공시 화면(main.do)의 왼쪽 목차 → [{text, rcpNo, dcmNo, eleId, offset, length, dtd, atocId, …}] (화면의 makeToc 스크립트에서 읽음)"""
    out = []
    for blk in re.split(r"var\s+node\d+\s*=\s*\{\s*\}\s*;", page or "")[1:]:
        blk = re.split(r"treeData\.push|\['children'\]\.push|var\s+node\d+\s*=", blk)[0]
        kv = dict(re.findall(r"node\d+\['(\w+)'\]\s*=\s*\"([^\"]*)\"\s*;", blk))
        if all(re.fullmatch(r"\d{1,14}", kv.get(k) or "") for k in TOCKEY[:5]) and re.fullmatch(r"[\w.]{1,40}", kv.get("dtd") or ""):
            out.append(kv)
    return out


def att_dcm(page, rcept_no, name):
    """사업보고서 화면의 '첨부' 목록에서 이름이 name(감사보고서·연결감사보고서)인 붙임의 문서 번호(dcmNo)"""
    sel = re.search(r"<select\b[^>]*\bid=[\"']att[\"'][^>]*>(.*?)</select>", page or "", re.S | re.I)
    for v, n in re.findall(r"<option\b[^>]*\bvalue=\"([^\"]*)\"[^>]*>(.*?)</option>", sel.group(1) if sel else "", re.S | re.I):
        m = re.fullmatch(r"rcpNo=(\d{14})&dcmNo=(\d{1,14})", html.unescape(v).strip())
        n = re.sub(r"^\d{4}\.\d{2}\.\d{2}", "", re.sub(r"\s+", "", html.unescape(re.sub(r"<[^>]+>", "", n))))
        if m and m.group(1) == rcept_no and n == name:
            return m.group(2)
    return None


def dart_toc(rcept_no, kind, main):
    """공시 한 건의 감사보고서 목차 → {ATOCID: DART 화면 주소}. main: 감사보고서 공시 본문 (아니면 사업보고서 붙임).
    DART 공시 화면(dart.fss.or.kr — OpenAPI가 아니어서 하루 호출 한도와 상관없음)을 1~2번 읽고 data/cache에 둔다. 못 읽으면 None (표 제목 링크만 빠진다)."""
    if WEBPY or not re.fullmatch(r"\d{14}", str(rcept_no)):
        return None
    mk = os.path.join(dart.CACHE, f"{rcept_no}_toc.json")
    got = {}
    if os.path.exists(mk):
        try:
            got = json.load(open(mk, encoding="utf-8"))
        except ValueError:
            got = {}
        if got.get(kind):
            return got[kind]
    import requests
    hd = {"User-Agent": "Mozilla/5.0"}
    try:
        r = requests.get(DARTWEB, params={"rcpNo": rcept_no}, headers=hd, timeout=15)
        if r.status_code != 200:
            return None
        page = r.text
        if not main:
            dcm = att_dcm(page, rcept_no, "연결감사보고서" if kind == "연결" else "감사보고서")
            if not dcm:
                return None
            r = requests.get(DARTWEB, params={"rcpNo": rcept_no, "dcmNo": dcm}, headers=hd, timeout=15)
            if r.status_code != 200:
                return None
            page = r.text
    except Exception:
        return None
    out = {}
    for n in toc_nodes(page):
        a = n.get("atocId") or ""
        if re.fullmatch(r"\d{1,6}", a) and n["rcpNo"] == rcept_no:
            out.setdefault(a, VIEWER + "?" + "&".join(f"{k}={n[k]}" for k in TOCKEY))
    if not out:
        return None
    got[kind] = out
    try:
        json.dump(got, open(mk, "w", encoding="utf-8"))
    except OSError:
        pass
    return out


def from_dart(corp_code, year=None, name=""):
    lst, nm = reports(corp_code)
    name = name or nm
    if not lst:
        raise ValueError("최근 4년 안에 사업보고서·감사보고서 공시가 없습니다 (DART 정기공시·외부감사관련 목록).")
    years = sorted({o["y"] for o in lst}, reverse=True)
    y = int(year) if str(year or "").strip() else years[0]
    if y not in years:
        raise ValueError(f"{y}년 사업보고서·감사보고서가 없습니다 — 있는 해: {', '.join(map(str, years))}")
    cur = load_period(lst, y)
    if not cur:
        raise ValueError(f"{y}년 공시에서 감사보고서 원문을 찾지 못했습니다.")
    prev = load_period(lst, y - 1) if (y - 1) in years else {}
    url = "https://dart.fss.or.kr/dsaf001/main.do?rcpNo="
    pairs = []
    for k in ("연결", "별도"):
        if k not in cur:
            continue
        x, o = cur[k]
        lab = f"{k}감사보고서" if k == "연결" else "감사보고서"
        d = Doc(o["rcept_no"], x, k, lab)
        d.toc = dart_toc(o["rcept_no"], k, o["kind"] != "사업") or {}
        say, pd = [], None
        src = {"cur": (f"{o['nm']} · {o['date']} 접수" + (" · 붙임" if o["kind"] == "사업" else ""), url + o["rcept_no"])}
        if k in prev:
            px, po = prev[k]
            pd = Doc(po["rcept_no"], px, k, lab)
            pd.toc = dart_toc(po["rcept_no"], k, po["kind"] != "사업") or {}
            src["prev"] = (f"{po['nm']} · {po['date']} 접수" + (" · 붙임" if po["kind"] == "사업" else ""), url + po["rcept_no"])
        else:
            say.append(f"DART에서 {y - 1}년 {lab}를 찾지 못해 전기대사는 하지 않았습니다.")
        miss = [ROLE[r] for r, z in (("cur", d), ("prev", pd)) if z is not None and not any(w.get("atoc") in z.toc for _, w in z.tables if w["data"])]
        if miss and not WEBPY:
            say.append(f"DART 공시 화면의 목차를 읽지 못해 {'·'.join(miss)}의 표 제목에는 DART 링크가 없습니다 (검산 결과는 같습니다).")
        pairs.append(dict(kind=k, cur=d, prev=pd, other=None, src=src, say=say))
    return assemble(pairs, {"mode": "dart", "corp": name, "year": y})


def xlsx(rid, marks):
    full = _LAST.get(str(rid or ""))
    if not full:
        raise ValueError("결과가 메모리에 없습니다 — [검산하기]를 다시 눌러 주세요 (대시보드를 다시 켜거나 결과를 여러 번 새로 만들면 지워집니다).")
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    bold = Font(bold=True)
    fills = {"불일치": "F6E1DF", "다른 주석에서 찾음": "F6ECD9", "단수차이": "F6ECD9", "못 찾음": "EDE9E1", "수정": "E2EAF4", "추가": "E2EAF4", "삭제": "E2EAF4"}
    wb = Workbook()
    ws = wb.active
    ws.title = "요약"
    ws.append(["감사보고서 검산 조서"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append(["회사", full.get("corp") or ""])
    ws.append(["읽은 곳", "DART 공시" if full.get("mode") == "dart" else "PC 파일"])
    ws.append(["만든 시각", full["made"]])
    ws.append(["만든 곳", "대시보드 ⑬ 감사보고서 검산"])
    ws.append(["단수차이 기준", criteria()["tol"]])
    ws.append([])
    ws.append(["보고서", "역할", "이름", "출처", "사업연도 끝", "단위", "검산한 표"])
    for c in ws[ws.max_row]:
        c.font = bold
    for g in full["groups"]:
        for d in g["docs"]:
            ws.append([g["kind"], d["label"], d["name"], d["src"], d["fy"], d["unit"], d["tables"]])
    ws.append([])
    heads = ["일치", "단수차이", "불일치", "다른 주석에서 찾음", "못 찾음", "추가", "수정", "삭제", "짝 없음", "모호"]
    ws.append(["보고서", "검사"] + heads)
    for c in ws[ws.max_row]:
        c.font = bold
    for g in full["groups"]:
        for c, nm in CATS:
            if g["count"].get(c):
                ws.append([g["kind"], nm] + [g["count"][c].get(h, 0) or None for h in heads])
    ws.append([])
    for g in full["groups"]:
        for s in g["say"]:
            ws.append([g["kind"], s])
    ws.append([])
    ws.append(["검토자", ""])
    ws.append(["검토일", ""])
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 16
    for col in "CDEFGHIJKL":
        ws.column_dimensions[col].width = 14
    ws.column_dimensions["D"].width = 40

    def mk(r):
        m = marks.get(r["key"]) or {}
        return ("확인함" if m.get("ok") else ""), (m.get("memo") or "")

    sheets = {
        "foot": ("합계검증", ["보고서", "위치", "표", "표 설명", "행", "열", "적힌 값", "맞춰 본 값", "차이", "허용 차이", "더한 값 수", "단위", "결과", "설명", "확인", "메모"],
                 lambda g, r: [g, r["place"], r["t"], r["cap"], r["row"], r["col"], r["a"], r["b"], r["diff"], r["tol"], r["n"], r["unit"], r["res"], r["why"], *mk(r)]),
        "prior": ("전기대사", ["보고서", "위치", "표", "행", "열", "올해 보고서(전기)", "작년 보고서(당기)", "차이(원 또는 표시 단위)", "단위(올해·작년)", "결과", "설명", "작년 위치", "확인", "메모"],
                  lambda g, r: [g, r["place"], r["t"], r["row"], r["col"], r["a"], r["b"], r["diff"], f"{r['unit']} · {r['ub']}", r["res"], r["why"], r["other"], *mk(r)]),
        "notes": ("주석대사", ["보고서", "재무제표", "행", "기간", "금액", "단위", "주석 칸", "결과", "찾은 곳", "찾은 금액", "찾은 단위", "설명", "확인", "메모"],
                  lambda g, r: [g, r["place"], r["row"], r["col"], r["a"], r["unit"], r["note"], r["res"], r["other"], r["b"], r["ub"], r["why"], *mk(r)]),
        "ver": ("버전비교", ["보고서", "위치", "종류", "행", "열", "견줄 판", "이 판", "확인", "메모"],
                lambda g, r: [g, r["place"], r["res"], r["row"], r["col"], r["a"], r["b"], *mk(r)]),
    }
    for cat, (title, cols, row) in sheets.items():
        rows = [(g["kind"], r) for g in full["groups"] for r in g["recs"] if r["cat"] == cat]
        if not rows:
            continue
        rows.sort(key=lambda x: RANK.get(x[1]["res"], 8))
        s = wb.create_sheet(title)
        s.append(cols)
        for c in s[1]:
            c.font = bold
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for g, r in rows:
            vals = row(g, r)
            s.append([("" if v is None else v) for v in vals])
            fl = fills.get(r["res"])
            if fl:
                for c in s[s.max_row]:
                    c.fill = PatternFill("solid", fgColor=fl)
        for j, nm in enumerate(cols, 1):
            L = get_column_letter(j)
            s.column_dimensions[L].width = 42 if nm in ("위치", "표 설명", "행", "설명", "견줄 판", "이 판", "작년 위치", "찾은 곳") else (10 if nm in ("표", "더한 값 수", "결과", "확인") else 16)
            if nm in ("적힌 값", "맞춰 본 값", "차이", "올해 보고서(전기)", "작년 보고서(당기)", "차이(원 또는 표시 단위)", "금액", "찾은 금액", "허용 차이"):
                for c in s[L][1:]:
                    c.number_format = "#,##0.##;-#,##0.##;0"
        s.freeze_panes = "A2"
        s.auto_filter.ref = s.dimensions
    for sh in wb.worksheets:
        for line in sh.iter_rows():
            for c in line:
                if c.data_type == "f":
                    c.data_type = "s"
    buf = io.BytesIO()
    wb.save(buf)
    corp = re.sub(r'[\\/:*?"<>|\s]+', "", full.get("corp") or "") or "보고서"
    fy = next((d["fy"][:4] for g in full["groups"] for d in g["docs"] if d["role"] == "cur" and d["fy"]), "")
    return buf.getvalue(), f"감사보고서검산_{corp}{('_' + fy) if fy else ''}.xlsx"


def criteria():
    return {
        "cols": ["무엇을 맞추나", "일치", "단수차이 · 확인할 것", "불일치"],
        "rows": [
            {"name": "합계검증 — 표 안", "what": "행 이름이 합계·총계·소계·○○계·순액인 줄 = 위(또는 아래) 항목 줄의 합. 열 머리가 합계·총계인 칸 = 앞(또는 뒤) 칸의 합. "
                                            "더하는 묶음은 여러 가지로 견줍니다 — 바로 위 항목, 앞 소계들, '금융부채 :' 같은 머리 줄 아래, '- '로 표시한 하위 항목 빼기, "
                                            "차감 항목(대손충당금·감가상각누계액·현재가치할인차금 등) 빼기, 순자산 표의 자산 − 부채, 매출원가 표의 기말재고·타계정대체 빼기, "
                                            "열 머리글 묶음(예: 지배기업 소유주지분 소계 + 비지배지분), 통화별 줄은 같은 통화끼리.",
             "ok": "묶음 하나라도 합이 같음", "mid": "가장 가까운 묶음과의 차이가 단수차이 기준 안", "bad": "어느 묶음과도 기준을 넘게 다름"},
            {"name": "합계검증 — 표 안 계산식", "what": "주석 표의 꼴을 읽어 셈을 맞춰 봅니다 — 변동표: 기말 = 기초 + 증감(가로·세로 — 적힌 부호대로, 처분·상각처럼 줄이는 이름은 빼기, 평가손익 열은 빼기(부채 변동표) 가운데 맞는 꼴), "
                                            "장부금액 = 취득원가(총액·액면금액) − 누계액·충당금·정부보조금·할인차금·기대신용손실, "
                                            "주식 수 산정표: 적수 = 주식수 × 일수, 유통보통주식수 = 주식수 × 일수 ÷ 기간일수, 가중평균유통보통주식수 = 적수 합계 ÷ 기간일수(K-IFRS 1033 문단 19·20), "
                                            "주당이익 = 보통주 이익 ÷ 가중평균유통보통주식수(K-IFRS 1033 문단 10), 유효세율 = 법인세비용 ÷ 법인세비용차감전순이익(K-IFRS 1012 문단 86). "
                                            "셈이 꼭 맞는 줄(열)이 하나라도 있는 표에만 씁니다 — 맞는 곳이 하나도 없으면 다른 꼴의 표로 보고 건너뜁니다. "
                                            "일수·가중치·주당 금액·행사가격·내용연수 열은 세로로 더하지 않습니다.",
             "ok": "같음 — 나눗셈은 반올림해 적힌 값과 1 미만, 주당이익은 1원 미만, 유효세율은 적힌 소수 자리의 반 단위 안",
             "mid": "변동표·장부금액은 단수차이 기준 안, 나눗셈은 2 미만, 주당이익은 2원 미만, 유효세율은 적힌 자리 한 단위 안", "bad": "기준을 넘게 다름"},
            {"name": "합계검증 — 재무제표 사이", "what": "재무상태표: 자산총계 = 유동 + 비유동(로마 숫자 구분이 셋 이상이면 그 합), 부채총계 = 유동 + 비유동, 부채와자본총계 = 부채 + 자본, 자산총계 = 부채와자본총계, 자본총계 = 지배기업 소유주지분 + 비지배지분, 구분 합계. "
                                                "손익계산서: 매출총이익 = 매출 − 매출원가, 영업이익 = 매출총이익 − 판관비(사이에 한 줄일 때), 당기순이익 = 법인세차감전 − 법인세비용, 총포괄이익 = 당기순이익 + 기타포괄손익. "
                                                "현금흐름표: 순증감 = 영업 + 투자 + 재무(+환율변동), 기말 = 기초 + 순증감, 기말 현금 = 재무상태표 현금및현금성자산. 자본변동표 기말 총계 = 재무상태표 자본총계.",
             "ok": "같음", "mid": "단수차이 기준 안", "bad": "기준을 넘게 다름"},
            {"name": "전기대사", "what": "올해 보고서의 전기 숫자 ↔ 작년 보고서의 당기 숫자. 재무상태표·손익계산서·현금흐름표는 행 이름(같은 이름은 나온 순서)으로, "
                                     "주석은 주석 제목(번호는 뺌)·표 설명·행 이름·열 이름이 같은 칸끼리 짝짓습니다. 표 설명이 해마다 다르면 행 이름이 6할 넘게 같은 표끼리만 짝짓습니다. "
                                     "칸의 기간은 열 머리의 당기·전기·제N기·날짜, 기간만 적힌 행('전기말'), 표 위 기간 줄, 표 설명 순으로 읽습니다. "
                                     "'당기와 전기 중 …' 설명 아래 머리글이 같은 표 둘은 한 표의 기초가 다른 표의 기말과 같을 때만 기초 쪽을 당기로 봅니다. "
                                     "설명 바로 아래 표 다음에 '전기'만 적힌 같은 머리글의 표가 오면(DART 공시 양식) 설명 아래 표를 당기로 봅니다.",
             "ok": "같음 (단위가 다르면 큰 단위로 견줘 반올림·끝자리 버림 차이까지, 부호 표시만 다르면 일치로 적고 설명에 남김)", "mid": "단수차이: 같은 단위에서 끝자리 1 차이 (반올림을 다시 함)",
             "bad": "짝은 맞는데 숫자가 다름 — 재작성·재분류라면 주석에 사유가 있어야 함"},
            {"name": "주석대사", "what": "재무제표 '주석' 칸에 번호가 적힌 줄의 당기·전기 금액을 그 번호 주석의 표들에서 찾습니다 (부호는 보지 않고, 단위는 바꿔서). "
                                     "주당이익 줄은 표 단위와 상관없이 원으로, 칸 안에 단위가 붙은 금액('4,018,032천원')도 찾습니다. "
                                     "번호가 없는 줄 가운데 주당이익·법인세·유형자산·무형자산·투자부동산·사용권자산·리스부채·충당부채·재고자산·매출채권·차입금·전환사채·현금·매출원가·판관비는 "
                                     "그 제목의 주석 표에서 같은 금액을 찾았을 때만 일치로 적습니다 (찾지 못해도 '못 찾음'으로 적지 않음 — 어느 주석인지 단정할 수 없어서).",
             "ok": "적힌 번호의 주석 표에 같은 금액 (단위가 다르면 큰 단위로 견줌)",
             "mid": "다른 주석에서 찾음: 적힌 번호가 아닌 주석에만 있음(번호가 밀렸을 수 있음, 100만 원 이상만 찾음) / "
                    "못 찾음: 어느 주석 표에도 없음(나눠 적었거나 합계 줄이 없을 수 있음 — 눈으로 확인)", "bad": "—"},
            {"name": "버전비교", "what": "두 파일(이 판·견줄 판)의 표를 순서와 이름으로 짝지은 뒤 칸마다, 문단은 글로 견줍니다.",
             "ok": "같음 (세지 않음)", "mid": "추가 · 수정 · 삭제 — 모두 보여 줌", "bad": "—"},
        ],
        "tol": "더한 값이 n개면 표시 단위로 (n+1)÷2까지는 단수차이로 봅니다 — 값 n개와 합계가 저마다 반 단위까지 반올림될 수 있어서입니다 (예: 다섯 개를 더한 합계는 3 단위까지).",
        "pairs": "같은 열쇠가 여러 칸이면 하나라도 같으면 일치, 양쪽 모두 한 칸일 때만 불일치로 봅니다. 짝이 없는 줄(이름이 바뀌었거나 새로 생긴 줄)과 짝이 여럿이라 고를 수 없는 칸은 세기만 합니다.",
        "read": "공시: 사업보고서에 붙은 감사보고서·연결감사보고서(사업보고서가 없으면 감사보고서 공시 본문)와 작년 것을 DART에서 한 번씩 받습니다 — 회사마다 3~5회 조회. "
                "PC판은 표 제목의 DART 링크를 만들려고 DART 공시 화면(dart.fss.or.kr)의 왼쪽 목차도 보고서마다 1~2번 읽습니다 — OpenAPI 조회가 아니어서 하루 조회 한도에 들지 않습니다. "
                "PC 파일: DART XML·HTML·ZIP(DART 원문 묶음)·DSD — 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다.",
        "skip": ["문단 글 속의 숫자 (예: '당기 중 ○○원을 차입하였습니다')",
                 "그림으로 넣은 표, PDF·한글·워드 파일",
                 "세율을 곱하는 법인세 계산 (법인세비용 조정표의 '적용세율로 계산한 법인세' 등) — 주당이익·주식 수·유효세율·변동표·장부금액은 '표 안 계산식'으로 봄",
                 "주석끼리의 대사 (예: 금융상품 범주별 표 ↔ 각 계정 주석)",
                 "재작성·오류수정 주석 표의 세로 합계 — 바뀐 줄만 적는 표라서 (가로 '수정 전 + 수정 = 수정 후'는 봄)",
                 "쪽이 넘어가며 나뉜 표의 첫 합계 — 앞 쪽 표의 줄이 함께 더해져 있어서",
                 "통화가 섞인 외화금액 열의 합계, 일시적차이 합계 아래의 이연법인세자산·부채 줄(세율을 곱한 금액)",
                 "사업보고서 본문의 '재무에 관한 사항' (감사보고서 원문만 읽음)",
                 "자본변동표 줄마다의 전기대사 (재무상태표 자본 항목 대사로 갈음)"],
        "tested": "규칙은 2026년 3월에 공시된 코스닥 상장사 감사보고서로 두 번 시험해 고쳤습니다 — 37건(합계검증 12,105곳), "
                  "그리고 다른 19개 회사의 올해 감사보고서 32건과 작년 것(합계검증 11,219곳, 전기대사 14,539칸). "
                  "표 안 계산식과 근거 잇기는 2026-12-16에 받아 둔 21개 회사 보고서 69건으로 다시 시험했습니다 — 계산식 8,749곳 가운데 불일치 23곳은 표를 눈으로 대조해 "
                  "모두 표에 적힌 숫자끼리 맞지 않는 곳이었고, 작년 보고서와 짝지은 칸이 1,672곳 늘었습니다.",
        "links": "펼친 표의 밑줄 칸을 누르면 그 칸의 근거가 나옵니다 — 그 칸을 맞춰 본 검사, 그 칸을 더한 합계·계산, 작년 보고서의 짝 칸(양쪽으로), "
                 "같은 금액이 있는 주석 칸(재무제표 금액 100만 원 이상, 같은 금액이 여덟 곳 넘으면 흔한 숫자로 보고 잇지 않음), 주식 수 산정표 합계 ↔ 주당이익 표, "
                 "당기 기초 ↔ 전기 기말. 고르면 그 표·칸으로 건너가고 '← 돌아가기'로 되돌아옵니다. 작년 보고서 안의 검산도 따라갈 수 있습니다. "
                 "올해 보고서에 중단영업 주석이 있으면 손익계산서 전기대사 불일치에 그 주석의 전기 표를 이어 둡니다 — 중단영업 손익은 비교 표시하는 전기에도 떼어 다시 적기 때문입니다(K-IFRS 1105 문단 34). "
                 "주석 표의 같은 이름 줄 합이 차이와 같은지는 적어 두지만, 그것이 차이의 원인이라고 단정하지는 않습니다. "
                 "PC판에서 DART 공시로 읽은 보고서는 펼친 표의 제목을 누르면 DART 화면에서 그 표가 든 목차(예: '(첨부)연결재무제표'·'주석')가 새 탭에 열리고, "
                 "보고 있던 칸의 숫자가 칠해집니다 — 같은 숫자가 그 목차 앞쪽에 또 있으면 바로 앞·뒤 칸 글을 붙여 그 칸만 칠하고, 그래도 안 되면 같은 표의 다른 칸을 칠합니다. "
                 "PC 파일로 넣은 보고서와 웹판에는 DART 링크가 없습니다 — 웹판의 중계 서버에서는 DART 공시 화면에 접속할 수 없어서입니다.",
    }


def route(method, path, q, body):
    if path == "/api/footing/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/footing/dart":
        cc = str(st.get("corp_code") or "")
        if not re.fullmatch(r"\d{8}", cc):
            raise ValueError("회사를 먼저 찾아 주세요.")
        return 200, from_dart(cc, st.get("year"), str(st.get("name") or "")), JSON, None
    if path == "/api/footing/file":
        return 200, from_files(st), JSON, None
    if path == "/api/footing/xlsx":
        data, name = xlsx(st.get("id"), st.get("marks") or {})
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
