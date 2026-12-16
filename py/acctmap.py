"""⑮ 계정 매핑 — 회사 시산표의 계정을 금융감독원 DART XBRL 표준계정·재무제표 표시 줄·감사 영역에 잇는다. PC·웹 모두.

넣은 시산표는 메모리에서만 읽고 저장하지 않는다 (PC는 이 PC 안 서버, 웹은 브라우저 안 파이썬 작업자). DART를 부르지 않는다 —
표준계정은 acctmap_std.py(OpenDART 'XBRL택사노미재무제표양식'을 tests/make_acctmap_std.py로 받아 둔 것)를 쓴다.

맞추는 순서 (기준표 ORDER와 같은 글):
  1 직접 고른 것  2 이름 규칙(RULES)  3 표준계정 이름과 같음  4 차감 계정은 본 계정을 따라감  5 단기·장기를 붙인 표준계정 이름
  6 비슷한 이름(규칙 이름이 앞·뒤에 있음)  7 시산표 묶음 제목(매출·판관비·영업외수익…)으로 정해지는 줄  8 못 맞춤
후보 줄이 둘 이상이면 고르게 둔다 (미루어 정하지 않는다). 시산표에 묶음 제목(유동자산·판매비와관리비 등)이 있으면 그 제목에 맞는 후보만 남긴다.
시산표 열 읽기(합계잔액시산표 포함)는 ⑭ jet.tb_cols를, 조서 엑셀은 xlw를 쓴다.
"""
import datetime as dt
import itertools
import json
import re
import time
from collections import Counter, OrderedDict
from urllib.parse import quote

import acctmap_std as STD
import jet
import xlw

JSON = jet.JSON
XLSX = jet.XLSX
CHECKED = "2026-12-11"
KEEP = 2
TOL = 1.0
DEFAULTS = dict(sign="", nature="fn", minbal=1, cn="", fin="", sheet="")
GUIDE = "https://opendart.fss.or.kr/guide/detail.do?apiGrpCd=DS003&apiId=2020001"
_FILES = OrderedDict()
_LAST = OrderedDict()


def _lk(s):
    """표준계정·계정 이름 열쇠 — 띄어쓰기만 빼고 괄호는 둔다."""
    return re.sub(r"\s+", "", str(s or "")).lower()


class Item:
    __slots__ = ("sj", "n", "id", "label", "line", "kind", "ref", "key", "lk", "nm")

    def __init__(self, sj, n, aid, label, line, kind, ri):
        self.sj, self.n, self.id, self.label, self.line, self.kind = sj, int(n), aid, label, line, kind
        self.ref = STD.REFS[int(ri)]
        self.key = f"{sj}#{n}"
        self.lk = _lk(label)
        self.nm = jet._norm(label)


ITEMS = [Item(*ln.split("|")) for ln in STD.DATA.strip().splitlines()]
BYKEY = {it.key: it for it in ITEMS}
SEQ, POS = {}, {}
for _it in ITEMS:
    POS[_it.key] = len(SEQ.setdefault(_it.sj, []))
    SEQ[_it.sj].append(_it)

LINES = OrderedDict([
    ("A01", ("현금및현금성자산", "BS", 1, "CASH", "BS2#3")),
    ("A02", ("단기금융상품", "BS", 1, "CASH", "BS2#7")),
    ("A03", ("매출채권및기타유동채권", "BS", 1, "OREC", "BS2#8")),
    ("A04", ("유동계약자산", "BS", 1, "REV", "BS2#40")),
    ("A05", ("기타유동금융자산", "BS", 1, "FIN", "BS2#71")),
    ("A06", ("당기법인세자산", "BS", 1, "TAX", "BS2#43")),
    ("A07", ("재고자산", "BS", 1, "INV", "BS2#44")),
    ("A08", ("기타유동자산", "BS", 1, "OTHER", "BS2#87")),
    ("A09", ("매각예정비유동자산", "BS", 1, "OTHER", "BS2#92")),
    ("A10", ("장기금융상품", "BS", 1, "CASH", "BS2#94")),
    ("A11", ("장기매출채권및기타비유동채권", "BS", 1, "OREC", "BS2#95")),
    ("A12", ("기타비유동금융자산", "BS", 1, "FIN", "BS2#300")),
    ("A13", ("종속기업·관계기업투자", "BS", 1, "FIN", "BS2#313")),
    ("A14", ("유형자산", "BS", 1, "FA", "BS2#143")),
    ("A15", ("사용권자산", "BS", 1, "LEASE", "BS2#187")),
    ("A16", ("투자부동산", "BS", 1, "FA", "BS2#219")),
    ("A17", ("무형자산", "BS", 1, "FA", "BS2#225")),
    ("A18", ("이연법인세자산", "BS", 1, "TAX", "BS2#322")),
    ("A19", ("비유동계약자산", "BS", 1, "REV", "BS2#138")),
    ("A20", ("기타비유동자산", "BS", 1, "OTHER", "BS2#324")),
    ("L01", ("매입채무및기타유동채무", "BS", -1, "PAY", "BS2#328")),
    ("L02", ("유동계약부채", "BS", -1, "REV", "BS2#331")),
    ("L03", ("단기차입금", "BS", -1, "DEBT", "BS2#348")),
    ("L04", ("유동성장기부채", "BS", -1, "DEBT", "BS2#349")),
    ("L05", ("유동성 전환사채 등", "BS", -1, "HYB", "BS2#352")),
    ("L06", ("기타유동금융부채", "BS", -1, "FIN", "BS2#361")),
    ("L07", ("유동리스부채", "BS", -1, "LEASE", "BS2#357")),
    ("L08", ("당기법인세부채", "BS", -1, "TAX", "BS2#360")),
    ("L09", ("유동충당부채", "BS", -1, "PROV", "BS2#370")),
    ("L10", ("기타유동부채", "BS", -1, "OTHER", "BS2#383")),
    ("L11", ("매각예정부채", "BS", -1, "OTHER", "BS2#382")),
    ("L12", ("장기매입채무및기타비유동채무", "BS", -1, "PAY", "BS2#386")),
    ("L13", ("비유동계약부채", "BS", -1, "REV", "BS2#390")),
    ("L14", ("장기차입금", "BS", -1, "DEBT", "BS2#412")),
    ("L15", ("사채", "BS", -1, "DEBT", "BS2#414")),
    ("L16", ("전환사채 등", "BS", -1, "HYB", "BS2#418")),
    ("L17", ("비유동리스부채", "BS", -1, "LEASE", "BS2#437")),
    ("L18", ("기타비유동금융부채", "BS", -1, "FIN", "BS2#439")),
    ("L19", ("비유동충당부채", "BS", -1, "PROV", "BS2#447")),
    ("L20", ("순확정급여부채", "BS", -1, "PAYROLL", "BS2#459")),
    ("L21", ("기타비유동부채", "BS", -1, "OTHER", "BS2#465")),
    ("L22", ("이연법인세부채", "BS", -1, "TAX", "BS2#464")),
    ("E01", ("자본금", "BS", -1, "EQ", "BS2#469")),
    ("E02", ("자본잉여금", "BS", -1, "EQ", "BS2#472")),
    ("E03", ("기타자본구성요소", "BS", -1, "EQ", "BS2#480")),
    ("E04", ("기타포괄손익누계액", "BS", -1, "EQ", "BS2#490")),
    ("E05", ("이익잉여금", "BS", -1, "EQ", "BS2#510")),
    ("R01", ("매출액", "IS", -1, "REV", "IS2#1")),
    ("C01", ("매출원가", "IS", 1, "INV", "IS2#37")),
    ("S01", ("판매비와관리비", "IS", 1, "OPEX", "IS2#71")),
    ("N01", ("영업비용", "IS", 1, "OPEX", "IS4#37")),
    ("O01", ("기타수익", "IS", -1, "NONOP", "IS2#161")),
    ("O02", ("기타비용", "IS", 1, "NONOP", "IS2#235")),
    ("F01", ("금융수익", "IS", -1, "NONOP", "IS2#293")),
    ("F02", ("금융원가", "IS", 1, "NONOP", "IS2#318")),
    ("T01", ("법인세비용", "IS", 1, "TAX", "IS2#348")),
    ("M01", ("제조원가", "MC", 1, "INV", "")),
])
LINE_NOTE = {
    "A03": "매출채권·미수금·미수수익·대여금·보증금·금융리스채권 (DART 양식 '매출채권 및 기타유동채권' 묶음에서 아래 줄로 옮긴 것을 뺌)",
    "A04": "미청구공사도 이 줄로 — DART 양식은 미청구공사를 매출채권 묶음에 두나 K-IFRS 1115 문단 105는 계약자산을 따로 표시함 (내 해석)",
    "A06": "DART 양식은 매출채권 묶음에 두나 K-IFRS 1001 문단 54는 당기법인세 자산을 따로 표시할 항목으로 듦 (내 해석)",
    "A08": "선급금·선급비용·부가가치세대급금·선급공사원가도 이 줄로 — DART 양식은 매출채권 묶음에 두나 돈으로 받을 채권이 아니라서 (내 해석)",
    "L10": "예수금·선수금·선수수익·이연수익도 이 줄로 — DART 양식은 '매입채무 및 기타유동채무' 묶음에 두나 돈으로 갚을 채무가 아니라서 (내 해석)",
    "L21": "장기예수금·장기선수금·장기선수수익·장기이연수익도 이 줄로 (L10과 같은 까닭 — 내 해석)",
    "L05": "유동성전환사채·유동성신주인수권부사채·유동성교환사채·유동성전환상환우선주부채",
    "L16": "전환사채·신주인수권부사채·교환사채·전환상환우선주부채와 그 상환할증금·전환권조정·할인(할증)발행차금",
    "N01": "손익 양식에서 '성격별'을 고르면 매출원가·판매비와관리비를 이 한 줄로 합침",
    "M01": "DART 양식에 없음 — 재료비·노무비·제조경비처럼 재고자산·매출원가로 넘어가기 전 계정. 손익 합계에 넣지 않고 따로 보임",
}
CUR = {k for k in LINES if k[0] in "AL" and int(k[1:]) <= (9 if k[0] == "A" else 11)}
NON = {k for k in LINES if k[0] in "AL"} - CUR

AREAS = OrderedDict([
    ("CASH", "현금·금융상품"), ("REV", "매출·매출채권"), ("OREC", "기타채권"), ("INV", "재고자산·매출원가"),
    ("FIN", "금융자산·파생상품·투자주식"), ("FA", "유형·무형자산·투자부동산"), ("LEASE", "리스"), ("PAY", "매입채무·기타채무"),
    ("DEBT", "차입금·사채"), ("HYB", "복합금융상품"), ("PROV", "충당부채"), ("PAYROLL", "인건비·퇴직급여"), ("TAX", "법인세"),
    ("EQ", "자본"), ("OPEX", "판매비와관리비"), ("NONOP", "기타손익·금융손익"), ("OTHER", "기타 자산·부채"),
])
_AREA_RANGES = [
    ("BS2", 9, 10, "REV"), ("BS2", 11, 12, "LEASE"), ("BS2", 17, 22, "REV"), ("BS2", 32, 33, "REV"), ("BS2", 96, 98, "REV"),
    ("BS2", 99, 101, "LEASE"), ("BS2", 108, 116, "REV"), ("BS2", 183, 186, "LEASE"), ("BS2", 311, 312, "PAYROLL"), ("BS2", 333, 333, "EQ"),
    ("BS2", 341, 343, "REV"), ("BS2", 346, 346, "REV"), ("BS2", 403, 406, "REV"), ("BS2", 409, 409, "REV"), ("BS2", 476, 478, "HYB"),
    ("IS2", 72, 76, "PAYROLL"), ("IS2", 78, 79, "FA"), ("IS2", 80, 80, "REV"), ("IS2", 102, 102, "REV"), ("IS2", 109, 109, "PAYROLL"),
    ("IS2", 119, 119, "FA"), ("IS2", 144, 144, "PAYROLL"), ("IS2", 152, 152, "PAYROLL"), ("IS2", 162, 162, "FIN"), ("IS2", 163, 166, "FA"),
    ("IS2", 167, 179, "FIN"), ("IS2", 180, 180, "REV"), ("IS2", 181, 181, "INV"), ("IS2", 187, 191, "FIN"), ("IS2", 201, 201, "INV"),
    ("IS2", 202, 202, "OREC"), ("IS2", 203, 203, "TAX"), ("IS2", 207, 207, "DEBT"), ("IS2", 218, 218, "PAYROLL"), ("IS2", 219, 223, "FIN"),
    ("IS2", 236, 236, "FIN"), ("IS2", 237, 240, "FA"), ("IS2", 241, 248, "FIN"), ("IS2", 249, 251, "FA"), ("IS2", 252, 253, "FIN"),
    ("IS2", 254, 254, "REV"), ("IS2", 258, 262, "FIN"), ("IS2", 274, 274, "INV"), ("IS2", 275, 275, "OREC"), ("IS2", 276, 276, "DEBT"),
    ("IS2", 278, 282, "FIN"), ("IS2", 294, 294, "CASH"), ("IS2", 295, 306, "FIN"), ("IS2", 307, 307, "FIN"), ("IS2", 308, 308, "DEBT"),
    ("IS2", 311, 312, "DEBT"), ("IS2", 313, 317, "FIN"), ("IS2", 319, 321, "DEBT"), ("IS2", 323, 330, "FIN"), ("IS2", 331, 331, "REV"),
    ("IS2", 332, 334, "DEBT"), ("IS2", 337, 340, "FIN"), ("IS4", 41, 52, "PAYROLL"),
]
ITEM_AREA = {f"{sj}#{n}": ar for sj, a, b, ar in _AREA_RANGES for n in range(a, b + 1)}

HEAD = {
    "자산": ("A", ""), "유동자산": ("AC", ""), "당좌자산": ("AC", "A01 A02 A03 A04 A05 A06 A08 A09"), "재고자산": ("AC", "A07"),
    "비유동자산": ("AN", ""), "고정자산": ("AN", ""), "투자자산": ("AN", "A10 A11 A12 A13 A16 A20"), "유형자산": ("AN", "A14 A15"),
    "무형자산": ("AN", "A17"), "기타비유동자산": ("AN", "A11 A12 A18 A19 A20"),
    "부채": ("L", ""), "유동부채": ("LC", ""), "비유동부채": ("LN", ""), "고정부채": ("LN", ""),
    "자본": ("E", ""), "자본금": ("E", "E01"), "자본잉여금": ("E", "E02"), "자본조정": ("E", "E03"), "기타자본구성요소": ("E", "E03"),
    "기타포괄손익누계액": ("E", "E04"), "이익잉여금": ("E", "E05"), "결손금": ("E", "E05"), "이익잉여금결손금": ("E", "E05"),
    "매출": ("R", ""), "매출액": ("R", ""), "영업수익": ("R", ""), "수익매출액": ("R", ""),
    "매출원가": ("C", ""), "공사원가": ("C", ""), "도급원가": ("C", ""), "분양원가": ("C", ""), "용역원가": ("C", ""),
    "판매비와관리비": ("S", ""), "판매비및관리비": ("S", ""), "판매비와일반관리비": ("S", ""), "판매관리비": ("S", ""), "판관비": ("S", ""),
    "영업외수익": ("OI", ""), "기타수익": ("OI", "O01"), "기타이익": ("OI", "O01"), "금융수익": ("OI", "F01"),
    "영업외비용": ("OE", ""), "기타비용": ("OE", "O02"), "기타손실": ("OE", "O02"), "금융비용": ("OE", "F02"), "금융원가": ("OE", "F02"),
    "법인세등": ("T", ""), "법인세비용": ("T", ""), "법인세비용등": ("T", ""),
    "제조원가": ("M", ""), "제조원가명세서": ("M", ""), "재료비": ("M", ""), "노무비": ("M", ""), "제조경비": ("M", ""), "경비": ("=", ""),
}
STRONG = {"유동자산", "당좌자산", "비유동자산", "고정자산", "유동부채", "비유동부채", "고정부채", "판매비와관리비", "판매비및관리비",
          "판매비와일반관리비", "영업외수익", "영업외비용", "제조원가명세서"}
SEC_NAME = {"A": "자산", "AC": "유동자산", "AN": "비유동자산", "L": "부채", "LC": "유동부채", "LN": "비유동부채", "E": "자본",
            "R": "매출", "C": "매출원가", "S": "판매비와관리비", "OI": "영업외수익", "OE": "영업외비용", "T": "법인세", "M": "제조원가"}
SEC_STMT = {"A": "BS", "AC": "BS", "AN": "BS", "L": "BS", "LC": "BS", "LN": "BS", "E": "BS"}
_ACUR = [f"A{i:02d}" for i in range(1, 10)]
_ANON = [f"A{i:02d}" for i in range(10, 21)]
_LCUR = [f"L{i:02d}" for i in range(1, 12)]
_LNON = [f"L{i:02d}" for i in range(12, 23)]
COMPAT = {"A": _ACUR + _ANON, "AC": _ACUR, "AN": _ANON, "L": _LCUR + _LNON, "LC": _LCUR, "LN": _LNON, "E": [f"E0{i}" for i in range(1, 6)],
          "R": ["R01"], "C": ["C01"], "S": ["S01"], "OI": ["O01", "F01"], "OE": ["O02", "F02"], "T": ["T01"], "M": ["M01"]}
RESID = {"R": "R01", "C": "C01", "S": "S01", "OI": "O01", "OE": "O02", "T": "T01", "M": "M01"}
SOFT = {"M": {"S01", "C01", "N01"}, "C": {"S01", "N01"}}
DERIVED = {"매출총이익", "매출총손실", "매출총이익손실", "영업이익", "영업손실", "영업이익손실", "법인세비용차감전순이익",
           "법인세비용차감전순손실", "법인세비용차감전순이익손실", "법인세차감전순이익", "법인세차감전이익", "경상이익", "당기순이익",
           "당기순손실", "당기순이익손실", "자산총계", "부채총계", "자본총계", "부채와자본총계", "부채및자본총계", "자본과부채총계",
           "당기제품제조원가", "당기총제조비용", "당기총제조원가"}
_NUM = re.compile(r"^\s*(?:(?:[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]{1,3}|[IVX]{1,4}|\d{1,2}|[가나다라마바사아자차카타파하])\s*[.)．、]|"
                  r"\(\s*(?:\d{1,2}|[가나다라마바사아자차카타파하])\s*\))\s*")
_BRK = "<[【〈《«＜〔"

CONTRA = OrderedDict([
    ("재고자산평가충당금", ("A", "c")), ("대손충당금", ("A", "c")), ("손실충당금", ("A", "c")), ("감가상각누계액", ("A", "c")),
    ("상각누계액", ("A", "c")), ("손상차손누계액", ("A", "c")), ("정부보조금", ("A", "c")), ("국고보조금", ("A", "c")),
    ("평가충당금", ("A", "c")), ("현재가치할인차금", ("B", "c")), ("할인발행차금", ("L", "c")), ("할증발행차금", ("L", "")),
    ("상환할증금", ("L", "")), ("전환권조정", ("L", "c")), ("신주인수권조정", ("L", "c")), ("교환권조정", ("L", "c")),
])
CHILD = {"재고자산평가충당금": "평가충당금", "손실충당금": "대손충당금", "상각누계액": "감가상각누계액", "국고보조금": "정부보조금"}
CONTRA_ORDER = sorted(CONTRA, key=len, reverse=True)
_PPE, _RECV, _BOND = ("A14", "A15", "A16", "A17"), ("A03", "A04", "A05", "A11", "A12", "A19"), ("L04", "L05", "L15", "L16")
PARENT = {
    "감가상각누계액": _PPE, "상각누계액": _PPE, "손상차손누계액": ("A13",) + _PPE, "대손충당금": _RECV, "손실충당금": _RECV,
    "재고자산평가충당금": ("A07",), "할인발행차금": _BOND, "할증발행차금": _BOND, "상환할증금": _BOND, "전환권조정": _BOND,
    "신주인수권조정": _BOND, "교환권조정": _BOND,
}


def _R(names, cur, non="", area="", flag="", why=""):
    return (names, cur, non, area, flag, why)


_WHY_TEMP = "가계정 — 기말에 남은 잔액은 성격대로 정리됐는지 확인"
_WHY_HYB = "조기상환청구권을 보고기간 말부터 12개월 안에 쓸 수 있으면 유동부채 (K-IFRS 1001 문단 69) — 계약 조건을 보고 고르세요"
_WHY_FIN = "기타손익에 넣을지 금융손익에 넣을지는 회사 방침 — 한 번 고르면 같은 무리에 모두 씀"
RULES = [
    _R("현금,소액현금,시재금,시재현금,현금시재", "BS2:현금", why="보유 현금 (K-IFRS 1007 문단 6)"),
    _R("보통예금,당좌예금,제예금,외화예금,외화보통예금,외화당좌예금,기업자유예금,저축예금,자유저축예금,요구불예금,mmda",
       "BS2:현금", why="요구불예금은 현금 (K-IFRS 1007 문단 6)"),
    _R("현금및현금성자산", "BS2:현금및현금성자산"),
    _R("현금성자산,현금등가물", "BS2:현금성자산"),
    _R("단기금융상품,단기예금,단기정기예금", "BS2:단기금융상품"),
    _R("정기예금,정기적금,금융상품,양도성예금증서,cd,환매조건부채권,rp,cma,mmf,기타금융상품,예치금",
       "BS2:단기금융상품 | BS2:현금성자산", "BS2:장기금융상품",
       why="취득일부터 만기가 3개월 이내면 현금성자산 (K-IFRS 1007 문단 7) — 이름으로는 가릴 수 없음"),
    _R("장기금융상품,장기성예금,장기예금,장기정기예금,장기정기적금", "BS2:장기금융상품"),
    _R("특정예금,사용제한예금,사용제한금융상품,당좌개설보증금,질권설정예금", "BS2:단기금융상품", "BS2:장기금융상품", why="사용이 제한된 예금"),
    _R("외상매출금,매출채권,받을어음,외화외상매출금,외화매출채권,매출채권외상,외상매출금국내,외상매출금수출", "BS2:매출채권", "BS2:장기매출채권", "REV"),
    _R("장기매출채권,장기외상매출금,장기받을어음", "BS2:장기매출채권", area="REV"),
    _R("공사미수금", "BS2:공사미수금", "BS2:장기공사미수금", "REV"),
    _R("분양미수금", "BS2:분양미수금", "BS2:장기분양미수금", "REV"),
    _R("미수금,단기미수금,미수채권,카드미수금", "BS2:단기미수금", "BS2:장기미수금", "OREC"),
    _R("장기미수금", "BS2:장기미수금", area="OREC"),
    _R("미수수익,단기미수수익,미수이자", "BS2:단기미수수익", "BS2:장기미수수익", "OREC"),
    _R("단기대여금,주임종단기대여금,주주임원종업원단기대여금", "BS2:단기대여금", area="OREC"),
    _R("대여금,종업원대여금,직원대여금,임직원대여금,관계회사대여금,특수관계자대여금", "BS2:단기대여금", "BS2:장기대여금", "OREC"),
    _R("장기대여금,주임종장기대여금,주주임원종업원장기대여금", "BS2:장기대여금", area="OREC"),
    _R("보증금,영업보증금,기타보증금,하자보증금,입찰보증금,계약보증금,회원보증금", "BS2:단기보증금자산", "BS2:장기보증금자산", "OREC"),
    _R("임차보증금,전세권,전세보증금", "BS2:단기임차보증금", "BS2:장기임차보증금", "OREC"),
    _R("금융리스채권,리스채권", "BS2:단기금융리스채권", "BS2:장기금융리스채권", "LEASE"),
    _R("미청구공사", "BS2:단기미청구공사", "BS2:장기미청구공사", "REV"),
    _R("계약자산", "BS2:유동계약자산", "BS2:비유동계약자산", "REV"),
    _R("선급금,외화선급금", "BS2:단기선급금", "BS2:장기선급금", "OTHER"),
    _R("선급비용", "BS2:단기선급비용", "BS2:장기선급비용", "OTHER"),
    _R("부가세대급금,부가가치세대급금,부가세선급금", "BS2:부가가치세대급금", area="OTHER"),
    _R("선급공사원가", "BS2:단기선급공사원가", area="REV"),
    _R("선납세금,선급법인세,당기법인세자산,미수법인세환급액", "BS2:당기법인세자산", area="TAX"),
    _R("가지급금,가지급", "BS2:기타유동자산", area="OTHER", flag="t", why=_WHY_TEMP),
    _R("현금과부족,미결산,미결산계정,가계정,미정산", "BS2:기타유동자산", area="OTHER", flag="te", why=_WHY_TEMP),
    _R("가수금", "BS2:기타유동부채", area="OTHER", flag="t", why=_WHY_TEMP),
    _R("미착상품,미착원재료", "BS2:미착품", area="INV"),
    _R("기타재고자산", "BS2:기타재고", area="INV"),
    _R("단기매매증권,단기매매금융자산,당기손익인식금융자산,당기손익공정가치측정금융자산,당기손익공정가치금융자산,단기투자자산,유가증권",
       "BS2:유동 당기손익-공정가치 의무 측정 금융자산", "BS2:비유동 당기손익-공정가치 의무 측정 금융자산", "FIN"),
    _R("매도가능증권,매도가능금융자산", "BS2:유동 기타포괄손익-공정가치 측정 금융자산 | BS2:유동 당기손익-공정가치 의무 측정 금융자산",
       "BS2:비유동 기타포괄손익-공정가치 측정 금융자산 | BS2:비유동 당기손익-공정가치 의무 측정 금융자산", "FIN",
       why="K-IFRS 1109에는 매도가능 분류가 없음 — 기타포괄손익-공정가치 지정인지 당기손익-공정가치인지 회사 분류를 확인"),
    _R("만기보유증권,상각후원가측정금융자산,상각후원가금융자산", "BS2:유동 상각후원가 측정 금융자산", "BS2:비유동 상각후원가 측정 금융자산", "FIN"),
    _R("기타포괄손익공정가치측정금융자산,기타포괄손익공정가치금융자산", "BS2:유동 기타포괄손익-공정가치 측정 금융자산",
       "BS2:비유동 기타포괄손익-공정가치 측정 금융자산", "FIN"),
    _R("장기투자증권,투자유가증권,장기매도가능증권", "BS2:비유동 기타포괄손익-공정가치 측정 금융자산 | "
       "BS2:비유동 당기손익-공정가치 의무 측정 금융자산 | BS2:비유동 상각후원가 측정 금융자산", area="FIN"),
    _R("파생상품자산,파생금융자산,통화선도자산", "BS2:유동파생상품자산", "BS2:비유동파생상품자산", "FIN"),
    _R("기타금융자산", "BS2:기타유동금융자산", "BS2:기타비유동금융자산", "FIN"),
    _R("지분법적용투자주식,지분법투자주식,지분법적용투자지분", "BS2:지분법적용 투자지분", area="FIN"),
    _R("관계기업투자,관계기업투자주식,관계회사투자주식", "BS2:관계기업에 대한 투자자산", area="FIN"),
    _R("종속기업투자,종속기업투자주식,종속회사투자주식", "BS2:종속기업에 대한 투자자산", area="FIN"),
    _R("공동기업투자,공동기업투자주식", "BS2:조인트벤처에 대한 투자자산", area="FIN"),
    _R("퇴직연금운용자산,퇴직급여운용자산,퇴직신탁", "BS2:퇴직급여운용자산/퇴직연금운용자산@L20", area="PAYROLL", flag="x",
       why="사외적립자산은 확정급여채무에서 빼 순확정급여부채로 표시 (K-IFRS 1019 문단 63) — 시산표가 자산 쪽에 두어도 이 줄로 모음"),
    _R("퇴직보험예치금", "BS2:퇴직보험예치금@L20", area="PAYROLL", flag="x",
       why="사외적립자산은 확정급여채무에서 빼 순확정급여부채로 표시 (K-IFRS 1019 문단 63) — 시산표가 자산 쪽에 두어도 이 줄로 모음"),
    _R("비품,집기비품,공기구비품,사무비품", "BS2:사무용비품 | BS2:집기", area="FA"),
    _R("공구기구,공구,공기구", "BS2:공구와기구", area="FA"),
    _R("금형", "BS2:공구와기구 | BS2:기타유형자산", area="FA"),
    _R("시설장치,시설비,인테리어,인테리어시설", "BS2:시설물 | BS2:건물부대설비", area="FA"),
    _R("전산장비,전산설비,전산기기,전산비품,컴퓨터", "BS2:전산장비/전산설비", area="FA"),
    _R("차량", "BS2:차량운반구", area="FA"),
    _R("건설중인유형자산", "BS2:건설중인자산", area="FA"),
    _R("사용권자산", "BS2:사용권자산", area="LEASE"),
    _R("개발비", "BS2:영업권 이외의 무형자산 | BS2:개발 중인 무형자산", area="FA"),
    _R("소프트웨어", "BS2:컴퓨터소프트웨어", area="FA"),
    _R("산업재산권,특허권,상표권,디자인권,저작권", "BS2:저작권, 특허권, 기타 산업재산권, 용역운영권", area="FA"),
    _R("회원권,골프회원권,콘도회원권,시설이용권", "BS2:기타무형자산 | BS2:기타비유동자산", area="FA"),
    _R("무형자산", "BS2:영업권 이외의 무형자산", area="FA"),
    _R("라이선스,라이센스", "BS2:라이선스와 프랜차이즈", area="FA"),
    _R("외상매입금,매입채무,지급어음,외화외상매입금", "BS2:단기매입채무", "BS2:장기매입채무", "PAY"),
    _R("미지급금,카드미지급금,법인카드미지급금,미지급금카드", "BS2:단기미지급금", "BS2:장기미지급금", "PAY"),
    _R("미지급비용", "BS2:단기미지급비용", "BS2:장기미지급비용", "PAY"),
    _R("미지급급여,미지급상여,미지급연차수당", "BS2:단기미지급비용", "BS2:장기미지급비용", "PAYROLL"),
    _R("미지급이자,미지급이자비용", "BS2:단기미지급비용", "BS2:장기미지급비용", "DEBT"),
    _R("임대보증금,받은보증금,보증금예수", "BS2:단기임대보증금", "BS2:장기임대보증금", "OTHER"),
    _R("예수보증금", "BS2:단기예수보증금", "BS2:장기예수보증금", "OTHER"),
    _R("예수금,소득세예수금,원천세예수금,사회보험예수금,4대보험예수금", "BS2:단기예수금", "BS2:장기예수금", "PAYROLL"),
    _R("부가세예수금,부가가치세예수금", "BS2:부가가치세예수금", area="OTHER"),
    _R("선수금,외화선수금", "BS2:단기선수금", "BS2:장기선수금", "REV"),
    _R("선수수익", "BS2:단기선수수익", "BS2:장기선수수익", "REV"),
    _R("계약부채", "BS2:유동계약부채", "BS2:비유동계약부채", "REV"),
    _R("초과청구공사", "BS2:단기초과청구공사", "BS2:장기초과청구공사", "REV"),
    _R("공사선수금", "BS2:공사선수금", "BS2:장기공사선수금", "REV"),
    _R("이연수익,이연정부보조금,정부보조금이연수익", "BS2:단기이연수익", "BS2:장기이연수익", "OTHER"),
    _R("단기차입금,당좌차월,외화단기차입금,단기외화차입금,운전자금대출", "BS2:단기차입금", area="DEBT"),
    _R("유동성장기부채,유동성장기차입금,유동성장기외화차입금", "BS2:유동성장기차입금", area="DEBT"),
    _R("장기차입금,외화장기차입금,장기외화차입금,시설자금대출", "BS2:장기차입금", area="DEBT"),
    _R("사채,회사채,공모사채,사모사채", "BS2:사채", area="DEBT"),
    _R("전환사채,사모전환사채", "BS2:유동성전환사채", "BS2:전환사채", "HYB", flag="n", why=_WHY_HYB),
    _R("신주인수권부사채", "BS2:유동성신주인수권부사채", "BS2:신주인수권부사채", "HYB", flag="n", why=_WHY_HYB),
    _R("교환사채", "BS2:유동성교환사채", "BS2:교환사채", "HYB", flag="n", why=_WHY_HYB),
    _R("상환전환우선주부채,전환상환우선주부채,상환우선주부채,상환전환우선주,전환우선주부채,rcps", "BS2:유동성전환상환우선주부채",
       "BS2:전환상환우선주부채", "HYB", flag="n", why=_WHY_HYB),
    _R("전환권부채,신주인수권부채,교환권부채,전환권파생상품부채,전환권파생부채", "BS2:유동파생상품부채", "BS2:비유동파생상품부채", "HYB",
       flag="n", why=_WHY_HYB),
    _R("파생상품부채,파생금융부채,통화선도부채", "BS2:유동파생상품부채", "BS2:비유동파생상품부채", "FIN"),
    _R("기타금융부채", "BS2:기타유동금융부채", "BS2:기타비유동금융부채", "FIN"),
    _R("리스부채,금융리스부채", "BS2:유동리스부채", "BS2:비유동리스부채", "LEASE"),
    _R("유동성리스부채", "BS2:유동리스부채", area="LEASE"),
    _R("장기리스부채", "BS2:비유동리스부채", area="LEASE"),
    _R("미지급법인세등,미지급법인세비용", "BS2:미지급법인세", area="TAX"),
    _R("충당부채", "BS2:유동충당부채", "BS2:비유동충당부채", "PROV"),
    _R("기타충당부채", "BS2:그 밖의 기타단기충당부채", "BS2:그 밖의 기타장기충당부채", "PROV"),
    _R("판매보증충당부채", "BS2:유동판매보증충당부채", "BS2:비유동판매보증충당부채", "PROV"),
    _R("하자보수충당부채", "BS2:유동하자보수충당부채", "BS2:비유동하자보수충당부채", "PROV"),
    _R("반품충당부채", "BS2:유동반품충당부채", "BS2:비유동반품충당부채", "PROV"),
    _R("공사손실충당부채", "BS2:유동공사손실충당부채", "BS2:비유동공사손실충당부채", "PROV"),
    _R("제품보증충당부채", "BS2:단기제품보증충당부채", "BS2:장기제품보증충당부채", "PROV"),
    _R("구조조정충당부채", "BS2:단기구조조정충당부채", "BS2:장기구조조정충당부채", "PROV"),
    _R("소송충당부채,법적소송충당부채", "BS2:단기법적소송충당부채", "BS2:장기법적소송충당부채", "PROV"),
    _R("손실부담계약충당부채", "BS2:단기손실부담계약충당부채", "BS2:장기손실부담계약충당부채", "PROV"),
    _R("복구충당부채,원상복구충당부채", "BS2:단기 사후처리, 복구, 정화 비용을 위한 충당부채",
       "BS2:장기 사후처리, 복구, 정화 비용을 위한 충당부채", "PROV"),
    _R("연차충당부채,연차수당충당부채,종업원급여충당부채,장기근속충당부채,장기종업원급여충당부채", "BS2:유동종업원급여충당부채",
       "BS2:비유동종업원급여충당부채", "PAYROLL"),
    _R("퇴직급여충당부채,퇴직급여충당금,확정급여채무", "BS2:확정급여채무의현재가치", area="PAYROLL"),
    _R("퇴직급여부채,순확정급여부채,확정급여부채", "BS2:퇴직급여부채", area="PAYROLL"),
    _R("사외적립자산", "BS2:사외적립자산의공정가치", area="PAYROLL", flag="x"),
    _R("주식선택권,주식매수선택권", "BS2:주식선택권", area="EQ"),
    _R("전환권대가", "BS2:전환권대가", area="HYB"),
    _R("신주인수권대가", "BS2:신주인수권대가", area="HYB"),
    _R("교환권대가", "BS2:교환권대가", area="HYB"),
    _R("자본조정,기타자본조정", "BS2:기타자본조정", area="EQ"),
    _R("매도가능증권평가이익,매도가능금융자산평가이익", "BS2:매도가능금융자산평가이익", area="EQ"),
    _R("매도가능증권평가손실,매도가능금융자산평가손실", "BS2:매도가능금융자산평가손실", area="EQ"),
    _R("기타포괄손익공정가치측정금융자산평가이익,금융자산평가이익적립금", "BS2:기타포괄손익-공정가치 측정 금융자산 평가이익 적립금", area="EQ"),
    _R("기타포괄손익공정가치측정금융자산평가손실,금융자산평가손실적립금", "BS2:기타포괄손익-공정가치 측정 금융자산 평가손실 적립금", area="EQ"),
    _R("지분법자본변동,부의지분법자본변동,지분법기타포괄손익", "BS2:지분법기타포괄손익변동", area="EQ"),
    _R("재측정요소,확정급여제도의재측정요소,확정급여제도재측정요소,보험수리적손익", "BS2:확정급여제도의 재측정손익", area="EQ"),
    _R("기업합리화적립금,재무구조개선적립금", "BS2:기타법정적립금", area="EQ"),
    _R("사업확장적립금,감채적립금,배당평균적립금,연구인력개발준비금", "BS2:임의적립금", area="EQ"),
    _R("미처분이익잉여금,미처리결손금,이월이익잉여금,이월결손금,전기이월이익잉여금,전기이월미처분이익잉여금",
       "BS2:미처분이익잉여금(미처리결손금)", area="EQ"),
    _R("이익잉여금,결손금", "BS2:이익잉여금(결손금)", area="EQ"),
    _R("매출,매출액,영업수익,국내매출,해외매출,수출매출,내수매출,수출,내수", "IS2:수익(매출액)", area="REV"),
    _R("기타매출,기타매출액", "IS2:기타수익(매출액)", area="REV"),
    _R("상품매출,상품매출액", "IS2:상품매출액", area="REV"),
    _R("제품매출,제품매출액", "IS2:제품매출액", area="REV"),
    _R("용역매출,용역수익,용역매출액,서비스매출,서비스수익", "IS2:용역매출액", area="REV"),
    _R("공사수익,공사매출,공사매출액", "IS2:공사수익", area="REV"),
    _R("분양수익,분양매출", "IS2:분양매출(수익)", area="REV"),
    _R("원재료매출", "IS2:원재료매출액", area="REV"),
    _R("임대료수익,임대매출,임대수익,임대료", "IS2:임대수익 | IS2:수입임대료", why="영업수익인지 영업외수익인지"),
    _R("수수료수익,수수료매출", "IS2:수수료매출 | IS2:수입수수료", why="영업수익인지 영업외수익인지"),
    _R("로열티수익,로열티매출,기술료수익", "IS2:로열티수익(매출액) | IS2:기술료수입", why="영업수익인지 영업외수익인지"),
    _R("매출할인,매출에누리,매출환입,매출에누리및환입,매출환입및에누리", "IS2:수익(매출액)", area="REV", flag="c", why="매출에서 빼는 계정"),
    _R("매출원가", "IS2:매출원가", area="INV"),
    _R("용역원가,용역매출원가", "IS2:용역매출원가", area="INV"),
    _R("공사원가,공사매출원가", "IS2:공사매출원가", area="INV"),
    _R("분양원가,분양매출원가", "IS2:분양매출원가", area="INV"),
    _R("임대원가,임대매출원가", "IS2:임대매출원가/임대수익원가", area="INV"),
    _R("기초상품재고액,당기상품매입액,상품매입,상품매입액,매입,기초제품재고액", "=C01", area="INV", why="매출원가를 이루는 계정"),
    _R("기말상품재고액,기말제품재고액,매입할인,매입환출,매입에누리,매입환출및에누리,매입에누리및환출", "=C01", area="INV", flag="c",
       why="매출원가에서 빼는 계정"),
    _R("타계정으로대체액,타계정대체,타계정으로대체", "=C01 | =M01", area="INV", flag="c", why="제조원가·매출원가에서 빼는 계정"),
    _R("재고자산평가손실", "IS2:재고자산평가손실 | =C01", area="INV", why="매출원가에 넣는 회사와 기타비용에 넣는 회사가 있음"),
    _R("재고자산평가손실환입", "IS2:재고자산평가손실환입 | =C01", area="INV", flag="e", why="매출원가에서 빼는 회사와 기타수익에 넣는 회사가 있음"),
    _R("재고자산감모손실", "=C01 | =O02", area="INV", why="정상 감모는 매출원가, 비정상 감모는 기타비용에 넣는 회사가 많음"),
    _R("원재료비,재료비,부재료비,외주가공비,외주가공,제조경비,가공비,기초원재료재고액,당기원재료매입액,원재료매입,원재료매입액,기초재공품재고액",
       "=M01", area="INV", why="제조원가 계정"),
    _R("노무비,직접노무비,간접노무비", "=M01", area="PAYROLL", why="제조원가 계정"),
    _R("기말원재료재고액,기말재공품재고액", "=M01", area="INV", flag="c", why="제조원가에서 빼는 계정"),
    _R("급여,임원급여,직원급여,급료,급료와임금,잡급,임원보수", "IS2:급여", area="PAYROLL"),
    _R("임금", "IS2:급여 | =M01", area="PAYROLL", why="제조원가의 임금인지 판관비의 급여인지"),
    _R("상여,상여금,성과급,인센티브", "IS2:상여", area="PAYROLL"),
    _R("퇴직급여,퇴직금,퇴직연금부담금,확정기여형퇴직급여", "IS2:퇴직급여", area="PAYROLL"),
    _R("복리후생비", "IS2:복리후생비", area="PAYROLL"),
    _R("감가상각비", "IS2:감가상각비", area="FA"),
    _R("무형자산상각비,개발비상각", "IS2:무형자산상각비", area="FA"),
    _R("사용권자산상각비,사용권자산감가상각비", "IS2:감가상각비", area="LEASE"),
    _R("대손상각비,대손상각", "IS2:대손상각비(대손충당금환입)", area="REV"),
    _R("대손충당금환입", "IS2:대손상각비(대손충당금환입) | IS2:기타대손충당금환입", flag="e", why="매출채권 환입은 판관비에서, 기타채권 환입은 기타수익으로"),
    _R("접대비,기업업무추진비", "IS2:접대비", area="OPEX", why="기업업무추진비는 접대비의 바뀐 이름"),
    _R("세금과공과금,세금공과금", "IS2:세금과공과", area="OPEX"),
    _R("경상연구개발비,연구개발비,연구비", "IS2:경상개발비", area="OPEX"),
    _R("주식보상비용,주식보상비,주식기준보상비용", "IS2:주식보상비용(환입)", area="PAYROLL"),
    _R("지급임차료", "IS2:임차료", area="OPEX"),
    _R("잡비,기타판관비,기타판매비와관리비", "IS2:기타판매비와관리비", area="OPEX"),
    _R("사무용품비", "IS2:소모품비", area="OPEX"),
    _R("견본비", "IS2:견본품비", area="OPEX"),
    _R("이자수익,이자수입,예금이자", "IS2:이자수익", area="CASH"),
    _R("이자비용,지급이자,사채이자,사채이자비용", "IS2:이자비용", area="DEBT"),
    _R("배당금수익,배당수익", "IS2:배당금수익 | IS2:배당금수익(금융수익)", area="FIN", why=_WHY_FIN),
    _R("외환차익", "IS2:외환차익 | IS2:외환차익(금융수익)", why=_WHY_FIN),
    _R("외화환산이익", "IS2:외화환산이익 | IS2:외화환산이익(금융수익)", why=_WHY_FIN),
    _R("외환차손", "IS2:외환차손 | IS2:외환차손(금융원가)", why=_WHY_FIN),
    _R("외화환산손실", "IS2:외화환산손실 | IS2:외화환산손실(금융원가)", why=_WHY_FIN),
    _R("사채상환이익", "IS2:사채상환이익 | IS2:사채상환이익(금융수익)", area="DEBT", why=_WHY_FIN),
    _R("사채상환손실", "IS2:사채상환손실 | IS2:사채상환손실(금융원가)", area="DEBT", why=_WHY_FIN),
    _R("파생상품평가이익,파생금융상품평가이익,파생상품부채평가이익", "IS2:파생금융상품평가이익 | IS2:파생상품평가이익(금융수익)", area="FIN", why=_WHY_FIN),
    _R("파생상품평가손실,파생금융상품평가손실,파생상품부채평가손실", "IS2:파생금융상품평가손실 | IS2:파생상품평가손실(금융원가)", area="FIN", why=_WHY_FIN),
    _R("전환권평가이익,전환권부채평가이익,신주인수권평가이익", "IS2:파생금융상품평가이익 | IS2:파생상품평가이익(금융수익)", area="HYB", why=_WHY_FIN),
    _R("전환권평가손실,전환권부채평가손실,신주인수권평가손실", "IS2:파생금융상품평가손실 | IS2:파생상품평가손실(금융원가)", area="HYB", why=_WHY_FIN),
    _R("파생상품거래이익,파생금융상품거래이익", "IS2:파생금융상품거래이익 | IS2:파생상품거래이익(금융수익)", area="FIN", why=_WHY_FIN),
    _R("파생상품거래손실,파생금융상품거래손실", "IS2:파생금융상품거래손실 | IS2:파생상품거래손실(금융원가)", area="FIN", why=_WHY_FIN),
    _R("당기손익인식금융자산평가이익,당기손익공정가치측정금융자산평가이익,금융자산평가이익",
       "IS2:당기손익인식금융자산평가이익 | IS2:당기손익인식금융자산평가이익(금융수익)", area="FIN", why=_WHY_FIN),
    _R("당기손익인식금융자산평가손실,당기손익공정가치측정금융자산평가손실,금융자산평가손실",
       "IS2:당기손익인식금융자산평가손실 | IS2:당기손익인식금융자산평가손실(금융원가)", area="FIN", why=_WHY_FIN),
    _R("당기손익인식금융자산처분이익,당기손익공정가치측정금융자산처분이익,금융자산처분이익",
       "IS2:당기손익인식금융자산처분이익 | IS2:당기손익인식금융자산처분이익(금융수익)", area="FIN", why=_WHY_FIN),
    _R("당기손익인식금융자산처분손실,당기손익공정가치측정금융자산처분손실,금융자산처분손실",
       "IS2:당기손익인식금융자산처분손실 | IS2:당기손익인식금융자산처분손실(금융원가)", area="FIN", why=_WHY_FIN),
    _R("단기매매증권평가이익", "IS2:단기매매금융자산평가이익 | IS2:단기매매금융자산평가이익(금융수익)", area="FIN", why=_WHY_FIN),
    _R("단기매매증권평가손실", "IS2:단기매매금융자산평가손실 | IS2:단기매매금융자산평가손실(금융원가)", area="FIN", why=_WHY_FIN),
    _R("단기매매증권처분이익", "IS2:단기매매금융자산처분이익 | IS2:단기매매금융자산처분이익(금융수익)", area="FIN", why=_WHY_FIN),
    _R("단기매매증권처분손실", "IS2:단기매매금융자산처분손실 | IS2:단기매매금융자산처분손실(금융원가)", area="FIN", why=_WHY_FIN),
    _R("매도가능증권처분이익", "IS2:매도가능금융자산처분이익 | IS2:매도가능금융자산처분이익(금융수익)", area="FIN", why=_WHY_FIN),
    _R("매도가능증권처분손실", "IS2:매도가능금융자산처분손실 | IS2:매도가능금융자산처분손실(금융원가)", area="FIN", why=_WHY_FIN),
    _R("매출채권처분손실", "IS2:매출채권처분손실 | IS2:매출채권처분손실(금융원가)", area="REV", why=_WHY_FIN),
    _R("잡이익,잡수입,잡수익", "IS2:잡이익", area="NONOP"),
    _R("법인세비용,법인세등,법인세비용수익,법인세,법인세추납액,법인세환급액", "IS2:법인세비용", area="TAX"),
]


class Rule:
    __slots__ = ("names", "cur", "non", "area", "flags", "why", "spec")

    def __init__(self, names, cur, non, area, flag, why):
        self.names = [jet._plain(x) for x in names.split(",") if x.strip()]
        self.cur = [_tgt(x) for x in cur.split(" | ")]
        self.non = [_tgt(x) for x in non.split(" | ")] if non else []
        self.area, self.flags, self.why = area, set(flag), why
        self.spec = (cur, non)


def _tgt(spec):
    """'BS2:이름' · 'BS2:이름@줄' · '=줄' → (줄, 표준계정 또는 None). 이름이 하나로 정해지지 않으면 불러올 때 멈춘다."""
    spec = spec.strip()
    if spec.startswith("="):
        assert spec[1:] in LINES, spec
        return spec[1:], None
    sj, lab = spec.split(":", 1)
    at = None
    if "@" in lab:
        lab, at = lab.rsplit("@", 1)
    key = _lk(lab)
    hits = [it for it in SEQ[sj] if it.lk == key and (at is None or it.line == at)]
    assert len(hits) == 1, f"규칙 대상이 하나가 아님: {spec} ({len(hits)})"
    assert hits[0].line in LINES, spec
    return hits[0].line, hits[0]


RULE_OBJS = [Rule(*r) for r in RULES]
RULE_BY = {}
for _r in RULE_OBJS:
    for _n in _r.names:
        assert _n not in RULE_BY, f"규칙 이름이 겹침: {_n}"
        RULE_BY[_n] = _r
FALLBACK = sorted(((n, r) for n, r in RULE_BY.items() if len(n) >= 3), key=lambda x: -len(x[0]))
for _k, (_nm, _sj, _side, _ar, _anc) in LINES.items():
    assert not _anc or _anc in BYKEY, _anc
    assert _ar in AREAS, _ar
for _it in ITEMS:
    assert not _it.line or _it.line in LINES, _it.key

_BSCNT = Counter(it.lk for it in ITEMS if it.sj == "BS2")
EX_LK, EX_NM = {}, {}
for _it in ITEMS:
    if _it.kind == "t" or not _it.line or (_it.sj == "BS2" and _BSCNT[_it.lk] >= 3):
        continue
    EX_LK.setdefault(_it.lk, []).append(_it)
    _names = {_it.nm}
    if "/" in _it.label:
        _parts = [jet._norm(x) for x in _it.label.split("/")]
        if all(len(x) >= 5 for x in _parts):
            _names |= set(_parts)
    for _n in _names:
        EX_NM.setdefault(_n, []).append(_it)

ORDER = [
    "1. 직접 고른 것 — 화면에서 고른 줄·표준계정·영역을 그대로 씀 (조서에 '직접 고름')",
    "2. 이름 규칙 — 아래 규칙표의 이름과 같음 (띄어쓰기·괄호·번호를 떼고, 괄호 안 글을 뗀 이름으로도 봄)",
    "3. 표준계정 이름과 같음 — DART 양식의 한글 이름. 괄호 안 글을 뗀 이름이 같은 항목이 여럿이면(예: 외화환산이익 · 외화환산이익(금융수익)) 모두 후보",
    "4. 차감 계정 — 대손충당금·감가상각누계액·정부보조금·손상차손누계액·평가충당금·현재가치할인차금·할인(할증)발행차금·상환할증금·전환권조정은 "
    "이름에 붙은 본 계정(예: 건물감가상각누계액, 대손충당금(미수금)), 없으면 같은 묶음 안 바로 위 계정을 따라가고 표준계정은 그 본 계정 밑의 같은 이름 항목",
    "5. 단기·장기를 붙인 표준계정 이름 (예: 선수임대료 → 단기선수임대료·장기선수임대료)",
    "6. 비슷한 이름 — 세 글자 이상 규칙 이름이 계정 이름의 앞이나 뒤에 있음 (예: 신한은행보통예금 → 보통예금). 묶음 제목과 다른 재무제표 쪽 규칙은 쓰지 않음",
    "7. 묶음 제목 — 매출·매출원가·판관비·영업외수익·영업외비용·법인세·제조원가 제목 아래 계정은 그 줄. 재고자산·무형자산·자본금처럼 줄이 하나인 제목도 그 줄",
    "8. 못 맞춤 — 직접 고르게 둠",
    "계정 이름이 장기·비유동으로 시작하면 비유동 후보만, 단기·유동으로 시작하면 유동 후보만 봄",
    "시산표에 묶음 제목이 있으면 제목에 맞는 후보만 남김 (유동자산 아래면 유동 후보만). 재무상태표 계정은 이름대로 두고 제목과 다르면 '제목과 다름'으로 알림, "
    "손익 계정은 회사 제목대로 둠",
    "후보 줄이 둘 이상 남으면 '고를 것'으로 둠 — 미루어 정하지 않음",
]


def _hp(t):
    return re.sub(r"[\s\[\]()<>【】{}〈〉《》«»＜＞〔〕:·ㆍ_\-.,]", "", str(t or "")).lower()


def _clean(raw):
    """계정 이름 칸 → (번호 뗀 이름, 번호가 있었나, 괄호로 쌌나)."""
    t = str(raw or "").strip()
    brk = t[:1] in _BRK
    m = _NUM.match(t)
    if m and m.end() < len(t):
        return t[m.end():].strip(), True, brk
    return t, False, brk


def read(name, data, tmap=None, o=None):
    """시산표 → 계정 목록(시산표 순서) + 묶음 제목. 묶음 제목·합계 줄은 계정에 넣지 않는다."""
    o = o or _opts({})
    sheet, sheets, rows = jet._open(name, data, o.get("sheet") or None)
    head = list(itertools.islice(rows, jet.HEAD_SCAN))
    hi, auto = jet._head(head, jet.TB_SYN, 2)
    if hi is None and not o.get("sheet"):
        for s in sheets:
            if s == sheet:
                continue
            _, _, rows2 = jet._open(name, data, s)
            head2 = list(itertools.islice(rows2, jet.HEAD_SCAN))
            hi2, auto2 = jet._head(head2, jet.TB_SYN, 2)
            if hi2 is not None:
                sheet, rows, head, hi, auto = s, rows2, head2, hi2, auto2
                break
    if hi is None:
        if len(sheets) > 1:
            return dict(sheet=sheet, sheets=sheets, head_row=0, cols=[], map={}, layout="", heads=[], accts=[], need=["sheet"],
                        bad=0, nhead=0, ntotal=0, ngroup=0, headings=[])
        raise ValueError("시산표의 제목 줄을 찾지 못했습니다 — 첫 30줄 안에 '계정과목·차변·대변·잔액' 같은 제목이 있어야 합니다.")
    m, start, heads, layout = jet.tb_cols(head, hi, auto, tmap)
    body = head[start:]
    T = dict(sheet=sheet, sheets=sheets, head_row=hi + 1, cols=jet._cols(heads, body), map=m, layout=layout, heads=heads, accts=[],
             need=[], bad=0, nhead=0, ntotal=0, ngroup=0, headings=[])
    if m.get("name") is None:
        T["need"] = ["name"]
        return T
    if not any(m.get(k) is not None for k in ("close", "cdr", "ccr", "tdr", "tcr")):
        T["need"] = ["close"]
        return T
    byk = {}
    sec = hint = None
    htxt, block = "", 0
    for i, r in enumerate(itertools.chain(body, rows), start=start + 1):
        if not r:
            continue
        code = jet._txt(r[m["acct"]]) if m.get("acct") is not None and m["acct"] < len(r) else ""
        raw = jet._txt(r[m["name"]]) if m["name"] < len(r) else ""
        if not raw and not code:
            continue
        t, num, brk = _clean(raw)
        hp = _hp(t)
        h = HEAD.get(hp)
        codeless = m.get("acct") is not None and not code
        if h and (brk or num or codeless or hp in STRONG):
            if h[0] != "=":
                sec, hint = h[0], h[1]
            htxt, block = t.strip("<>[]【】〈〉《》«»＜＞〔〕 "), block + 1
            T["nhead"] += 1
            if len(T["headings"]) < 80:
                T["headings"].append(dict(row=i, t=htxt, sec=SEC_NAME.get(sec, "")))
            continue
        if not hp or hp in jet.TOTALW or hp.endswith(("합계", "총계", "소계")) or hp in DERIVED:
            T["ntotal"] += 1
            continue
        if codeless or brk:
            T["ngroup"] += 1
            continue
        vals = {}
        for k in ("open", "tdr", "tcr", "close", "cdr", "ccr"):
            j = m.get(k)
            if j is None:
                continue
            v, b = jet._amt(r[j] if j < len(r) else None)
            if b:
                T["bad"] += 1
            vals[k] = v or 0.0
        key = code or f"r{i}"
        a = byk.get(key)
        if a is None:
            a = dict(k=key, row=i, code=code, name=t, sec=sec, hint=hint, head=htxt, block=block, v=vals)
            byk[key] = a
            T["accts"].append(a)
        else:
            for kk, vv in vals.items():
                a["v"][kk] = a["v"].get(kk, 0.0) + vv
    sub = _subtotals(T["accts"])
    if sub:
        T["accts"] = [a for i, a in enumerate(T["accts"]) if i not in sub]
        T["ntotal"] += len(sub)
        T["nsub"] = len(sub)
    return T


def _subtotals(accts):
    """코드가 붙은 소계 줄의 자리들 — 코드 끝의 0을 뗀 앞부분(1200 → 12)으로 시작하는 바로 뒤 계정들(같은 자릿수)이 있고
    그 계정들(그 안의 소계는 빼고)의 금액 합이 모든 금액 열에서 이 줄과 같을 때만 (예: 1200 재고자산 = 1201 상품 + 1202 제품)."""
    sub = set()
    for i in range(len(accts) - 1, -1, -1):
        a = accts[i]
        c = a["code"]
        p = c.rstrip("0")
        if not c.isdigit() or not p or len(p) == len(c):
            continue
        kids = []
        for j in range(i + 1, len(accts)):
            b = accts[j]["code"]
            if len(b) != len(c) or not b.startswith(p) or b == c:
                break
            kids.append(j)
        leaves = [j for j in kids if j not in sub]
        if not leaves or not a["v"]:
            continue
        if all(abs(v - sum(accts[j]["v"].get(k, 0.0) for j in leaves)) < 1 for k, v in a["v"].items()):
            sub.add(i)
    return sub


def _L(line, o):
    return "N01" if o["nature"] == "nat" and line in ("C01", "S01") else line


def _exact(raw, n, o):
    hits = OrderedDict()
    for it in EX_LK.get(_lk(raw), []) + EX_NM.get(n, []):
        if it.sj == "IS4" and o["nature"] != "nat":
            continue
        hits[it.key] = it
    return [(it.line, it) for it in hits.values()]


def _rule_cands(R, force, sec):
    if not R.non:
        return list(R.cur)
    if force == "C" or sec in ("AC", "LC"):
        return list(R.cur)
    if force == "N" or sec in ("AN", "LN"):
        return list(R.non)
    return list(R.cur) + [x for x in R.non if x not in R.cur]


def _force(p):
    return "N" if re.match(r"(장기|비유동)", p) else "C" if re.match(r"(단기|유동)", p) else None


def _allowed(sec, hint, o):
    return {_L(x, o) for x in (hint.split() if hint else COMPAT.get(sec, []))}


def _grp(lines):
    s = set(lines)
    if len(s) == 2 and (s == {"O01", "F01"} or s == {"O02", "F02"}):
        return "fin"
    if s <= (CUR | NON) and s & CUR and s & NON:
        return "cn"
    return ""


def _stmt(line):
    return "BS" if LINES[line][1] == "BS" else "PL"


def _res(a, st, line="", item=None, how="", why="", flags=(), cands=(), grp="", rule=None, opts=(), kind=None, area=None, follow=""):
    if kind is None:
        kind = "c" if rule is not None and "c" in rule.flags else "e" if rule is not None and "e" in rule.flags else \
            (item.kind if item is not None and item.kind in ("c", "e") else "")
    if area is None:
        area = (rule.area if rule is not None and rule.area else "") or (ITEM_AREA.get(item.key, "") if item is not None else "") or \
            (LINES[line][3] if line else "")
    return dict(k=a["k"], row=a["row"], code=a["code"], name=a["name"], head=a["head"], sec=a["sec"], block=a["block"], st=st, line=line,
                item=item, how=how, why=why, flags=list(flags), cands=list(cands), grp=grp, opts=list(opts), kind=kind, area=area,
                temp=rule is not None and "t" in rule.flags, follow=follow)


def _decide(a, how, cands, o, rule=None, why="", force=None):
    """후보 (줄, 표준계정) 목록 → 결과. 묶음 제목으로 거르고, 줄이 하나면 맞춤, 여럿이면 고를 것."""
    sec, hint = a["sec"], a["hint"]
    seen, cc = set(), []
    for line, it in cands:
        line = _L(line, o)
        kk = (line, it.key if it is not None else "")
        if kk not in seen:
            seen.add(kk)
            cc.append((line, it))
    cands, flags = cc, []
    if sec and cands:
        hs = "BS" if SEC_STMT.get(sec) == "BS" else "PL"
        if hs not in {_stmt(line) for line, _ in cands}:
            sec = hint = None
    if sec in RESID:
        allowed = _allowed(sec, hint, o)
        ok = [c for c in cands if c[0] in allowed]
        if ok:
            cands = ok
        else:
            hl = hint.split() if hint else []
            rl = _L(hl[0] if len(hl) == 1 else RESID[sec], o)
            soft = {_L(x, o) for x in SOFT.get(sec, ())}
            items = [it for line, it in cands if line in soft and it is not None]
            item = items[0] if len(items) == 1 else None
            if not cands:
                return _res(a, "ok", rl, None, "제목", f"묶음 제목 '{a['head']}'으로 정함", rule=rule)
            if items:
                return _res(a, "ok", rl, item, how, f"묶음 제목 '{a['head']}'으로 줄을 정하고 이름으로 표준계정", rule=rule,
                            opts=items if len(items) > 1 else ())
            names = ", ".join(sorted({LINES[line][0] for line, _ in cands}))
            return _res(a, "ok", rl, None, how, f"회사 묶음 제목 '{a['head']}'대로 둠 — 이름으로는 {names}", flags=["headdiff"], rule=rule)
    elif sec:
        allowed = _allowed(sec, hint, o)
        ok = [c for c in cands if c[0] in allowed]
        if ok:
            cands = ok
        elif cands and not (rule is not None and "x" in rule.flags):
            flags.append("headdiff")
    if not cands:
        hl = hint.split() if hint else []
        if len(hl) == 1:
            return _res(a, "ok", _L(hl[0], o), None, "제목", f"묶음 제목 '{a['head']}'으로 정함")
        return _res(a, "none", how="못 맞춤", why="이름 규칙·표준계정 이름에 없음 — 직접 고르세요")
    lines = list(OrderedDict.fromkeys(line for line, _ in cands))
    grp = _grp(lines)
    if len(lines) > 1 and grp == "fin" and o["fin"]:
        keep = [c for c in cands if c[0][0] == ("O" if o["fin"] == "oth" else "F")]
        if keep:
            cands, why = keep, ("기타손익으로 (고른 기준)" if o["fin"] == "oth" else "금융손익으로 (고른 기준)")
    elif len(lines) > 1 and grp == "cn" and o["cn"] == "cur" and force is None and not (rule is not None and "n" in rule.flags):
        keep = [c for c in cands if c[0] in CUR]
        if keep:
            cands, why = keep, "제목 없는 계정은 유동으로 (고른 기준)"
    lines = list(OrderedDict.fromkeys(line for line, _ in cands))
    if len(lines) == 1:
        items = [it for _, it in cands if it is not None]
        item = items[0] if len(cands) == 1 and items else None
        return _res(a, "ok", lines[0], item, how, why, flags, rule=rule, opts=items if len(items) > 1 else ())
    if not why:
        why = {"cn": "묶음 제목이 없어 유동·비유동을 가릴 수 없음", "fin": _WHY_FIN}.get(grp, "후보 줄이 여럿")
    return _res(a, "ask", "", None, how, why, flags, cands=cands, grp=grp, rule=rule)


def _paren(raw):
    m = re.search(r"[(\[]([^)\]]+)[)\]]", str(raw or ""))
    return jet._norm(m.group(1)) if m else ""


def _child(pit, base):
    seq, i = SEQ[pit.sj], POS[pit.key]
    for it in seq[i + 1: i + 9]:
        if it.nm.endswith(base):
            return it
        if it.kind != "c" and not any(it.nm.endswith(w) for w in CONTRA_ORDER):
            break
    return None


def _simple(qual, a, o):
    """차감 계정 이름에 붙은 본 계정(예: 건물감가상각누계액의 '건물') → (줄, 표준계정) — 하나로 정해질 때만."""
    p = jet._plain(qual)
    R = RULE_BY.get(p)
    force = _force(p)
    cands = _rule_cands(R, force, a["sec"]) if R else _exact(qual, jet._norm(qual), o)
    if not cands:
        return None
    r = _decide(dict(a), "", cands, o, rule=R, force=force)
    if r["st"] == "ok" and r["line"] and LINES[r["line"]][1] == "BS":
        return r["line"], r["item"]
    return None


def _contra(a, n, done, o):
    w = next((w for w in CONTRA_ORDER if n == w or n.endswith(w)), None)
    if not w:
        return None
    sec = a["sec"] or ""
    if sec and SEC_STMT.get(sec) != "BS":
        return None
    side = CONTRA[w][0]
    if (side == "A" and sec[:1] in ("L", "E")) or (side == "L" and sec[:1] in ("A", "E")):
        return None
    qual = n[: len(n) - len(w)] or _paren(a["name"])
    par = None
    if qual:
        pr = _simple(qual, a, o)
        if pr:
            par = (pr[0], pr[1], qual)
    if par is None:
        for r in reversed(done):
            if r["block"] != a["block"]:
                break
            if r["how"] == "차감":
                continue
            ok_par = PARENT.get(w)
            if r["st"] == "ok" and r["line"] and LINES[r["line"]][1] == "BS":
                if ok_par and r["line"] not in ok_par:
                    return _res(a, "none", how="못 맞춤", kind=CONTRA[w][1],
                                why=f"차감 계정({w})인데 바로 위 '{r['name']}'({LINES[r['line']][0]})은 이 차감 계정이 붙는 계정이 아님 — 직접 고르세요")
                par = (r["line"], r["item"], r["name"])
            elif r["st"] == "ask" and all(LINES[c[0]][1] == "BS" for c in r["cands"]):
                lines = [x for x in OrderedDict.fromkeys(c[0] for c in r["cands"]) if not ok_par or x in ok_par]
                if lines:
                    return _res(a, "ask", how="차감", why=f"차감 계정 — 위 '{r['name']}'을 고르면 따라감", cands=[(x, None) for x in lines],
                                grp=r["grp"], kind=CONTRA[w][1], follow=r["k"])
            break
    if par is None:
        return _res(a, "none", how="못 맞춤", why=f"차감 계정({w})인데 붙일 본 계정을 찾지 못함 — 직접 고르세요", kind=CONTRA[w][1])
    line, pit, pname = par
    child = _child(pit, CHILD.get(w, w)) if pit is not None else None
    area = ITEM_AREA.get(pit.key, "") if pit is not None else ""
    prev = next((r for r in reversed(done) if r["line"] == line and r["name"] == pname), None)
    area = (prev["area"] if prev else "") or area or LINES[line][3]
    return _res(a, "ok", line, child, "차감", f"차감 계정 — '{pname}'에 붙임", kind=CONTRA[w][1], area=area)


def _match(a, done, o, picks):
    raw = a["name"]
    p, n = jet._plain(raw), jet._norm(raw)
    pk = picks.get(a["k"])
    if isinstance(pk, dict) and pk.get("line") in LINES:
        line = pk["line"]
        it = BYKEY.get(str(pk.get("std") or ""))
        if it is not None and _L(it.line, o) != line:
            it = None
        ar = pk.get("area") if pk.get("area") in AREAS else None
        r = _res(a, "ok", line, it, "직접 고름", "직접 고름", area=ar)
        if ar is None:
            base = _match(a, done, o, {})
            r["area"] = base["area"] if base["line"] == line and base["area"] else (ITEM_AREA.get(it.key, "") if it else "") or LINES[line][3]
            r["kind"], r["temp"] = (base["kind"] if base["line"] == line else r["kind"]), base["temp"]
        return r
    if isinstance(pk, dict) and pk.get("area") in AREAS:
        r = _match(a, done, o, {})
        r["area"] = pk["area"]
        return r
    force = _force(p)
    R = RULE_BY.get(p) or RULE_BY.get(n)
    if R:
        return _decide(a, "규칙", _rule_cands(R, force, a["sec"]), o, rule=R, why=R.why, force=force)
    ex = _exact(raw, n, o)
    if ex:
        return _decide(a, "표준 이름", ex, o, why="표준계정 이름과 같음", force=force)
    c = _contra(a, n, done, o)
    if c is not None:
        return c
    pre_c, pre_n = ("단기", "유동", "유동성"), ("장기", "비유동")
    sec = a["sec"]
    want = pre_c if force == "C" or sec in ("AC", "LC") else pre_n if force == "N" or sec in ("AN", "LN") else pre_c + pre_n
    var = []
    for x in want:
        var += _exact(x + n, x + n, o)
    if var:
        return _decide(a, "단기·장기 이름", var, o, why="단기·장기를 붙인 표준계정 이름과 같음", force=force)
    hs = ("BS" if SEC_STMT.get(sec) == "BS" else "PL") if sec else None
    fb = []
    for nm, R2 in FALLBACK:
        if fb and len(nm) < len(fb[0][0]):
            break
        if nm != p and (p.startswith(nm) or p.endswith(nm) or n.startswith(nm) or n.endswith(nm)):
            if hs and hs not in {_stmt(line) for line, _ in R2.cur + R2.non}:
                continue
            if not any(R2 is x[1] for x in fb):
                fb.append((nm, R2))
    if fb:
        cands = []
        for nm, R2 in fb:
            f2 = force if force and not nm.startswith(("장기", "비유동", "단기", "유동")) else _force(nm)
            cands += _rule_cands(R2, f2, a["sec"])
        R2 = fb[0][1] if len(fb) == 1 else None
        return _decide(a, "비슷한 이름", cands, o, rule=R2, why=f"비슷한 이름 — 규칙 '{fb[0][0]}'", force=force)
    return _decide(a, "못 맞춤", [], o)


def _side(r):
    if r["line"]:
        s = LINES[r["line"]][2]
    else:
        ss = {LINES[c[0]][2] for c in r["cands"]}
        if len(ss) != 1:
            return None
        s = ss.pop()
    return -s if r["kind"] == "c" else s


def _signs(T, R, o):
    m = T["map"]
    V = [a["v"] for a in T["accts"]]

    def has(k):
        return m.get(k) is not None

    if has("cdr") or has("ccr"):
        for r, v in zip(R, V):
            r["bal"] = v.get("cdr", 0.0) - v.get("ccr", 0.0)
        return dict(mode="cdrcr", sign="dr", say="차변잔액 − 대변잔액으로 읽음" + (" (합계잔액시산표)" if T["layout"] else ""))
    if has("close"):
        cl = [v.get("close", 0.0) for v in V]
        S, tot = sum(cl), sum(abs(x) for x in cl)
        sign, test, say = o["sign"], None, ""
        if not sign:
            if tot < TOL or abs(S) < max(TOL, tot * 1e-9):
                sign, say = "dr", "잔액 합계가 0이라 차변 +·대변 −로 적힌 시산표로 읽음"
            elif has("open") and has("tdr") and has("tcr"):
                test, nd, nc = [], 0, 0
                for v in V:
                    b0, d, c, e = v.get("open", 0.0), v.get("tdr", 0.0), v.get("tcr", 0.0), v.get("close", 0.0)
                    isd, isc = abs(e - (b0 + d - c)) < TOL, abs(e - (b0 - d + c)) < TOL
                    t = "d" if isd and not isc else "c" if isc and not isd else "?" if isd else "x"
                    test.append(t)
                    nd, nc = nd + (t == "d"), nc + (t == "c")
                if nc:
                    sign = "test"
                    say = (f"잔액 합계가 0이 아니고 '기초 − 차변 + 대변 = 기말'인 계정이 {nc}개라 계정 성격대로 +로 적힌 시산표로 읽음 — "
                           f"계정마다 기초·차변·대변으로 쪽을 정함(차변 계정 {nd}개 · 대변 계정 {nc}개), 움직임이 없는 계정은 표시 줄의 쪽을 따름")
                else:
                    sign = "dr"
                    say = f"모든 계정이 '기초 + 차변 − 대변 = 기말'이라 차변 +·대변 −로 읽음 — 잔액 합계가 {S:,.0f}원이라 시산표 차대가 맞지 않음"
            else:
                return dict(need="sign", say=f"잔액 열만 있고 잔액 합계가 0이 아닙니다({S:,.0f}원) — 잔액을 어떻게 적었는지 골라 주세요: "
                                             "'차변 +·대변 −' 또는 '계정 성격대로 모두 +'")
        else:
            say = {"dr": "차변 +·대변 −로 적힌 시산표로 읽음 (고른 대로)",
                   "nat": "계정 성격대로 모두 +로 적힌 시산표로 읽음 (고른 대로) — 표시 줄의 쪽으로 차변·대변을 정함"}[sign]
        for i, (r, e) in enumerate(zip(R, cl)):
            if sign == "dr":
                r["bal"] = e
            elif sign == "test" and test[i] in "dc":
                r["bal"] = e if test[i] == "d" else -e
            else:
                sd = _side(r)
                r["bal"] = None if sd is None else e * sd
                if sign == "test" and test[i] == "x":
                    r["flags"].append("tbcalc")
        return dict(mode="close", sign=sign, say=say)
    words = " ".join(T["heads"][m[k]] for k in ("tdr", "tcr") if has(k) and m[k] < len(T["heads"]))
    if has("open") or re.search(r"당기|기간|발생|period", words, re.I):
        return dict(need="close", say="차변·대변 열이 기간 금액으로 보여 잔액을 만들 수 없습니다 — 열 맞추기에서 기말 잔액(또는 차변잔액·대변잔액) 열을 골라 주세요")
    for r, v in zip(R, V):
        r["bal"] = v.get("tdr", 0.0) - v.get("tcr", 0.0)
    return dict(mode="drcr", sign="dr", say="차변·대변 두 열을 잔액으로 보고 (차변 − 대변)으로 읽음 — 기간 발생액 열이면 결과가 틀리니 열 맞추기를 확인하세요")


FLAGS = OrderedDict([
    ("opp", "반대 잔액"), ("headdiff", "제목과 다름"), ("temp", "가계정 잔액"), ("dup", "같은 이름"), ("nobal", "부호 못 정함"), ("tbcalc", "산식 안 맞음"),
])


def _flag_text(r):
    out = []
    for f in r["flags"]:
        if f == "opp":
            out.append(f"반대 잔액 — {'차변' if r['bal'] > 0 else '대변'} {abs(r['bal']):,.0f}원")
        elif f == "headdiff":
            out.append(f"회사 묶음 제목 '{r['head']}'과 이름으로 정한 줄이 다름")
        elif f == "temp":
            out.append(f"가계정에 잔액 {abs(r['bal']):,.0f}원 — 기말에 정리됐는지 확인")
        elif f == "dup":
            out.append("묶음 제목 없이 같은 이름 계정이 여럿 — 제조원가·판관비처럼 나뉘는지 확인")
        elif f == "nobal":
            out.append("잔액 부호를 정하지 못함 — 줄을 고르면 정해짐")
        elif f == "tbcalc":
            out.append("기초 ± 차변·대변이 기말과 맞지 않음")
    return out


def analyze(T, o, picks):
    R = []
    for a in T["accts"]:
        R.append(_match(a, R, o, picks))
    sg = _signs(T, R, o)
    if sg.get("need"):
        return sg
    names = Counter()
    for r in R:
        b = r["bal"]
        if b is None:
            r["flags"].append("nobal")
            r["amt"] = None
            continue
        r["amt"] = b * LINES[r["line"]][2] if r["line"] else None
        sd = _side(r)
        if r["kind"] != "e" and sd and abs(b) >= o["minbal"] and b * sd < 0:
            r["flags"].append("opp")
        if r["temp"] and abs(b) >= o["minbal"]:
            r["flags"].append("temp")
        if r["line"] in ("S01", "C01", "N01") and not r["sec"] and r["how"] != "직접 고름":
            names[(jet._norm(r["name"]), r["line"])] += 1
    for r in R:
        if r["line"] in ("S01", "C01", "N01") and not r["sec"] and r["how"] != "직접 고름" and names[(jet._norm(r["name"]), r["line"])] > 1:
            r["flags"].append("dup")
    return dict(R=R, sg=sg)


BS_SECT = [("유동자산", _ACUR), ("비유동자산", _ANON), ("유동부채", _LCUR), ("비유동부채", _LNON), ("자본", ["E01", "E02", "E03", "E04", "E05"])]


def _lead(R, o):
    tot, cnt = Counter(), Counter()
    for r in R:
        if r["st"] == "ok" and r["line"] and r["amt"] is not None:
            tot[r["line"]] += r["amt"]
            cnt[r["line"]] += 1
    rows = []

    def line(k):
        if cnt[k] or tot[k]:
            rows.append(dict(t="line", k=k, name=LINES[k][0], amt=tot[k], n=cnt[k]))

    def sub(name, v, t="sub"):
        rows.append(dict(t=t, name=name, amt=v))

    A = L = E = 0.0
    for name, keys in BS_SECT:
        for k in keys:
            line(k)
        v = sum(tot[k] for k in keys)
        sub(f"{name} 합계" if name != "자본" else "자본총계", v)
        if name.endswith("자산"):
            A += v
            if name == "비유동자산":
                sub("자산총계", A, "tot")
        elif name.endswith("부채"):
            L += v
            if name == "비유동부채":
                sub("부채총계", L, "tot")
        else:
            E = v
    sub("부채와자본총계", L + E, "tot")
    bs = list(rows)
    rows = []
    rev, op = tot["R01"], tot["C01"] + tot["S01"] + tot["N01"]
    line("R01")
    if o["nature"] == "nat":
        line("N01")
        line("C01")
        line("S01")
    else:
        line("C01")
        sub("매출총이익", rev - tot["C01"])
        line("S01")
        line("N01")
    oi = rev - op
    sub("영업이익", oi)
    for k in ("O01", "O02", "F01", "F02"):
        line(k)
    pre = oi + tot["O01"] - tot["O02"] + tot["F01"] - tot["F02"]
    sub("법인세비용차감전순이익", pre)
    line("T01")
    ni = pre - tot["T01"]
    sub("당기순이익", ni, "tot")
    pl = rows
    return dict(bs=bs, pl=pl, M=tot["M01"], nM=cnt["M01"], A=A, L=L, E=E, NI=ni, tot=dict(tot))


def _checks(R, LD):
    S = sum(r["bal"] for r in R if r["bal"] is not None)
    U = sum(r["bal"] for r in R if r["bal"] is not None and r["st"] != "ok")
    nU = sum(1 for r in R if r["st"] != "ok")
    gap = LD["A"] - LD["L"] - LD["E"]
    want = LD["NI"] - LD["M"]
    diff = gap - want
    out = [dict(k="tb", t="시산표 차대 (잔액 합계)", v=S, ok=abs(S) < TOL,
                say="차변 잔액 합계와 대변 잔액 합계가 같음" if abs(S) < TOL else "차변·대변 잔액 합계가 다름 — 열 맞추기나 시산표를 확인")]
    out.append(dict(k="bs", t="자산 − 부채 − 자본 (재무상태표 차액)", v=gap, ok=None,
                    say="손익을 이익잉여금으로 마감하기 전 시산표면 당기순이익만큼 생김"))
    out.append(dict(k="pl", t="당기순이익 − 제조원가 계정", v=want, ok=None,
                    say=f"손익 계정으로 계산한 당기순이익 {LD['NI']:,.0f} − 제조원가 계정 합계 {LD['M']:,.0f}"))
    if abs(diff) < TOL:
        say, ok = "재무상태표 차액과 손익이 맞물림", True
    elif abs(diff - (S - U)) < TOL:
        say, ok = f"차이는 모두 시산표 차대 차이 {S:,.0f}원과 고를 것·못 맞춤 계정 {nU}개의 잔액 {U:,.0f}원에서 옴", False
    else:
        say, ok = "차이가 시산표 차대·고를 것으로 설명되지 않음 — 부호를 정하지 못한 계정이나 열 맞추기를 확인", False
    out.append(dict(k="tie", t="맞물림 차이", v=diff, ok=ok, say=say))
    return out


def _areas(R):
    out = OrderedDict((k, dict(k=k, name=v, n=0, A=0.0, L=0.0, E=0.0, I=0.0, X=0.0)) for k, v in AREAS.items())
    for r in R:
        if r["st"] != "ok" or not r["area"]:
            continue
        x = out[r["area"]]
        x["n"] += 1
        if r["amt"] is None:
            continue
        g = r["line"][0]
        if g == "A":
            x["A"] += r["amt"]
        elif g == "L":
            x["L"] += r["amt"]
        elif g == "E":
            x["E"] += r["amt"]
        elif LINES[r["line"]][2] < 0:
            x["I"] += r["amt"]
        else:
            x["X"] += r["amt"]
    return [v for v in out.values() if v["n"]]


def _opts(x):
    o = dict(DEFAULTS)
    o["sign"] = x.get("sign") if x.get("sign") in ("dr", "nat") else ""
    o["nature"] = "nat" if x.get("nature") == "nat" else "fn"
    s = str(x.get("minbal", "") if x.get("minbal") is not None else "").replace(",", "").strip()
    try:
        mb = float(s) if s else 1.0
    except ValueError:
        raise ValueError("반대 잔액 기준은 숫자(원)로 넣어 주세요.") from None
    if mb < 0:
        raise ValueError("반대 잔액 기준은 0 이상으로 넣어 주세요.")
    o["minbal"] = mb
    o["cn"] = "cur" if x.get("cn") == "cur" else ""
    o["fin"] = x.get("fin") if x.get("fin") in ("oth", "fin") else ""
    o["sheet"] = str(x.get("sheet") or "")
    return o


def _std(it):
    return dict(std=it.key, slabel=it.label, sid=it.id) if it is not None else dict(std="", slabel="", sid="")


def _out(r):
    it = r["item"]
    d = dict(k=r["k"], row=r["row"], code=r["code"], name=r["name"], head=r["head"], st=r["st"], line=r["line"],
             lname=LINES[r["line"]][0] if r["line"] else "", ref=it.ref if it is not None else "", area=r["area"],
             aname=AREAS.get(r["area"], ""), how=r["how"], why=r["why"], flags=r["flags"], ftext=_flag_text(r), bal=r["bal"], amt=r["amt"],
             kind=r["kind"], grp=r["grp"], follow=r["follow"],
             cands=[dict(line=c[0], lname=LINES[c[0]][0], **_std(c[1])) for c in r["cands"]],
             opts=[_std(x) for x in r["opts"]])
    d.update(_std(it))
    return d


def run(st):
    t0 = time.time()
    o = _opts(st.get("opts") or {})
    fid = str(st.get("id") or "")
    tb = st.get("tb")
    if tb:
        data = jet._b64(tb.get("b64"))
        F = dict(tb=(str(tb.get("name") or "시산표"), data), cache=None)
        fid = f"{int(time.time() * 1000):x}"
        _FILES[fid] = F
        while len(_FILES) > KEEP:
            _FILES.popitem(last=False)
    else:
        F = _FILES.get(fid)
        if F is None:
            raise ValueError("넣은 파일이 메모리에 없습니다 — 시산표 파일을 다시 넣어 주세요 (대시보드를 다시 켜면 지워집니다).")
    tmap = st.get("map") or None
    sig = json.dumps([tmap, o["sheet"]], sort_keys=True, default=str)
    if F.get("cache") and F["cache"][0] == sig:
        T = F["cache"][1]
    else:
        T = read(*F["tb"], tmap=tmap, o=o)
        F["cache"] = (sig, T) if not T["need"] else None
    base = dict(id=fid, file=dict(name=F["tb"][0], sheet=T["sheet"], sheets=T["sheets"], head_row=T["head_row"], layout=T["layout"]),
                cols=T["cols"], map=T["map"], need=T["need"], roles=list(jet.TB_ROLES.items()))
    if T["need"]:
        base["say"] = {"sheet": f"시트 '{T['sheet']}'에서 시산표 제목 줄(계정과목·차변·대변·잔액)을 찾지 못했습니다 — 아래 시트 칸에서 시산표가 있는 시트를 골라 주세요.",
                       "name": "계정과목(이름) 열을 찾지 못했습니다 — 아래 열 맞추기에서 골라 주세요 (이름으로 맞추기 때문에 꼭 있어야 합니다).",
                       "close": "금액 열(기말 잔액·차변잔액·대변잔액·차변·대변)을 찾지 못했습니다 — 아래 열 맞추기에서 골라 주세요."}[T["need"][0]]
        return base
    if not T["accts"]:
        raise ValueError("계정 줄을 하나도 읽지 못했습니다 — 열 맞추기에서 계정과목 열을 확인해 주세요.")
    picks = st.get("picks") if isinstance(st.get("picks"), dict) else {}
    A = analyze(T, o, picks)
    if A.get("need"):
        base.update(need=[A["need"]], say=A["say"])
        return base
    R, sg = A["R"], A["sg"]
    LD = _lead(R, o)
    CK = _checks(R, LD)
    AR = _areas(R)
    cnt = Counter(r["st"] for r in R)
    fl = Counter(f for r in R for f in r["flags"])
    npk = sum(1 for r in R if r["how"] == "직접 고름")
    groups = Counter(r["grp"] for r in R if r["st"] == "ask" and r["grp"] and not r["follow"])
    warn = []
    if T["bad"]:
        warn.append(f"금액을 숫자로 읽지 못한 칸 {T['bad']:,}개 (0으로 둠)")
    if not T["nhead"]:
        warn.append("시산표에 유동자산·판매비와관리비 같은 묶음 제목이 없어 이름만으로 맞춤 — 유동·비유동, 기타·금융손익이 갈리는 계정은 '고를 것'으로 둠")
    if sg["mode"] == "drcr":
        warn.append(sg["say"])
    if T["ngroup"]:
        warn.append(f"계정이 아닌 묶음 줄 {T['ngroup']:,}개 뺌 (계정코드가 없거나 < >로 싼 줄 가운데 아는 제목이 아닌 것)")
    rid = f"{fid}-{int(time.time() * 1000) % 100000:x}"
    made = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    oo = {k: v for k, v in o.items()}
    full = dict(T=T, R=R, sg=sg, LD=LD, CK=CK, AR=AR, o=oo, made=made, file=base["file"], warn=warn, picks=picks)
    _LAST[rid] = full
    while len(_LAST) > KEEP:
        _LAST.popitem(last=False)
    base.update(rid=rid, made=made, secs=round(time.time() - t0, 2), opts=oo, warn=warn, sign=sg, n=len(R),
                cnt=dict(ok=cnt["ok"], ask=cnt["ask"], none=cnt["none"], pick=npk), flags=dict(fl), groups=dict(groups),
                heads=dict(n=T["nhead"], total=T["ntotal"], list=T["headings"][:40]), lead=LD, checks=CK, areas=AR,
                accts=[_out(r) for r in R])
    return base


def std_list():
    items, last = OrderedDict(), {}
    for it in ITEMS:
        if it.kind != "c":
            last[it.sj] = it.label
        if it.kind != "t" and it.line:
            lab = f"{last.get(it.sj, '')} — {it.label}" if it.kind == "c" and last.get(it.sj) else it.label
            items.setdefault(it.line, []).append([it.key, lab, it.kind])
    return dict(lines=[[k, v[0], v[1]] for k, v in LINES.items()], areas=list(AREAS.items()), items=items)


def _rule_to(R):
    def one(xs):
        return " · ".join(it.label if it is not None else f"{LINES[line][0]} (줄만)" for line, it in xs)
    return one(R.cur) + (f" / 비유동이면 {one(R.non)}" if R.non else "")


def criteria():
    n_items = Counter(it.line for it in ITEMS if it.kind != "t" and it.line)
    lines = []
    for k, (nm, stmt, side, ar, anc) in LINES.items():
        it = BYKEY.get(anc)
        lines.append(dict(k=k, name=nm, stmt={"BS": "재무상태표", "IS": "손익계산서", "MC": "제조원가"}[stmt], side="차변" if side > 0 else "대변",
                          area=AREAS[ar], n=n_items[k], anchor=it.label if it else "", ref=it.ref if it else "", note=LINE_NOTE.get(k, "")))
    heads = OrderedDict()
    for hn, (sec, hint) in HEAD.items():
        key = (sec, hint)
        heads.setdefault(key, []).append(hn)
    hrows = [dict(names=" · ".join(v), sec=("앞 제목을 이어 감" if s == "=" else SEC_NAME.get(s, s)),
                  lines=" · ".join(LINES[x][0] for x in h.split()) if h else ("" if s == "=" else "그 구역의 줄 모두"))
             for (s, h), v in heads.items()]
    return {
        "checked": CHECKED,
        "src": dict(t="금융감독원 DART XBRL 택사노미 재무제표 양식", api="OpenDART 개발가이드 DS003 'XBRL택사노미재무제표양식'(xbrlTaxonomy)",
                    sj="BS2 재무상태표(유동/비유동법·개별) · IS2 손익계산서(기능별·개별) · IS4 손익계산서(성격별·개별 — IS2에 없는 항목만)",
                    bsns=STD.BSNS_DE, got=STD.GOT, n=len(ITEMS), url=GUIDE,
                    say="표준계정 이름·순서·IFRS 참조는 API가 준 그대로 씀. 표시 줄로 묶은 것과 감사 영역은 내 해석이라 줄마다 적음"),
        "order": ORDER,
        "lines": lines,
        "areas": [dict(k=k, name=v) for k, v in AREAS.items()],
        "area_say": "감사 영역 묶음은 회계기준이 정한 것이 아니라 내 해석 — 계정마다 화면에서 바꿀 수 있음",
        "heads": hrows,
        "heads_say": ["< >·[ ]로 싸거나 번호(Ⅰ. · 1. · (1) · 가.)가 붙은 줄, 계정코드 열이 있는데 코드가 빈 줄이 위 이름이면 묶음 제목으로 봄",
                      "유동자산·비유동자산·유동부채·비유동부채·판매비와관리비·영업외수익·영업외비용은 그냥 적혀도 묶음 제목으로 봄 — 이 줄의 금액은 더하지 않음",
                      "합계·소계·총계로 끝나는 줄과 매출총이익·영업이익·당기순이익 같은 계산 줄은 뺌"],
        "contra": [dict(w=w, side={"A": "자산", "L": "부채", "B": "자산·부채"}[s], kind="본 계정에서 뺌" if k == "c" else "본 계정에 더함")
                   for w, (s, k) in CONTRA.items()],
        "sign": ["차변잔액·대변잔액 열이 있으면 (차변잔액 − 대변잔액). 합계잔액시산표는 계정과목 열 왼쪽이 차변 (⑭와 같은 읽기)",
                 "잔액 한 열만 있으면: 잔액 합계가 0이면 차변 +·대변 −로 적힌 것으로 봄",
                 "합계가 0이 아니고 기초·차변·대변 열이 있으면 계정마다 '기초 + 차변 − 대변 = 기말'(차변 계정)인지 '기초 − 차변 + 대변 = 기말'(대변 계정)인지로 쪽을 정함 — "
                 "움직임이 없는 계정은 표시 줄의 쪽을 따름",
                 "그 밖에는 화면에서 잔액 적는 법(차변 +·대변 − / 계정 성격대로 모두 +)을 고르게 함 — 미루어 정하지 않음",
                 "차변·대변 열만 있으면 두 열을 잔액으로 보고 (차변 − 대변). 제목에 당기·기간·발생이 있거나 기초 열이 있으면 기간 금액이라 잔액 열을 고르게 함",
                 "표시 금액 = 잔액 × 줄의 쪽 (자산·비용은 차변이 +, 부채·자본·수익은 대변이 +). 차감 계정은 본 계정 줄 안에서 음수로 보임"],
        "flags": [dict(k="opp", t="반대 잔액", say="표시 줄의 쪽(차감 계정은 반대 쪽)과 반대인 잔액이 기준 금액 이상 — 예: 외상매입금 차변 잔액. "
                                               "이익잉여금·법인세비용·대손상각비(환입)처럼 어느 쪽도 정상인 계정은 보지 않음"),
                  dict(k="headdiff", t="제목과 다름", say="회사 시산표의 묶음 제목과 이름으로 정한 줄이 다름 — 재무상태표 계정은 이름대로, 손익 계정은 회사 제목대로 둠"),
                  dict(k="temp", t="가계정 잔액", say="가지급금·가수금·현금과부족·미결산처럼 기말에 남으면 정리해야 하는 계정에 잔액이 있음"),
                  dict(k="dup", t="같은 이름", say="묶음 제목 없이 같은 이름의 손익 계정이 여럿 — 제조원가와 판관비처럼 나뉘는지 확인"),
                  dict(k="nobal", t="부호 못 정함", say="계정 성격대로 적힌 시산표에서 줄이 정해지지 않아 차변·대변을 모름"),
                  dict(k="tbcalc", t="산식 안 맞음", say="기초 ± 차변·대변이 기말과 맞지 않음")],
        "checks": ["시산표 차대: 모든 계정 잔액(차변 +) 합계가 0인지",
                   "맞물림: (자산 − 부채 − 자본) = 당기순이익 − 제조원가 계정 합계 — 손익 마감 전 시산표면 이 등식이 서야 함. "
                   "다르면 그 차이가 시산표 차대 차이와 고를 것·못 맞춤 계정 잔액으로 설명되는지 봄"],
        "rules": [dict(names=" · ".join(R.names), to=_rule_to(R), area=AREAS.get(R.area, "") or "표시 줄을 따름",
                       flags=" · ".join(x for x in (("차감" if "c" in R.flags else ""), ("어느 쪽도 정상" if "e" in R.flags else ""),
                                                    ("가계정" if "t" in R.flags else ""), ("제목과 달라도" if "x" in R.flags else ""),
                                                    ("모두 유동에서 뺌" if "n" in R.flags else "")) if x),
                       why=R.why) for R in RULE_OBJS],
        "groups": [dict(k="cn", t="제목 없는 계정을 모두 유동으로", say="이름에 장기·비유동이 없고 묶음 제목도 없어 유동·비유동을 고를 계정에 한 번에 씀 "
                                                               "(전환사채·신주인수권부사채·교환사채·전환상환우선주부채·전환권부채는 빼고 하나씩 고름)"),
                   dict(k="fin", t="외환·평가·처분손익을 기타손익으로 / 금융손익으로", say="기타손익과 금융손익 두 후보만 남은 계정에 한 번에 씀")],
        "skip": ["전기와 비교 (증감 분석) — 시산표 한 기간만 넣음",
                 "연결 조정·내부거래 제거",
                 "금액이 맞는지(증빙)·계정 안 거래의 성격 — 계정 이름·묶음 제목·잔액만 봄",
                 "일반기업회계기준 양식 — DART 표준계정은 K-IFRS 기준 (일반기업회계기준 계정 이름도 규칙에 넣어 같은 줄로 잇기는 함)",
                 "회사가 만든 확장 계정 (XBRL 확장 ID) — 표준계정에 없는 계정은 '못 맞춤'으로 두고 고르게 함",
                 "주석 공시 항목·현금흐름표 줄"],
        "defaults": {k: v for k, v in DEFAULTS.items() if k != "sheet"},
    }


def xlsx(rid):
    F = _LAST.get(str(rid or ""))
    if F is None:
        raise ValueError("결과가 메모리에 없습니다 — 다시 매핑한 뒤 받아 주세요.")
    R, LD, CK, AR, o, sg = F["R"], F["LD"], F["CK"], F["AR"], F["o"], F["sg"]
    bk = xlw.Book()
    cnt = Counter(r["st"] for r in R)
    fl = Counter(f for r in R for f in r["flags"])
    s = bk.sheet("요약", widths=[30, 90])
    s.row(["계정 매핑 — 시산표 → DART 표준계정 · 재무제표 표시 줄 · 감사 영역"], ["title"])
    s.blank()
    info = [("시산표 파일", F["file"]["name"]), ("시트", F["file"]["sheet"] or ""), ("만든 때", F["made"]),
            ("잔액 읽는 법", sg["say"]), ("손익 양식", "성격별 (매출원가·판관비를 영업비용 한 줄로)" if o["nature"] == "nat" else "기능별"),
            ("반대 잔액 기준", f"{o['minbal']:,.0f}원 이상"),
            ("제목 없는 계정의 유동·비유동", "모두 유동으로 (고른 기준)" if o["cn"] == "cur" else "하나씩 고름"),
            ("외환·평가·처분손익", {"oth": "기타손익으로 (고른 기준)", "fin": "금융손익으로 (고른 기준)"}.get(o["fin"], "하나씩 고름")),
            ("계정 수", f"{len(R):,}개 — 맞춤 {cnt['ok']:,} · 고를 것 {cnt['ask']:,} · 못 맞춤 {cnt['none']:,} · 직접 고름 {sum(1 for r in R if r['how'] == '직접 고름'):,}"),
            ("확인할 것", " · ".join(f"{FLAGS[k]} {fl[k]:,}" for k in FLAGS if fl[k]) or "없음"),
            ("표준계정", f"금융감독원 DART XBRL 택사노미 재무제표 양식 (OpenDART DS003 · 양식 기준일 {STD.BSNS_DE} · 받은 날 {STD.GOT})")]
    for k, v in info:
        s.row([k, v], ["b", ""])
    s.blank()
    s.head(["점검", "금액 · 판정"])
    for c in CK:
        s.row([c["t"], f"{c['v']:,.0f} — {c['say']}" + ("" if c["ok"] is None else (" (맞음)" if c["ok"] else " (확인)"))], ["b", ""])
    for w in F["warn"]:
        s.row(["알림", w], ["b", ""])

    s = bk.sheet("매핑표", widths=[7, 12, 26, 16, 16, 16, 6, 24, 34, 34, 30, 18, 12, 44, 44], freeze=1, filt=True)
    s.head(["행", "계정코드", "계정과목", "묶음 제목", "잔액(차변+)", "표시 금액", "줄", "표시 줄", "표준계정", "표준계정 ID", "IFRS 참조",
            "감사 영역", "맞춘 방법", "까닭", "확인할 것"])
    st_num = ["", "", "", "", "num", "num"] + [""] * 9
    for r in R:
        it = r["item"]
        how = {"ask": "고를 것", "none": "못 맞춤"}.get(r["st"], r["how"])
        cand = " / ".join(f"{LINES[c[0]][0]}" + (f"({c[1].label})" if c[1] is not None else "") for c in r["cands"])
        s.row([r["row"], r["code"], r["name"], r["head"], r["bal"], r["amt"], r["line"], LINES[r["line"]][0] if r["line"] else cand,
               it.label if it is not None else "", it.id if it is not None else "", it.ref if it is not None else "",
               AREAS.get(r["area"], ""), how, r["why"], " · ".join(_flag_text(r))], st_num)

    s = bk.sheet("리드시트", widths=[34, 12, 28, 18, 34, 40], freeze=1)
    s.head(["표시 줄", "계정코드", "계정과목", "금액", "표준계정", "확인할 것"])
    by = OrderedDict()
    for r in R:
        if r["st"] == "ok" and r["line"]:
            by.setdefault(r["line"], []).append(r)
    for part, title in ((LD["bs"], "재무상태표"), (LD["pl"], "손익계산서")):
        s.row([title], ["title"])
        for x in part:
            if x["t"] == "line":
                s.row([f"{x['k']} {x['name']}", "", f"계정 {x['n']}개", x["amt"]], ["b", "", "", "bnum"])
                for r in by.get(x["k"], []):
                    s.row(["", r["code"], r["name"], r["amt"], r["item"].label if r["item"] is not None else "", " · ".join(_flag_text(r))],
                          ["", "", "", "num", "", ""])
            else:
                s.row([x["name"], "", "", x["amt"]], ["b", "", "", "bnum"])
        s.blank()
    if LD["nM"]:
        s.row(["제조원가 계정 (손익 합계에 넣지 않음)"], ["title"])
        s.row(["M01 제조원가", "", f"계정 {LD['nM']}개", LD["M"]], ["b", "", "", "bnum"])
        for r in by.get("M01", []):
            s.row(["", r["code"], r["name"], r["amt"], r["item"].label if r["item"] is not None else "", " · ".join(_flag_text(r))],
                  ["", "", "", "num", "", ""])

    s = bk.sheet("감사 영역", widths=[26, 9, 18, 18, 18, 18, 18], freeze=1)
    s.head(["감사 영역", "계정 수", "자산", "부채", "자본", "수익", "비용"])
    for x in AR:
        s.row([x["name"], x["n"], x["A"], x["L"], x["E"], x["I"], x["X"]], ["b", "", "num", "num", "num", "num", "num"])
    s.blank()
    s.head(["감사 영역", "계정코드", "계정과목", "표시 줄", "표시 금액", "", ""])
    for x in AR:
        for r in R:
            if r["st"] == "ok" and r["area"] == x["k"]:
                s.row([x["name"], r["code"], r["name"], LINES[r["line"]][0], r["amt"]], ["", "", "", "", "num"])

    s = bk.sheet("확인할 것", widths=[7, 12, 26, 12, 16, 30, 50, 30], freeze=1, filt=True)
    s.head(["행", "계정코드", "계정과목", "무엇", "잔액(차변+)", "표시 줄 · 후보", "까닭", "감사인 메모"])
    for r in R:
        what = []
        if r["st"] == "ask":
            what.append("고를 것")
        elif r["st"] == "none":
            what.append("못 맞춤")
        what += [FLAGS[f] for f in r["flags"]]
        if not what:
            continue
        cand = LINES[r["line"]][0] if r["line"] else " / ".join(LINES[c[0]][0] for c in r["cands"])
        s.row([r["row"], r["code"], r["name"], " · ".join(what), r["bal"], cand, " · ".join([r["why"]] + _flag_text(r)), ""],
              ["", "", "", "", "num", "", "", ""])

    C = criteria()
    s = bk.sheet("기준", widths=[30, 110])
    s.row(["기준표 — 계정 매핑 (원문 대조 " + C["checked"] + ")"], ["title"])
    s.row(["표준계정", f"{C['src']['t']} — {C['src']['api']} · {C['src']['sj']} · 양식 기준일 {C['src']['bsns']} · 받은 날 {C['src']['got']}"], ["b", ""])
    s.row(["", C["src"]["say"]])
    s.blank()
    s.row(["맞추는 순서"], ["b"])
    for x in C["order"]:
        s.row(["", x])
    s.row(["잔액 읽는 법"], ["b"])
    for x in C["sign"]:
        s.row(["", x])
    s.row(["확인할 것"], ["b"])
    for x in C["flags"]:
        s.row([x["t"], x["say"]])
    s.row(["점검"], ["b"])
    for x in C["checks"]:
        s.row(["", x])
    s.blank()
    s.head(["표시 줄", "대표 표준계정 · IFRS 참조 · 묶음 (내 해석이면 그렇게 적음)"])
    for x in C["lines"]:
        s.row([f"{x['k']} {x['name']} ({x['stmt']} · {x['side']} · 영역 {x['area']})",
               f"{x['anchor'] or '—'} · {x['ref'] or '—'} · 표준계정 {x['n']}개" + (f" · {x['note']}" if x["note"] else "")])
    s.blank()
    s.head(["이름 규칙", "표준계정 · 영역 · 까닭"])
    for x in C["rules"]:
        s.row([x["names"], " · ".join(v for v in (x["to"], x["area"], x["flags"], x["why"]) if v)])
    s.blank()
    s.row(["감사 영역", C["area_say"]], ["b", ""])
    s.row(["보지 않는 것", " / ".join(C["skip"])], ["b", ""])
    name = f"계정매핑_{dt.date.today():%Y%m%d}.xlsx"
    return bk.bytes(), name


def route(method, path, q, body):
    if path == "/api/acctmap/rules":
        return 200, criteria(), JSON, None
    if path == "/api/acctmap/std":
        return 200, std_list(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/acctmap/run":
        return 200, run(st), JSON, None
    if path == "/api/acctmap/xlsx":
        data, name = xlsx(st.get("id"))
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
