"""⑭ 분개 전수 분석 — 분개장 전체(전표 줄 모두)를 읽어 시산표를 다시 만들고, 부정 분개 시나리오 20가지와
위험지표 9개로 전표마다 점수를 매겨 고·중·저로 나눈다.

넣는 것: 분개장 파일 하나(.xlsx·.xlsm·.csv·.txt) + 시산표 파일(넣으면). 회계기간·기준 금액 같은 기준값은 화면에서 넣고,
넣지 않은 값이나 파일에 없는 열에 기대는 지표·시나리오는 '못 봄'으로 둔다(값을 짐작해 채우지 않는다).
파일은 이 PC(웹은 이 브라우저) 메모리에서만 읽고 저장하지 않는다. 조서 엑셀은 메모리에 남은 최근 결과로만 만든다.

근거 문단은 IAASB 2013 핸드북의 ISA 240 원문으로 대조했다(2026-12-11). 감사기준서 240은 ISA 240을 옮긴 것이라 문단 번호를
그대로 적되, 국문 문단 표기는 대조하지 못했다. 쉬는 날 표는 아래 OFF 주석의 출처로 대조했다.
"""

import base64
import csv
import datetime as dt
import io
import itertools
import json
import math
import re
import time
from array import array
from collections import Counter, OrderedDict
from urllib.parse import quote

import deadline
import musio
import xlw

JSON = "application/json; charset=utf-8"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
CHECKED = "2026-12-11"
MAX_BYTES = 150 * 1024 * 1024
MAX_LINES = 1_000_000
HEAD_SCAN = 30
SHOW = 600
PER_SC = 100
LINES_PER = 20
XLSX_ROWS = 200_000
KEEP = 2

ROLES = OrderedDict([
    ("no", "전표번호"), ("date", "전표일자"), ("acct", "계정코드"), ("name", "계정과목"),
    ("dr", "차변"), ("cr", "대변"), ("amt", "금액"), ("dc", "차대 구분"),
    ("desc", "적요"), ("edate", "입력일"), ("etime", "입력 시각"), ("user", "입력자"),
    ("appr", "승인자"), ("src", "전표 구분"), ("party", "거래처"),
])
SYN = {
    "no": ["전표번호", "전표no", "전표키", "분개번호", "전표id", "문서번호", "전표", "번호", "journalid", "journalno", "jeno", "jeid",
           "jenumber", "journalentry", "journalentrynumber", "documentno", "documentnumber", "docno", "voucherno", "entryno"],
    "date": ["전표일자", "회계일자", "전기일", "전기일자", "기표일자", "기표일", "거래일자", "일자", "날짜", "postingdate",
             "effectivedate", "gldate", "date"],
    "acct": ["계정코드", "계정과목코드", "과목코드", "계정번호", "계정", "glaccount", "glaccountnumber", "accountcode", "accountno",
             "accountnumber", "account", "acct"],
    "name": ["계정과목", "계정과목명", "계정명", "과목명", "과목", "accountname", "accountdescription", "accountdesc"],
    "dr": ["차변", "차변금액", "차변액", "원화차변", "debit", "dr", "debitamount"],
    "cr": ["대변", "대변금액", "대변액", "원화대변", "credit", "cr", "creditamount"],
    "amt": ["금액", "전표금액", "거래금액", "원화금액", "amount", "amt", "localamount"],
    "dc": ["차대", "차대구분", "차대변", "차대변구분", "구분", "dc", "debitcredit", "drcr"],
    "desc": ["적요", "적요명", "적요내용", "내용", "비고", "설명", "description", "linetext", "text", "memo", "narration"],
    "edate": ["입력일", "입력일자", "입력일시", "작성일", "작성일자", "작성일시", "등록일", "등록일자", "등록일시", "생성일", "생성일자",
              "생성일시", "entrydate", "createdon", "createddate", "creationdate", "createdat"],
    "etime": ["입력시각", "입력시간", "작성시각", "작성시간", "등록시각", "등록시간", "생성시각", "entrytime", "createdtime", "time"],
    "user": ["입력자", "입력자명", "작성자", "작성자명", "등록자", "등록자명", "입력사원", "작성사원", "기표자", "사용자", "createdby",
             "enteredby", "username", "user"],
    "appr": ["승인자", "승인자명", "결재자", "확정자", "approvedby", "approver"],
    "src": ["전표구분", "전표유형", "전표종류", "입력구분", "전표타입", "자동구분", "source", "jetype", "entrytype", "doctype", "documenttype"],
    "party": ["거래처", "거래처명", "거래처코드", "vendor", "customer", "partner", "counterparty"],
}
TB_ROLES = OrderedDict([
    ("acct", "계정코드"), ("name", "계정과목"), ("open", "기초 잔액"), ("tdr", "기간 차변"), ("tcr", "기간 대변"),
    ("close", "기말 잔액"), ("cdr", "기말 차변잔액"), ("ccr", "기말 대변잔액"),
])
TB_SYN = {
    "acct": ["계정코드", "계정과목코드", "과목코드", "계정번호", "코드", "accountcode", "account", "glaccount"],
    "name": ["계정과목", "계정과목명", "계정명", "과목명", "과목", "accountname", "accountdescription"],
    "open": ["기초", "기초잔액", "기초금액", "전기이월", "전기말", "전기말잔액", "이월잔액", "openingbalance", "opening", "beginningbalance"],
    "tdr": ["당기차변", "차변", "차변합계", "차변금액", "차변발생", "차변발생액", "기간차변", "debit", "perioddebit", "debitamount"],
    "tcr": ["당기대변", "대변", "대변합계", "대변금액", "대변발생", "대변발생액", "기간대변", "credit", "periodcredit", "creditamount"],
    "close": ["기말", "기말잔액", "기말금액", "당기말", "당기말잔액", "잔액", "closingbalance", "closing", "endingbalance", "balance"],
    "cdr": ["차변잔액", "기말차변잔액", "debitbalance"],
    "ccr": ["대변잔액", "기말대변잔액", "creditbalance"],
}
DRW = {"차변", "차", "d", "dr", "debit", "借", "借方"}
CRW = {"대변", "대", "c", "cr", "credit", "貸", "貸方"}
TOTALW = {"합계", "소계", "총계", "누계", "월계", "일계", "계", "월합계", "일합계", "total", "subtotal", "grandtotal", "sum",
          "전월이월", "차월이월", "전기이월", "차기이월"}

OFF = {
    "2024-01-01": "1월 1일", "2024-02-09": "설날 전날", "2024-02-10": "설날", "2024-02-11": "설날 다음 날", "2024-02-12": "대체공휴일(설날)",
    "2024-03-01": "3·1절", "2024-04-10": "국회의원 선거일", "2024-05-01": "근로자의 날", "2024-05-05": "어린이날",
    "2024-05-06": "대체공휴일(어린이날)", "2024-05-15": "부처님 오신 날", "2024-06-06": "현충일", "2024-08-15": "광복절",
    "2024-09-16": "추석 전날", "2024-09-17": "추석", "2024-09-18": "추석 다음 날", "2024-10-01": "임시공휴일(국군의 날)",
    "2024-10-03": "개천절", "2024-10-09": "한글날", "2024-12-25": "기독탄신일",
    "2025-01-01": "1월 1일", "2025-01-27": "임시공휴일", "2025-01-28": "설날 전날", "2025-01-29": "설날", "2025-01-30": "설날 다음 날",
    "2025-03-01": "3·1절", "2025-03-03": "대체공휴일(3·1절)", "2025-05-01": "근로자의 날", "2025-05-05": "어린이날·부처님 오신 날",
    "2025-05-06": "대체공휴일(부처님 오신 날)", "2025-06-03": "임시공휴일(대통령 선거일)", "2025-06-06": "현충일", "2025-08-15": "광복절",
    "2025-10-03": "개천절", "2025-10-05": "추석 전날", "2025-10-06": "추석", "2025-10-07": "추석 다음 날", "2025-10-08": "대체공휴일(추석)",
    "2025-10-09": "한글날", "2025-12-25": "기독탄신일",
    "2026-01-01": "1월 1일", "2026-02-16": "설날 전날", "2026-02-17": "설날", "2026-02-18": "설날 다음 날", "2026-03-01": "3·1절",
    "2026-03-02": "대체공휴일(3·1절)", "2026-05-01": "근로자의 날", "2026-05-05": "어린이날", "2026-05-24": "부처님 오신 날",
    "2026-05-25": "대체공휴일(부처님 오신 날)", "2026-06-03": "전국동시지방선거일", "2026-06-06": "현충일", "2026-07-17": "제헌절",
    "2026-08-15": "광복절", "2026-08-17": "대체공휴일(광복절)", "2026-09-24": "추석 전날", "2026-09-25": "추석", "2026-09-26": "추석 다음 날",
    "2026-10-03": "개천절", "2026-10-05": "대체공휴일(개천절)", "2026-10-09": "한글날",
}
OFF.update(deadline.HOLIDAYS)
OFF_FROM, OFF_TO = "2024-01-01", deadline.HOLI_TO
OFF_REFS = [
    {"t": "관공서의 공휴일에 관한 규정 제2조·제3조 [시행 2026. 5. 11.] (제헌절·노동절이 공휴일이 됨)", "url": "https://www.law.go.kr/법령/관공서의공휴일에관한규정"},
    {"t": "근로자의날 제정에 관한 법률 (5월 1일 — 유급휴일)", "url": "https://www.law.go.kr/법령/근로자의날제정에관한법률"},
    {"t": "한국천문연구원 천문우주지식정보 「국경일과 공휴일」 2024·2025·2026년", "url": "https://astro.kasi.re.kr/kor/life/post/calendarData?search_year=2026"},
    {"t": "우주항공청 「2027년 월력요항」 (2026.6.29. 발표)", "url": "https://www.korea.kr/briefing/pressReleaseView.do?newsId=156768474"},
    {"t": "인사혁신처 — 2024년 10월 1일 임시공휴일 지정 (2024.9.3. 국무회의)", "url": "https://www.mpm.go.kr/mpm/comm/newsPress/newsPressRelease/?cntId=3940&mode=view"},
    {"t": "인사혁신처 — 2025년 1월 27일 임시공휴일 지정 (2025.1.14. 국무회의)", "url": "https://www.korea.kr/briefing/pressReleaseView.do?newsId=156670135"},
    {"t": "인사혁신처 — 제21대 대통령 선거일(2025년 6월 3일) 임시공휴일 공고 (2025.4.8.)", "url": "https://www.korea.kr/briefing/pressReleaseView.do?newsId=156683036"},
]

ISA = ("ISA 240 (IAASB 2013 핸드북 원문으로 대조) — 감사기준서 240은 ISA 240을 옮긴 것이라 문단 번호를 그대로 적음(국문 문단 표기는 대조하지 못함). "
       "ISA 240 개정판(2026년 12월 15일 이후 시작하는 회계연도의 감사부터 — IAASB)은 반영하지 않음 — 국내 감사기준서 개정 여부는 확인하지 못함.")
SCN = OrderedDict([
    ("S01", dict(t="차변·대변 합계가 다른 전표", ref="기본 점검", rule="전표 하나의 차변 합계와 대변 합계가 1원 이상 다름")),
    ("S02", dict(t="회계기간 밖 전표일자", ref="기본 점검", rule="전표일자가 회계기간 시작 전이거나 끝 뒤 — 이 전표는 점수·시산표에서 뺌")),
    ("S03", dict(t="계정이 빈 줄이 있는 전표", ref="문단 A43 특징 (d) 계정번호 없는 분개", rule="계정코드와 계정과목이 모두 빈 줄이 있음")),
    ("S04", dict(t="기말 직전 전표", ref="문단 32(a)(ii)·A44", rule="전표일자가 회계기간 끝 전 {near}일 안 (끝 날 포함)")),
    ("S05", dict(t="결산 후 입력", ref="문단 A43 특징 (c) 결산 후 분개", rule="입력일이 회계기간 끝 뒤인데 전표일자는 기간 안")),
    ("S06", dict(t="결산 후 입력 + 적요 없음", ref="문단 A43 특징 (c)", rule="S05이면서 S09")),
    ("S07", dict(t="쉬는 날 입력", ref="내 해석 — 문단 A43 '정상적인 업무 밖에서 처리된 분개'에 기댐",
                 rule="입력일(입력일이 없으면 전표일자 — 그 달 마지막 날은 뺌)이 토·일요일이나 쉬는 날 표의 날")),
    ("S08", dict(t="업무시간 밖 입력", ref="내 해석", rule="입력 시각이 {h_from}시 전이거나 {h_to}시 이후")),
    ("S09", dict(t="적요 없음", ref="문단 A43 특징 (c) 설명이 거의 없는 분개", rule="전표의 모든 줄 적요가 비었거나 {short}글자 이하 (기호·띄어쓰기 뺌)")),
    ("S10", dict(t="주의 낱말 적요", ref="내 해석 — 기준서에 낱말 목록은 없음", rule="적요에 고른 낱말이 있음: {words}")),
    ("S11", dict(t="끝자리 0 금액", ref="문단 A43 특징 (e) 우수리 없는 금액", rule="줄 금액이 {unit}원의 배수 (0원 뺌)")),
    ("S12", dict(t="드물게 쓰는 계정", ref="문단 A43 특징 (a)", rule="기간 안 전표 {rare_acct}개 이하에만 나오는 계정이 있음")),
    ("S13", dict(t="드물게 입력하는 사람", ref="문단 A43 특징 (b)", rule="기간 안에 전표를 {rare_user}개 이하 입력한 사람")),
    ("S14", dict(t="자기 승인", ref="내 해석", rule="입력자와 승인자가 같음")),
    ("S15", dict(t="매출의 낯선 상대 계정", ref="문단 A43 특징 (a) 관련 없는 계정",
                 rule="매출(·수익) 대변이 있는 전표의 차변에 채권·현금·예금·선수금·계약자산·부채·매출할인 같은 이름이 아닌 계정이 있음 — 계정 이름으로 가리고, 손익 마감 전표는 뺌")),
    ("S16", dict(t="매출 차변", ref="내 해석", rule="매출(·수익) 계정 차변 줄이 있음 (반품·취소·수정) — 손익 마감 전표는 뺌")),
    ("S17", dict(t="기준 금액 이상", ref="내 해석 — 기준 금액은 감사인이 정함(수행중요성 등)", rule="전표 금액(차변 합계와 대변 합계 가운데 큰 쪽)이 {big}원 이상")),
    ("S18", dict(t="수기 전표", ref="문단 A43 '정상적인 업무 밖에서 처리된 분개(비표준 분개)'", rule="전표 구분 값이 고른 값: {manual}")),
    ("S19", dict(t="기말 뒤에 되돌린 전표", ref="문단 32(a)(ii) — 내 해석",
                 rule="기말 전 {rev}일 안 전표와 계정·금액이 같고 차대가 반대인 전표가 기말 뒤 {rev}일 안에 있음 (파일에 기말 뒤 전표가 있을 때만)")),
    ("S20", dict(t="같은 전표 여러 번", ref="내 해석", rule="전표일자·계정·금액·적요가 같은 전표가 둘 이상")),
])
IND = OrderedDict([
    ("I1", dict(t="기말 직전·결산 후 입력", sc=("S04", "S05"), ref="문단 32(a)(ii)·A43 특징 (c)·A44")),
    ("I2", dict(t="쉬는 날·업무시간 밖 입력", sc=("S07", "S08"), ref="내 해석")),
    ("I3", dict(t="적요 없음", sc=("S09",), ref="문단 A43 특징 (c)")),
    ("I4", dict(t="주의 낱말 적요", sc=("S10",), ref="내 해석")),
    ("I5", dict(t="끝자리 0 금액", sc=("S11",), ref="문단 A43 특징 (e)")),
    ("I6", dict(t="드물게 쓰는 계정", sc=("S12",), ref="문단 A43 특징 (a)")),
    ("I7", dict(t="드문 입력자·자기 승인", sc=("S13", "S14"), ref="문단 A43 특징 (b)·내 해석")),
    ("I8", dict(t="매출의 낯선 상대 계정·매출 차변", sc=("S15", "S16"), ref="문단 A43 특징 (a)·내 해석")),
    ("I9", dict(t="기준 금액 이상", sc=("S17",), ref="내 해석")),
])
BIT = {c: 1 << i for i, c in enumerate(SCN)}
IBIT = {k: sum(BIT[s] for s in v["sc"]) for k, v in IND.items()}
DEFAULTS = dict(start="", end="", near=7, unit=1_000_000, big="", rare_acct=3, rare_user=10, h_from=7, h_to=22, short=1,
                words="수정, 정정, 오류, 취소, 조정, 임시, 가지급, 대표이사, 보정, 재분류", rev=30, off="", g_hi=3, g_mid=2,
                manual=[], dc_dr="", dc_cr="", sheet="", tbsheet="")
REV_NOT = ("매출채권", "외상매출금", "매출원가", "매출할인", "매출에누리", "매출환입", "매출총", "미수수익", "선수수익", "이연수익", "매출부가", "매출세액")
NORMAL_DR = ("매출채권", "외상매출금", "받을어음", "현금", "예금", "미수금", "미수수익", "선수금", "선수수익", "계약부채", "계약자산",
             "매출할인", "매출에누리", "매출환입", "카드")
CLOSING = {"손익", "집합손익", "손익계정", "손익대체"}
NIGRINI = ((0.006, "가까이 따름"), (0.012, "따르는 편"), (0.015, "겨우 따름"))

_FILES = OrderedDict()
_LAST = OrderedDict()


def _norm(s):
    s = re.sub(r"\(.*?\)|\[.*?\]|<.*?>", "", str(s if s is not None else ""))
    return re.sub(r"[\s·ㆍ_\-/.:,]", "", s).lower()


def _hn(s):
    """제목 칸 → 견줄 글. '잔액(차변)'·'합계 (대변)'처럼 괄호 안에 차변·대변을 적은 제목은 '차변잔액'으로 읽는다 (괄호를 그냥 지우면 둘 다 '잔액'이 되어 한쪽을 잃는다)."""
    t = str(s if s is not None else "")
    m = re.search(r"[(\[]\s*(차변|대변|차|대)\s*[)\]]", t)
    if m:
        t = ("차변" if m.group(1).startswith("차") else "대변") + t[:m.start()] + t[m.end():]
    return _norm(t)


def _plain(s):
    return re.sub(r"[\s\[\]()<>【】{}:·ㆍ_\-.]", "", str(s or "")).lower()


PL_GRP = re.compile(r"매출|수익|비용|원가|판매비|관리비|판관비|영업외|법인세|손익")
BS_GRP = re.compile(r"자산|부채|자본")
PL_END = ("비", "비용", "원가", "손실", "이익", "수익", "매출", "급여", "상여", "수당", "수수료", "임차료", "보험료", "공과")
PL_NOT = ("미지급", "선급", "미수", "선수", "이연")
BS_END = ("누계액", "잉여금", "준비금", "충당금", "충당부채")


def pl_acct(name, grp=""):
    """손익 계정인가 → 근거 글 또는 "" — 시산표의 손익 쪽 묶음 제목(매출·판매비와관리비 등) 아래이거나, 계정 이름이 손익 계정 꼴(…비·…수익·…손실 등).
    손익 계정은 전기이월이 없어 합계잔액시산표에서 한쪽만 달라도 '이월 차이'로 볼 수 없다."""
    g = _plain(grp)
    if g and PL_GRP.search(g) and not BS_GRP.search(g):
        return f"시산표 묶음 '{_txt(grp).strip()}' 아래의 손익 계정"
    n = _plain(name)
    if n and n != "개발비" and n.endswith(PL_END) and not n.startswith(PL_NOT) and not n.endswith(BS_END):
        return "계정 이름이 손익 계정 꼴"
    return ""


def _txt(v):
    if v is None:
        return ""
    if isinstance(v, str):
        return re.sub(r"\s+", " ", v.replace("\xa0", " ")).strip()
    return musio.cell(v)[0]


def _amt(v):
    """금액 칸 → (숫자 또는 None, 못 읽음)."""
    if v is None or v == "":
        return None, False
    if isinstance(v, bool):
        return None, True
    if isinstance(v, (int, float)):
        f = float(v)
        return (f, False) if math.isfinite(f) else (None, True)
    try:
        return musio.amount(musio.cell(v)), False
    except musio.Bad:
        return None, True


_YMD = re.compile(r"^\s*(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})")
_YMD8 = re.compile(r"^\s*(\d{4})(\d{2})(\d{2})(?!\d)")
_HM = re.compile(r"(오전|오후|am|pm)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(오전|오후|am|pm)?", re.I)


def _date(v):
    """날짜 칸 → date. 연도가 앞인 글(2025-03-15·2025.3.15·20250315)과 엑셀 날짜만 — 일·월이 앞인 글은 읽지 않는다."""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        f = float(v)
        if f.is_integer() and 19000101 <= f <= 21001231:
            s = str(int(f))
            try:
                return dt.date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        if 36526 <= f < 73051:
            return dt.date(1899, 12, 30) + dt.timedelta(days=int(f))
        return None
    s = str(v)
    m = _YMD.match(s) or _YMD8.match(s)
    if not m:
        return None
    try:
        return dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def _time(v, digits=False):
    """시각 → 0시부터 센 분. 0시 0분 0초는 '시각 없음'(날짜만 적힌 칸)으로 본다."""
    if v is None or v == "":
        return None
    if isinstance(v, (dt.datetime, dt.time)):
        if (v.hour, v.minute, v.second) == (0, 0, 0):
            return None
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        f = float(v)
        if 0 < f < 1:
            m = int(round(f * 1440)) % 1440
            return m or None
        if digits and f.is_integer() and 0 < f <= 235959:
            s = str(int(f)).zfill(6 if f > 2359 else 4)
            h, mi = int(s[:2]), int(s[2:4])
            return h * 60 + mi if h < 24 and mi < 60 and (h or mi) else None
        return None
    s = str(v).strip()
    m = _HM.search(s)
    if m:
        h, mi = int(m.group(2)), int(m.group(3))
        ap = (m.group(1) or m.group(5) or "").lower()
        if ap in ("오후", "pm") and h < 12:
            h += 12
        if ap in ("오전", "am") and h == 12:
            h = 0
        if h < 24 and mi < 60 and (h or mi or (m.group(4) or "00") != "00"):
            return h * 60 + mi
        return None
    if digits and re.fullmatch(r"\d{4}|\d{6}", s):
        h, mi = int(s[:2]), int(s[2:4])
        return h * 60 + mi if h < 24 and mi < 60 and (h or mi) else None
    return None


def _ext(name):
    n = str(name or "")
    return n.rsplit(".", 1)[-1].lower() if "." in n else ""


def _decode(data):
    for enc in ("utf-8-sig", "cp949"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    raise ValueError("글자 인코딩을 알 수 없습니다 — UTF-8이나 CP949(엑셀 기본)로 저장해 주세요.")


def _open(name, data, sheet=None):
    """파일 → (고른 시트, 시트 목록, 줄 iterator). 값만 읽는다(수식 칸은 엑셀이 저장해 둔 값)."""
    ext = _ext(name)
    if ext in ("xls", "xlsb"):
        raise ValueError(f".{ext} 파일은 읽지 못합니다 — 엑셀에서 .xlsx나 CSV로 저장해 주세요.")
    if ext in ("csv", "txt", "tsv"):
        text = _decode(data)
        head = text[:8192]
        try:
            delim = csv.Sniffer().sniff(head, delimiters=",\t;|").delimiter
        except csv.Error:
            delim = "\t" if "\t" in head else ","
        return None, [], csv.reader(io.StringIO(text), delimiter=delim)
    if ext in ("xlsx", "xlsm"):
        from openpyxl import load_workbook

        try:
            wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        except Exception:
            raise ValueError("엑셀 파일을 열지 못했습니다 — 엑셀에서 다시 저장해 주세요.") from None
        names = list(wb.sheetnames)
        if sheet and sheet not in names:
            raise ValueError("고른 시트가 파일에 없습니다.")
        if not sheet:
            sheet = max(names, key=lambda n: (wb[n].max_row or 0, -names.index(n)))
        return sheet, names, (list(r) for r in wb[sheet].iter_rows(values_only=True))
    raise ValueError("엑셀(.xlsx·.xlsm)·CSV·TXT 파일만 읽습니다.")


def guess(heads, syn):
    """제목 칸 → {역할: 열}. 이름이 같으면 먼저, 아니면 이름 안에 든 세 글자 이상 낱말 가운데 긴 것. '상대 계정' 같은 열은 건너뜀."""
    order = list(syn)
    cand = []
    for j, h in enumerate(_hn(x) for x in heads):
        if not h or "상대" in h:
            continue
        for ri, r in enumerate(order):
            for w in syn[r]:
                if h == w:
                    cand.append((2, len(w), -ri, -j, j, r))
                elif len(w) >= 3 and w in h and "누계" not in h:
                    cand.append((1, len(w), -ri, -j, j, r))
    cand.sort(reverse=True)
    out, used = {}, set()
    for *_, j, r in cand:
        if r not in out and j not in used:
            out[r] = j
            used.add(j)
    return out


def _head(rows, syn, need):
    best, hi, hm = 0, None, {}
    for i, r in enumerate(rows):
        m = guess([_txt(v) for v in r], syn)
        if len(m) > best:
            best, hi, hm = len(m), i, m
    return (hi, hm) if best >= need else (None, {})


def _cols(heads, rows):
    out = []
    for j, h in enumerate(heads):
        ex = []
        for r in rows:
            t = _txt(r[j]) if j < len(r) else ""
            if t:
                ex.append(t[:24])
            if len(ex) >= 3:
                break
        if h or ex:
            out.append({"j": j, "head": h or f"{musio.col_letter(j)}열", "ex": ex})
    return out


def _words(s):
    return [w for w in (x.strip() for x in re.split(r"[,\n、;]+", str(s or ""))) if w]


def _dcword(t, extra_dr, extra_cr):
    n = _norm(t)
    if n in DRW or n in extra_dr:
        return "dr"
    if n in CRW or n in extra_cr:
        return "cr"
    return None


def _need(m):
    miss = [r for r in ("no", "date") if m.get(r) is None]
    if m.get("acct") is None and m.get("name") is None:
        miss.append("acct")
    if not ((m.get("dr") is not None and m.get("cr") is not None) or m.get("amt") is not None):
        miss.append("dr")
    return miss


class Ent:
    __slots__ = ("no", "d", "ed", "tm", "u", "a", "s", "dr", "cr", "ln", "ds")

    def __init__(self, no, d):
        self.no, self.d = no, d
        self.ed = self.tm = None
        self.u = self.a = self.s = ""
        self.dr = self.cr = 0.0
        self.ln = []
        self.ds = []


def read_je(name, data, cmap=None, o=None):
    """분개장 → 줄·전표. cmap(화면에서 고른 {역할: 열})이 없으면 제목으로 맞춘다. 꼭 있어야 할 열이 없으면 need만 채워 돌려준다."""
    o = o or _opts({})
    sheet, sheets, rows = _open(name, data, o.get("sheet") or None)
    head = list(itertools.islice(rows, HEAD_SCAN))
    hi, auto = _head(head, SYN, 3)
    if hi is None:
        raise ValueError("분개장의 제목 줄을 찾지 못했습니다 — 첫 30줄 안에 '전표번호·전표일자·계정과목·차변·대변' 같은 제목이 있어야 합니다.")
    heads = [_txt(v) for v in head[hi]]
    below = head[hi + 1:]
    xdr, xcr = {_norm(w) for w in _words(o.get("dc_dr"))}, {_norm(w) for w in _words(o.get("dc_cr"))}
    if not cmap:
        m = dict(auto)
        if m.get("amt") is not None and m.get("dc") is None and (m.get("dr") is None or m.get("cr") is None):
            for j in range(len(heads)):
                if j in m.values():
                    continue
                vals = [_txt(r[j]) for r in below if j < len(r) and _txt(r[j])]
                if len(vals) >= 3 and sum(1 for v in vals if _dcword(v, xdr, xcr)) >= 0.95 * len(vals):
                    m["dc"] = j
                    break
    else:
        m = {r: int(j) for r, j in cmap.items() if r in ROLES and j not in (None, "", -1) and 0 <= int(j) < max(len(heads), 1)}
    out = dict(sheet=sheet, sheets=sheets, head_row=hi + 1, cols=_cols(heads, below), map=m, need=_need(m))
    if out["need"]:
        return out
    J = dict(jno=m.get("no", -1), jdate=m.get("date", -1), jacct=m.get("acct", -1), jname=m.get("name", -1), jdr=m.get("dr", -1),
             jcr=m.get("cr", -1), jamt=m.get("amt", -1), jdc=m.get("dc", -1), jdesc=m.get("desc", -1), jed=m.get("edate", -1),
             jet=m.get("etime", -1), ju=m.get("user", -1), ja=m.get("appr", -1), js=m.get("src", -1), jp=m.get("party", -1))
    mode = "drcr" if J["jdr"] >= 0 and J["jcr"] >= 0 else ("dc" if J["jdc"] >= 0 else "signed")
    ents, eidx = [], {}
    L_e, L_a, L_dr, L_cr, L_ds, L_pt = array("i"), array("i"), array("d"), array("d"), [], []
    akey, a_code, a_name = {}, [], []
    inter = {}
    cnt = Counter()
    dcbad = Counter()
    cur = None

    def col(r, j):
        return r[j] if 0 <= j < len(r) else None

    for r in itertools.chain(below, rows):
        if not r:
            continue
        no = _txt(col(r, J["jno"]))
        d = _date(col(r, J["jdate"]))
        code = _txt(col(r, J["jacct"]))
        nm = _txt(col(r, J["jname"]))
        desc = _txt(col(r, J["jdesc"]))
        if not no and any(_plain(x) in TOTALW for x in (code, nm, desc, _txt(col(r, J["jdr"])), _txt(col(r, J["jamt"]))) if x) \
                and (d is None or (not code and (not nm or _plain(nm) in TOTALW))):
            cnt["total"] += 1
            continue
        bad = False
        if mode == "drcr":
            (a1, b1), (a2, b2) = _amt(col(r, J["jdr"])), _amt(col(r, J["jcr"]))
            dr, cr, bad = a1 or 0.0, a2 or 0.0, b1 or b2
        else:
            a, bad = _amt(col(r, J["jamt"]))
            a = a or 0.0
            if mode == "dc":
                w = _dcword(_txt(col(r, J["jdc"])), xdr, xcr)
                if w is None:
                    if a or code or nm:
                        dcbad[_txt(col(r, J["jdc"])) or "(빈칸)"] += 1
                    continue
                dr, cr = (a, 0.0) if w == "dr" else (0.0, a)
            else:
                dr, cr = (a, 0.0) if a >= 0 else (0.0, -a)
        if not no and not code and not nm and not dr and not cr and (d is None or not desc):
            continue
        if not no:
            if cur is not None and (d is None or d == ents[cur].d):
                e = cur
                cnt["inherit"] += 1
            else:
                cnt["unplaced"] += 1
                continue
        elif d is None:
            if cur is not None and ents[cur].no == no:
                e = cur
            else:
                cnt["nodate"] += 1
                continue
        else:
            k = (d, no)
            e = eidx.get(k)
            if e is None:
                e = len(ents)
                eidx[k] = e
                ents.append(Ent(no, d))
        cur = e
        if len(L_e) >= MAX_LINES:
            raise ValueError(f"줄이 너무 많습니다 — {MAX_LINES:,}줄까지 읽습니다. 기간을 나눠 넣어 주세요.")
        if bad:
            cnt["badamt"] += 1
        key = code or ("이름:" + _norm(nm) if nm else "")
        ai = akey.get(key)
        if ai is None:
            ai = akey[key] = len(a_code)
            a_code.append(code)
            a_name.append(nm)
        elif nm and not a_name[ai]:
            a_name[ai] = nm
        E = ents[e]
        E.ln.append(len(L_e))
        L_e.append(e)
        L_a.append(ai)
        L_dr.append(dr)
        L_cr.append(cr)
        L_ds.append(inter.setdefault(desc, desc))
        L_pt.append(inter.setdefault(p := _txt(col(r, J["jp"])), p))
        E.dr += dr
        E.cr += cr
        if desc and desc not in E.ds and len(E.ds) < 6:
            E.ds.append(desc)
        if J["jed"] >= 0 and E.ed is None:
            v = col(r, J["jed"])
            E.ed = _date(v)
            if E.tm is None:
                E.tm = _time(v)
        if J["jet"] >= 0 and E.tm is None:
            E.tm = _time(col(r, J["jet"]), digits=True)
        for attr, j in (("u", J["ju"]), ("a", J["ja"]), ("s", J["js"])):
            if j >= 0 and not getattr(E, attr):
                t = _txt(col(r, j))
                if t:
                    setattr(E, attr, inter.setdefault(t, t))
    if not ents and dcbad:
        out.update(need=["dcval"], dcbad=dcbad.most_common(20))
        return out
    if not ents:
        raise ValueError("읽은 분개 줄이 없습니다 — 열 맞추기와 제목 줄을 확인해 주세요.")
    out.update(mode=mode, ents=ents, L_e=L_e, L_a=L_a, L_dr=L_dr, L_cr=L_cr, L_ds=L_ds, L_pt=L_pt, a_code=a_code, a_name=a_name,
               cnt=dict(cnt), dcbad=dcbad.most_common(20), has=dict(desc=J["jdesc"] >= 0, ed=J["jed"] >= 0,
                                                                    tm=any(x.tm is not None for x in ents), user=J["ju"] >= 0,
                                                                    appr=J["ja"] >= 0, src=J["js"] >= 0, code=J["jacct"] >= 0))
    return out


def tb_cols(head, hi, auto, tmap=None):
    """시산표 제목 줄 → (열 지도, 본문 시작 줄 번호, 제목들, 양식). 합계잔액시산표(차변 잔액·합계 | 계정과목 | 대변 합계·잔액)는
    계정과목 열 왼쪽을 차변으로 읽는다. tmap(사용자가 고른 열)이 있으면 그것을 쓴다. ⑮ acctmap도 쓴다."""
    heads = [_txt(v) for v in head[hi]]
    start = hi + 1
    layout = ""
    if not tmap:
        sub = [_hn(_txt(v)) for v in head[hi + 1]] if hi + 1 < len(head) else []
        two = sum(1 for x in sub if x in ("잔액", "합계")) >= 2
        one = sum(1 for x in (_hn(h) for h in heads) if x in ("잔액", "합계")) >= 2
        jn = auto.get("name", auto.get("acct"))
        if (two or one) and jn is not None:
            labels = sub if two else [_hn(h) for h in heads]
            m = {k: v for k, v in auto.items() if k in ("acct", "name")}
            for j, x in enumerate(labels):
                if x == "잔액":
                    m["cdr" if j < jn else "ccr"] = j
                elif x == "합계":
                    m["tdr" if j < jn else "tcr"] = j
            auto, layout = m, "합계잔액"
            if two:
                start = hi + 2
                heads = [(h + " " + _txt(head[hi + 1][j]) if j < len(head[hi + 1]) else h).strip() for j, h in enumerate(heads)]
        m = auto
    else:
        m = {r: int(j) for r, j in tmap.items() if r in TB_ROLES and j not in (None, "", -1) and 0 <= int(j) < max(len(heads), 1)}
    return m, start, heads, layout


def read_tb(name, data, tmap=None, o=None):
    """시산표 → {계정 키: 값들}. 합계잔액시산표(차변 잔액·합계 | 계정과목 | 대변 합계·잔액)는 계정과목 열 왼쪽을 차변으로 읽는다."""
    o = o or _opts({})
    sheet, sheets, rows = _open(name, data, o.get("tbsheet") or None)
    head = list(itertools.islice(rows, HEAD_SCAN))
    hi, auto = _head(head, TB_SYN, 2)
    if hi is None:
        raise ValueError("시산표의 제목 줄을 찾지 못했습니다 — 첫 30줄 안에 '계정과목·차변·대변·잔액' 같은 제목이 있어야 합니다.")
    m, start, heads, layout = tb_cols(head, hi, auto, tmap)
    body = head[start:]
    out = dict(sheet=sheet, sheets=sheets, head_row=hi + 1, cols=_cols(heads, body), map=m, layout=layout, rows={}, bad=0)
    if m.get("acct") is None and m.get("name") is None:
        out["need"] = ["acct"]
        return out
    if not any(m.get(k) is not None for k in ("tdr", "close", "cdr")):
        out["need"] = ["tdr"]
        return out
    out["need"] = []
    grp = ""
    for r in itertools.chain(body, rows):
        if not r:
            continue
        code = _txt(r[m["acct"]]) if m.get("acct") is not None and m["acct"] < len(r) else ""
        nm = _txt(r[m["name"]]) if m.get("name") is not None and m["name"] < len(r) else ""
        head = nm and not (_plain(nm) in TOTALW or _plain(nm).endswith(("합계", "총계", "소계")))
        if m.get("acct") is not None:
            if not code:
                grp = nm if head else grp
                continue
        elif not nm or nm[:1] in "<[【(〈《" or _plain(nm) in TOTALW or _plain(nm).endswith("합계"):
            grp = nm if head else grp
            continue
        vals = {}
        for k in ("open", "tdr", "tcr", "close", "cdr", "ccr"):
            j = m.get(k)
            if j is None:
                continue
            v, b = _amt(r[j] if j < len(r) else None)
            if b:
                out["bad"] += 1
            vals[k] = v or 0.0
        key = code or ("이름:" + _norm(nm))
        t = out["rows"].setdefault(key, dict(code=code, name=nm, grp=grp, **{k: 0.0 for k in vals}))
        for k, v in vals.items():
            t[k] = t.get(k, 0.0) + v
    return out


def _opts(x):
    o = dict(DEFAULTS)
    o.update({k: v for k, v in (x or {}).items() if k in DEFAULTS and v is not None})
    for k in ("near", "rare_acct", "rare_user", "h_from", "h_to", "short", "rev", "g_hi", "g_mid"):
        try:
            o[k] = int(float(str(o[k]).replace(",", "")))
        except ValueError:
            raise ValueError(f"기준값 '{k}'를 숫자로 넣어 주세요.") from None
    for k in ("unit", "big"):
        s = str(o[k] if o[k] is not None else "").replace(",", "").strip()
        if s == "":
            o[k] = None
            continue
        try:
            o[k] = float(s)
        except ValueError:
            raise ValueError("금액 기준값은 숫자로 넣어 주세요.") from None
    for k in ("start", "end"):
        s = str(o[k] or "").strip()
        if s:
            d = _date(s)
            if d is None:
                raise ValueError("회계기간은 2025-12-31처럼 넣어 주세요.")
            o[k] = d
        else:
            o[k] = None
    if o["start"] and o["end"] and o["start"] > o["end"]:
        raise ValueError("회계기간 시작이 끝보다 늦습니다.")
    if not 0 <= o["h_from"] < o["h_to"] <= 24:
        raise ValueError("업무시간은 0~24시 사이에서 시작이 끝보다 빠르게 넣어 주세요.")
    if not 1 <= o["g_mid"] <= o["g_hi"] <= 9:
        raise ValueError("등급 기준은 1 ≤ 중 ≤ 고 ≤ 9로 넣어 주세요.")
    o["manual"] = [str(v) for v in (o["manual"] or [])]
    offs = set()
    for w in _words(o["off"]):
        d = _date(w)
        if d is None:
            raise ValueError(f"쉬는 날 '{w}'을 2025-05-01처럼 넣어 주세요.")
        offs.add(d.isoformat())
    o["offs"] = offs
    return o


def _rule(code, o):
    big = "기준 금액" if o.get("big") is None else f"{o['big']:,.0f}"
    unit = "-" if not o.get("unit") else f"{o['unit']:,.0f}"
    return SCN[code]["rule"].format(near=o["near"], h_from=o["h_from"], h_to=o["h_to"], short=o["short"], words=", ".join(_words(o["words"])) or "(없음)",
                                    unit=unit, rare_acct=o["rare_acct"], rare_user=o["rare_user"], big=big, rev=o["rev"],
                                    manual=", ".join(o["manual"]) or "(고르지 않음)")


def _isrev(n):
    n = _norm(n)
    return bool(n) and ("매출" in n or n.endswith("수익")) and not any(x in n for x in REV_NOT)


def _sig(e, L_a, L_dr, L_cr, swap=False):
    agg = {}
    for i in e.ln:
        a = agg.setdefault(L_a[i], [0.0, 0.0])
        a[0] += L_dr[i]
        a[1] += L_cr[i]
    return tuple(sorted((k, round(v[1], 2), round(v[0], 2)) if swap else (k, round(v[0], 2), round(v[1], 2)) for k, v in agg.items()))


def analyze(J, T, o):
    ents, L_a, L_dr, L_cr, L_ds = J["ents"], J["L_a"], J["L_dr"], J["L_cr"], J["L_ds"]
    a_code, a_name = J["a_code"], list(J["a_name"])
    has = dict(J["has"])
    start, end = o["start"], o["end"]
    n = len(ents)
    if T and T.get("rows") and not T.get("need"):
        byc = {t["code"]: t["name"] for t in T["rows"].values() if t.get("code")}
        for i, c in enumerate(a_code):
            if c and not a_name[i] and byc.get(c):
                a_name[i] = byc[c]
    has["names"] = any(a_name)
    blank = {i for i, (c, nm) in enumerate(zip(a_code, a_name)) if not c and not nm}
    isrev = [_isrev(nm) for nm in a_name]
    normal = [any(x in _norm(nm) for x in NORMAL_DR) for nm in a_name]
    closing = [_norm(nm) in CLOSING for nm in a_name]
    inper = [(start is None or e.d >= start) and (end is None or e.d <= end) for e in ents]
    inp = [k for k in range(n) if inper[k]]
    use_a, use_u = Counter(), Counter()
    for k in inp:
        e = ents[k]
        for a in {L_a[i] for i in e.ln}:
            use_a[a] += 1
        if e.u:
            use_u[e.u] += 1
    words = _words(o["words"])
    unit = o["unit"] or 0
    offs = set(OFF) | o["offs"]
    manual = set(o["manual"])
    near, rev = o["near"], o["rev"]
    hf, ht = o["h_from"] * 60, o["h_to"] * 60
    mask = array("i", [0]) * n
    post = {}
    if end and rev > 0:
        for k, e in enumerate(ents):
            if end < e.d <= end + dt.timedelta(days=rev):
                post.setdefault(_sig(e, L_a, L_dr, L_cr, swap=True), []).append(k)
    dup = {}
    for k in range(n):
        e = ents[k]
        m = 0
        if abs(e.dr - e.cr) >= 1:
            m |= BIT["S01"]
        if not inper[k]:
            mask[k] = m | BIT["S02"]
            continue
        ln = e.ln
        if any(L_a[i] in blank for i in ln):
            m |= BIT["S03"]
        if end:
            if 0 <= (end - e.d).days < near:
                m |= BIT["S04"]
            if e.ed and e.ed > end:
                m |= BIT["S05"]
        day, skip_me = (e.ed, False) if e.ed else (e.d, True)
        if not (skip_me and (day + dt.timedelta(days=1)).day == 1):
            if day.weekday() >= 5 or day.isoformat() in offs:
                m |= BIT["S07"]
        if e.tm is not None and not hf <= e.tm < ht:
            m |= BIT["S08"]
        if has["desc"]:
            if not any(len(re.sub(r"[\W_]+", "", x)) > o["short"] for x in e.ds):
                m |= BIT["S09"]
            if words and any(w in x for x in e.ds for w in words):
                m |= BIT["S10"]
        if unit > 0:
            for i in ln:
                x = abs(L_dr[i] or L_cr[i])
                if x >= unit:
                    xi = round(x)
                    if abs(x - xi) < 1e-6 and xi % unit == 0:
                        m |= BIT["S11"]
                        break
        if any(use_a[L_a[i]] <= o["rare_acct"] for i in ln):
            m |= BIT["S12"]
        if e.u and use_u[e.u] <= o["rare_user"]:
            m |= BIT["S13"]
        if e.u and e.a and e.u == e.a:
            m |= BIT["S14"]
        if has["names"] and not any(closing[L_a[i]] for i in ln):
            if any(L_cr[i] > 0 and isrev[L_a[i]] for i in ln) and any(L_dr[i] > 0 and not isrev[L_a[i]] and not normal[L_a[i]] for i in ln):
                m |= BIT["S15"]
            if any(L_dr[i] > 0 and isrev[L_a[i]] for i in ln):
                m |= BIT["S16"]
        if o["big"] is not None and max(e.dr, e.cr) >= o["big"]:
            m |= BIT["S17"]
        if manual and e.s in manual:
            m |= BIT["S18"]
        if m & BIT["S05"] and m & BIT["S09"]:
            m |= BIT["S06"]
        if post and end and 0 <= (end - e.d).days < rev and _sig(e, L_a, L_dr, L_cr) in post:
            m |= BIT["S19"]
        dup.setdefault((e.d, _sig(e, L_a, L_dr, L_cr), tuple(sorted(e.ds))), []).append(k)
        mask[k] = m
    for ks in dup.values():
        if len(ks) > 1:
            for k in ks:
                mask[k] |= BIT["S20"]
    seen, why = {}, {}

    def no(c, w):
        seen[c], why[c] = False, w

    for c in SCN:
        seen[c], why[c] = True, ""
    if not (start or end):
        no("S02", "회계기간을 넣지 않음")
    if not end:
        for c in ("S04", "S05", "S06", "S19"):
            no(c, "회계기간 끝을 넣지 않음")
    if not has["ed"]:
        for c in ("S05", "S06"):
            no(c, "입력일 열이 없음")
    if not has["ed"]:
        why["S07"] = "입력일 열이 없어 전표일자로 봄 (그 달 마지막 날은 뺌)"
    if not has["tm"]:
        no("S08", "입력 시각이 없음 (입력일 칸에 시각이 없고 시각 열도 없음)")
    if not has["desc"]:
        for c in ("S06", "S09", "S10"):
            no(c, "적요 열이 없음")
    elif not words:
        no("S10", "주의 낱말을 넣지 않음")
    if not unit:
        no("S11", "끝자리 단위를 넣지 않음")
    if not has["user"]:
        no("S13", "입력자 열이 없음")
    if not (has["user"] and has["appr"]):
        no("S14", "입력자·승인자 열이 둘 다 있어야 함")
    if not has["names"]:
        for c in ("S15", "S16"):
            no(c, "계정과목 이름이 없음 — 시산표를 넣으면 계정코드로 이름을 이어 봄")
    if o["big"] is None:
        no("S17", "기준 금액을 넣지 않음")
    if not has["src"]:
        no("S18", "전표 구분 열이 없음")
    elif not manual:
        no("S18", "수기로 볼 전표 구분 값을 고르지 않음")
    if end and seen["S19"]:
        if rev <= 0:
            no("S19", "되돌림 날 수를 넣지 않음")
        elif not post:
            no("S19", f"파일에 회계기간 끝 뒤 {rev}일 안 전표가 없음")
    if seen["S07"]:
        days = [ents[k].ed or ents[k].d for k in inp]
        if days and (min(days).isoformat() < OFF_FROM or max(days).isoformat() > OFF_TO):
            why["S07"] = (why["S07"] + " · " if why["S07"] else "") + f"쉬는 날 표({OFF_FROM}~{OFF_TO}) 밖 날짜는 주말만 봄"
    iseen = {I: any(seen[s] for s in v["sc"]) for I, v in IND.items()}
    ibits = sum(IBIT[I] for I in IND if iseen[I])
    score = array("b", [0]) * n
    for k in inp:
        mk = mask[k] & ibits
        if mk:
            score[k] = sum(1 for I in IND if mk & IBIT[I])

    def grade(s):
        return "고" if s >= o["g_hi"] else "중" if s >= o["g_mid"] else "저" if s >= 1 else ""

    amt = [max(e.dr, e.cr) for e in ents]
    sc_rows = []
    for c, S in SCN.items():
        ks = [k for k in range(n) if mask[k] & BIT[c]] if seen[c] else []
        sc_rows.append(dict(code=c, t=S["t"], ref=S["ref"], rule=_rule(c, o), seen=seen[c], why=why[c], n=len(ks), amt=sum(amt[k] for k in ks)))
    ind_rows = []
    for I, v in IND.items():
        ks = [k for k in inp if mask[k] & IBIT[I]] if iseen[I] else []
        part = [why[s] for s in v["sc"] if not seen[s]] if iseen[I] else []
        ind_rows.append(dict(code=I, t=v["t"], ref=v["ref"], sc=list(v["sc"]), seen=iseen[I],
                             why=("; ".join(sorted({why[s] for s in v["sc"]})) if not iseen[I] else ("일부만 봄 — " + "; ".join(part) if part else "")),
                             n=len(ks), amt=sum(amt[k] for k in ks)))
    gr = OrderedDict((g, dict(n=0, amt=0.0)) for g in ("고", "중", "저", ""))
    for k in inp:
        g = gr[grade(score[k])]
        g["n"] += 1
        g["amt"] += amt[k]
    bc = [0] * 10
    for k in inp:
        for i in ents[k].ln:
            x = abs(L_dr[i] or L_cr[i])
            if x >= 10:
                bc[int(f"{x:.6e}"[0])] += 1
    nb = sum(bc)
    brow, mad = [], None
    if nb:
        mad = 0.0
        for d in range(1, 10):
            exp = math.log10(1 + 1 / d)
            act = bc[d] / nb
            mad += abs(act - exp)
            brow.append([d, bc[d], act, exp])
        mad /= 9
    verdict = next((s for lim, s in NIGRINI if mad is not None and mad <= lim), "따르지 않음") if mad is not None else ""
    tb = (dict(error=T["error"]) if T.get("error") else _tbcheck(J, T, inp, a_name)) if T else None
    dmin = min(e.d for e in ents)
    dmax = max(e.d for e in ents)
    totdr = sum(ents[k].dr for k in inp)
    totcr = sum(ents[k].cr for k in inp)
    srcv = Counter(e.s for e in ents if e.s).most_common(30)
    return dict(mask=mask, score=score, grade=grade, amt=amt, inp=inp, a_name=a_name, scn=sc_rows, ind=ind_rows, iseen=iseen,
                grades=[dict(g=g or "해당 없음", **v) for g, v in gr.items()], seen_n=sum(iseen.values()),
                benford=dict(n=nb, rows=brow, mad=mad, verdict=verdict), tb=tb, range=dict(min=dmin.isoformat(), max=dmax.isoformat()),
                basic=dict(lines=len(J["L_e"]), ents=n, inper=len(inp), out=n - len(inp), dr=totdr, cr=totcr,
                           unbalanced=sum(1 for k in range(n) if mask[k] & BIT["S01"]), **J["cnt"]),
                srcvals=srcv, has=has)


def _tbcheck(J, T, inp, a_name):
    """분개장으로 다시 만든 계정별 차변·대변 합계 ↔ 시산표."""
    if T.get("need"):
        return dict(need=T["need"], cols=T["cols"], map=T["map"], sheet=T["sheet"], sheets=T["sheets"], layout=T.get("layout", ""))
    ents, L_a, L_dr, L_cr, a_code = J["ents"], J["L_a"], J["L_dr"], J["L_cr"], J["a_code"]
    m = T["map"]
    bycode = m.get("acct") is not None and any(a_code)
    if not bycode and (m.get("name") is None or not any(a_name)):
        return dict(need=[], cols=T["cols"], map=m, sheet=T["sheet"], sheets=T["sheets"], layout=T.get("layout", ""), rows=[], cnt={},
                    say="시산표와 분개장에 같은 계정 열(둘 다 계정코드나 둘 다 계정과목)이 없어 맞춰 보지 못함")
    je = {}
    for k in inp:
        for i in ents[k].ln:
            a = L_a[i]
            key = a_code[a] if bycode else ("이름:" + _norm(a_name[a]) if a_name[a] else "")
            if not key:
                continue
            v = je.setdefault(key, [0.0, 0.0, a])
            v[0] += L_dr[i]
            v[1] += L_cr[i]
    rows = T["rows"] if bycode else {("이름:" + _norm(t["name"])): t for t in T["rows"].values() if t["name"]}
    has_t = m.get("tdr") is not None and m.get("tcr") is not None
    has_c = m.get("close") is not None
    has_cc = m.get("cdr") is not None or m.get("ccr") is not None
    out, cnt = [], Counter()
    for key in sorted(set(je) | set(rows)):
        jd, jc, ai = je.get(key, (0.0, 0.0, None))
        t = rows.get(key)
        code = t["code"] if t else a_code[ai]
        nm = (t["name"] if t else "") or (a_name[ai] if ai is not None else "")
        r = dict(code=code, name=nm, jdr=jd, jcr=jc, tdr=None, tcr=None, bal=None, res="일치", why="", diff=0.0)
        if t is None:
            if abs(jd) < 1 and abs(jc) < 1:
                continue
            r.update(res="시산표에 없음", why="분개장에만 있는 계정", diff=jd - jc)
        elif has_t:
            r.update(tdr=t.get("tdr", 0.0), tcr=t.get("tcr", 0.0))
            dd, dc = jd - r["tdr"], jc - r["tcr"]
            if abs(dd) >= 1 or abs(dc) >= 1:
                if key not in je:
                    r.update(res="분개 없음", why="시산표에만 금액이 있음", diff=-(r["tdr"] - r["tcr"]))
                elif (abs(dd) >= 1) != (abs(dc) >= 1) and T.get("layout") == "합계잔액" and pl_acct(nm, t.get("grp", "")):
                    r.update(res="불일치", why=f"{'차변' if abs(dd) >= 1 else '대변'}만 {abs(dd if abs(dd) >= 1 else dc):,.0f} 다름 — "
                                             f"{pl_acct(nm, t.get('grp', ''))}이라 전기이월이 없음 (분개 − 시산표)", diff=dd - dc)
                elif (abs(dd) >= 1) != (abs(dc) >= 1) and T.get("layout") == "합계잔액":
                    r.update(res="이월 차이", why=f"{'차변' if abs(dd) >= 1 else '대변'}만 {abs(dd if abs(dd) >= 1 else dc):,.0f} 다름 — 합계에 전기이월이 들어 있으면 이렇게 나옴", diff=dd if abs(dd) >= 1 else dc)
                else:
                    r.update(res="불일치", why=f"차변 차이 {dd:,.0f} · 대변 차이 {dc:,.0f} (분개 − 시산표)", diff=dd - dc)
        else:
            net = jd - jc
            if has_c:
                bal = t.get("close", 0.0) - t.get("open", 0.0)
                r["bal"] = bal
                ok = abs(bal - net) < 1 or abs(bal + net) < 1
                what = "기말 − 기초" if m.get("open") is not None else "기말"
            elif has_cc:
                bal = t.get("cdr", 0.0) - t.get("ccr", 0.0)
                r["bal"] = bal
                ok = abs(bal - net) < 1
                what = "차변잔액 − 대변잔액"
            else:
                ok, what, bal = True, "", 0.0
            if not ok:
                if key not in je:
                    r.update(res="분개 없음", why=f"시산표 {what} {bal:,.0f}", diff=-bal)
                else:
                    r.update(res="불일치", why=f"분개 순증감(차변 − 대변) {net:,.0f} · 시산표 {what} {bal:,.0f}", diff=net - bal)
        cnt[r["res"]] += 1
        if r["res"] != "일치":
            out.append(r)
    say = ""
    if not has_t and (has_c or has_cc) and m.get("open") is None:
        say = "기초 열이 없어 기말 잔액과 분개 순증감을 견줌 — 분개장에 전기이월 전표가 없으면 재무상태표 계정은 기초만큼 다르게 나옴"
    if T.get("layout") == "합계잔액":
        say = ("합계잔액시산표로 읽음(계정과목 왼쪽 = 차변 잔액·합계, 오른쪽 = 대변 합계·잔액). 합계에 전기이월이 들어 있으면 한쪽만 다른 계정을 '이월 차이'로 따로 셈"
               " — 손익 계정(손익 쪽 묶음 제목 아래이거나 …비·…수익·…손실 같은 이름)은 전기이월이 없어 '불일치'로 셈")
    tot = dict(jdr=sum(v[0] for v in je.values()), jcr=sum(v[1] for v in je.values()))
    if has_t:
        tot.update(tdr=sum(t.get("tdr", 0.0) for t in rows.values()), tcr=sum(t.get("tcr", 0.0) for t in rows.values()))
    out.sort(key=lambda r: -abs(r["diff"]))
    return dict(need=[], cols=T["cols"], map=m, sheet=T["sheet"], sheets=T["sheets"], layout=T.get("layout", ""), by="계정코드" if bycode else "계정과목",
                rows=out[:500], more=max(0, len(out) - 500), cnt=dict(cnt), tot=tot, say=say, bad=T.get("bad", 0), allrows=out)


def _rec(k, J, A):
    e = J["ents"][k]
    L_a, L_dr, L_cr, L_ds, L_pt = J["L_a"], J["L_dr"], J["L_cr"], J["L_ds"], J["L_pt"]
    mk, sc = A["mask"][k], A["score"][k]
    return dict(k=f"{e.d.isoformat()}|{e.no}", no=e.no, d=e.d.isoformat(), ed=e.ed.isoformat() if e.ed else "",
                tm=("%02d:%02d" % divmod(e.tm, 60)) if e.tm is not None else "", u=e.u, a=e.a, s=e.s, dr=e.dr, cr=e.cr, n=len(e.ln),
                ds=" / ".join(e.ds)[:160], sc=[c for c in SCN if mk & BIT[c]], ind=[I for I in IND if A["iseen"][I] and mk & IBIT[I]],
                score=sc, g=A["grade"](sc) if k in A["inp_set"] else "기간 밖",
                ln=[[J["a_code"][L_a[i]], A["a_name"][L_a[i]], L_dr[i], L_cr[i], L_ds[i], L_pt[i]] for i in e.ln[:LINES_PER]],
                more=max(0, len(e.ln) - LINES_PER))


def run(st):
    t0 = time.time()
    o = _opts(st.get("opts") or {})
    fid = str(st.get("id") or "")
    je = st.get("je")
    if je:
        data = _b64(je.get("b64"))
        F = dict(je=(str(je.get("name") or "분개장"), data), tb=None, cache=None)
        fid = f"{int(time.time() * 1000):x}"
        _FILES[fid] = F
        while len(_FILES) > KEEP:
            _FILES.popitem(last=False)
    else:
        F = _FILES.get(fid)
        if F is None:
            raise ValueError("넣은 파일이 메모리에 없습니다 — 분개장 파일을 다시 넣어 주세요 (대시보드를 다시 켜면 지워집니다).")
    if st.get("tb"):
        F["tb"] = (str(st["tb"].get("name") or "시산표"), _b64(st["tb"].get("b64")))
    elif st.get("tb_clear"):
        F["tb"] = None
    cmap = st.get("map") or None
    sig = json.dumps([cmap, o["sheet"], o["dc_dr"], o["dc_cr"]], sort_keys=True, default=str)
    if F.get("cache") and F["cache"][0] == sig:
        J = F["cache"][1]
    else:
        J = read_je(*F["je"], cmap=cmap, o=o)
        F["cache"] = (sig, J) if not J["need"] else None
    base = dict(id=fid, file=dict(name=F["je"][0], sheet=J["sheet"], sheets=J["sheets"], head_row=J["head_row"]), cols=J["cols"],
                map=J["map"], need=J["need"], roles=list(ROLES.items()), tbroles=list(TB_ROLES.items()))
    if J["need"] == ["dcval"]:
        base["dcbad"] = J["dcbad"]
        base["say"] = ("차대 구분 값을 몰라 줄을 하나도 읽지 못했습니다: " + ", ".join(f"'{v}' {k:,}줄" for v, k in J["dcbad"][:6]) +
                       " — 기준값의 '차변 값'·'대변 값'에 넣고 다시 분석해 주세요")
        return base
    if J["need"]:
        base["say"] = "꼭 있어야 할 열을 찾지 못했습니다 — 아래 열 맞추기에서 골라 주세요: " + ", ".join(
            {"no": "전표번호", "date": "전표일자", "acct": "계정코드나 계정과목", "dr": "차변·대변 (또는 금액)"}[r] for r in J["need"])
        return base
    T = None
    if F.get("tb"):
        try:
            T = read_tb(*F["tb"], tmap=st.get("tbmap") or None, o=o)
        except ValueError as ex:
            T = dict(error=str(ex))
    A = analyze(J, T, o)
    A["inp_set"] = set(A["inp"])
    n = len(J["ents"])
    order = sorted((k for k in A["inp"] if A["score"][k] > 0), key=lambda k: (-A["score"][k], -A["amt"][k], J["ents"][k].d, J["ents"][k].no))
    pick = list(order[:SHOW])
    have = set(pick)
    for c in SCN:
        ks = sorted((k for k in range(n) if A["mask"][k] & BIT[c]), key=lambda k: -A["amt"][k])[:PER_SC]
        for k in ks:
            if k not in have:
                have.add(k)
                pick.append(k)
    rid = f"{fid}-{int(time.time() * 1000) % 100000:x}"
    made = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    warn = []
    c = J["cnt"]
    if c.get("unplaced"):
        warn.append(f"전표번호가 비었는데 바로 위 줄과 전표일자가 달라 읽지 않은 줄 {c['unplaced']:,}개")
    if c.get("nodate"):
        warn.append(f"전표일자를 읽지 못한 줄 {c['nodate']:,}개 — 연도가 앞인 날짜(2025-03-15·20250315)만 읽습니다")
    if c.get("badamt"):
        warn.append(f"금액을 숫자로 읽지 못한 줄 {c['badamt']:,}개 (0원으로 둠)")
    if J["dcbad"]:
        warn.append("차대 구분 값을 몰라 읽지 않은 줄: " + ", ".join(f"'{v}' {k:,}줄" for v, k in J["dcbad"][:6]) + " — 기준값의 '차변 값·대변 값'에 넣어 주세요")
    if J["mode"] == "signed":
        warn.append("차변·대변 열이나 차대 구분 열이 없어 금액 한 열을 +면 차변, −면 대변으로 읽음 — 차대 구분 열이 따로 있으면 열 맞추기에서 고르세요")
    if A["basic"]["unbalanced"]:
        warn.append(f"차변·대변 합계가 다른 전표 {A['basic']['unbalanced']:,}개 (S01) — 열 맞추기가 틀려도 이렇게 나옵니다")
    full = dict(J=J, A=A, o=o, made=made, file=base["file"], tbname=F["tb"][0] if F.get("tb") else "", warn=warn)
    _LAST[rid] = full
    while len(_LAST) > KEEP:
        _LAST.popitem(last=False)
    tb = A["tb"]
    if tb:
        tb = {k: v for k, v in tb.items() if k != "allrows"}
        tb["name"] = F["tb"][0]
    oo = {k: (v.isoformat() if isinstance(v, dt.date) else v) for k, v in o.items() if k != "offs"}
    base.update(rid=rid, made=made, secs=round(time.time() - t0, 1), opts=oo, warn=warn, basic=A["basic"], range=A["range"],
                ind=A["ind"], scn=A["scn"], grades=A["grades"], seen_n=A["seen_n"], benford=A["benford"], tb=tb,
                srcvals=A["srcvals"], dcbad=J["dcbad"], mode=J["mode"], has=A["has"],
                entries=[_rec(k, J, A) for k in pick], ranked=len(order))
    return base


def _b64(x):
    try:
        data = base64.b64decode(x or "", validate=True)
    except ValueError:
        raise ValueError("파일을 받지 못했습니다 — 다시 넣어 주세요.") from None
    if not data:
        raise ValueError("빈 파일입니다.")
    if len(data) > MAX_BYTES:
        raise ValueError(f"파일이 너무 큽니다 — {MAX_BYTES // 1048576}MB까지 읽습니다. CSV로 저장하거나 기간을 나눠 넣어 주세요.")
    return data


def criteria():
    o = _opts({})
    return {
        "checked": CHECKED,
        "isa": ISA,
        "roles": [dict(key=k, name=v, need=("꼭" if k in ("no", "date") else "계정코드·계정과목 중 하나" if k in ("acct", "name") else
                                            "차변·대변 두 열, 또는 금액(+ 차대 구분)" if k in ("dr", "cr", "amt", "dc") else "있으면"),
                       ex=" · ".join(SYN[k][:4])) for k, v in ROLES.items()],
        "scn": [dict(code=c, t=S["t"], ref=S["ref"], rule=_rule(c, o), ind=next((I for I, v in IND.items() if c in v["sc"]), "")) for c, S in SCN.items()],
        "ind": [dict(code=I, t=v["t"], sc=list(v["sc"]), ref=v["ref"]) for I, v in IND.items()],
        "grade": f"지표마다 1점 — 전표의 점수는 본 지표 가운데 걸린 수(0~9). 고 = {o['g_hi']}점 이상, 중 = {o['g_mid']}점 이상, 저 = 1점 이상 (기준값에서 바꿈). "
                 "파일에 없는 열·넣지 않은 기준값에 기대는 지표는 '못 봄'으로 두고 점수에 넣지 않음 — 결과 위에 본 지표 수를 적음",
        "read": [
            "제목 줄: 첫 30줄 가운데 아는 제목이 가장 많은 줄(3개 이상). 회사마다 열 이름이 달라 결과 위 '열 맞추기'에서 바꿀 수 있음",
            "전표 하나 = 전표일자 + 전표번호 (날마다 번호를 새로 매기는 ERP도 갈림)",
            "전표번호가 빈 줄은 바로 위 줄과 같은 전표로 읽음(번호를 첫 줄에만 적는 양식) — 위 줄과 전표일자가 다르면 읽지 않고 셈",
            "전표번호가 비고 합계·소계·월계·누계·이월이라 적힌 줄은 뺌 — 전표일자가 적힌 줄(월말 날짜를 단 월계)도 계정 칸이 비었거나 계정 칸에 그 말이 있으면 뺌",
            "금액: 차변·대변 두 열, 또는 금액 + 차대 구분 열(차변·차·D·DR·Debit / 대변·대·C·CR·Credit — 다른 값은 기준값에서 넣음), "
            "또는 금액 한 열(+면 차변, −면 대변)",
            "날짜: 연도가 앞인 글(2025-03-15·2025.3.15·20250315)과 엑셀 날짜만 — 일·월이 앞인 글은 읽지 않고 줄 수를 알림",
            "입력 시각: 입력일 칸에 시각이 같이 있거나 시각 열이 있을 때. 0시 0분 0초는 '시각 없음'으로 봄",
            "계정: 계정코드가 있으면 코드로, 없으면 계정과목 이름으로 가름. 분개장에 이름이 없으면 시산표의 이름을 코드로 이음",
            "회계기간을 넣으면 기간 밖 전표(S02)는 점수·시산표 대사에서 뺌",
            f".xls·.xlsb는 읽지 않음(.xlsx나 CSV로 저장). {MAX_BYTES // 1048576}MB·{MAX_LINES:,}줄까지",
        ],
        "tb": [
            "계정코드가 둘 다 있으면 코드로, 아니면 계정과목 이름(띄어쓰기 뺌)으로 맞춤. 1원 미만 차이는 일치",
            "기간 차변·대변 열이 있으면 계정마다 분개 차변·대변 합계와 견줌",
            "없으면 (기말 − 기초)를 분개 순증감(차변 − 대변)과 견줌 — 잔액을 계정 성격대로 적는 시산표가 있어 부호가 반대여도 일치. 기초 열이 없으면 기말과 견줌",
            "차변잔액·대변잔액 열은 차변잔액 − 대변잔액으로 읽음",
            "합계잔액시산표(차변 잔액·합계 | 계정과목 | 대변 합계·잔액): 계정과목 열 왼쪽이 차변, 오른쪽이 대변. 합계에 전기이월이 들어 있어 한쪽만 다른 계정은 '이월 차이'로 따로 셈. "
            "다만 손익 계정은 전기이월이 없어 한쪽만 달라도 '불일치' — 손익 계정은 시산표의 손익 쪽 묶음 제목(매출·원가·판매비와관리비·영업외·법인세 등) 아래이거나 "
            "이름이 …비·…비용·…원가·…수익·…이익·…손실·…매출·…급여·…수수료 등으로 끝나는 계정 (미지급·선급·미수·선수·이연으로 시작하거나 …누계액·…잉여금·…충당금으로 끝나는 계정, 개발비는 뺌)",
            "계정코드 열이 있으면 코드가 빈 줄(묶음 합계)은 뺌. 없으면 < >·[ ]로 싼 이름과 합계·소계 줄을 뺌",
        ],
        "benford": "기간 안 분개 줄 금액(10원 이상)의 첫 자리 분포를 벤포드 기대 분포 log10(1 + 1/d)와 견줌. 판정은 평균절대편차(MAD) — "
                   "0.006 이하 가까이 따름 · 0.012 이하 따르는 편 · 0.015 이하 겨우 따름 · 그보다 크면 따르지 않음 (Nigrini, 『Benford's Law』(2012) 표 7.1). "
                   "참고용 — 건수가 적으면 판정이 흔들림(내 해석)",
        "skip": [
            "전표번호 빠짐·건너뜀 — 회사마다 번호 매기는 법이 달라 보지 않음",
            "같은 끝자리가 되풀이되는 금액(A43 특징 (e)의 뒷부분)",
            "계정의 성격(복잡한 거래·유의적 추정·회사 간 거래 — A43 '계정의 성격과 복잡성')은 계정 이름만으로 가릴 수 없어 보지 않음 — 감사인이 고른 계정은 목록에서 계정으로 찾아봄",
            "승인 한도 바로 아래 금액 — 회사의 승인 한도를 몰라 보지 않음",
            "전표 내용이 맞는지(증빙) — 시나리오는 볼 전표를 고르는 것이고 부정이라는 뜻이 아님",
        ],
        "off": dict(frm=OFF_FROM, to=OFF_TO, n=len(OFF), refs=OFF_REFS,
                    say=f"토·일요일과 쉬는 날 표의 날 {len(OFF)}일. 관공서 공휴일(대체·임시공휴일, 선거일)에 근로자의 날(5월 1일 — 유급휴일)을 더함. "
                        "제헌절은 2026년부터. 회사가 따로 쉬는 날(창립기념일 등)은 기준값 '쉬는 날 더하기'에 넣음. "
                        f"표 밖({OFF_FROM} 전·{OFF_TO} 뒤) 날짜는 주말만 봄",
                    days=[dict(d=d, n=v) for d, v in sorted(OFF.items())]),
        "defaults": {k: v for k, v in DEFAULTS.items() if k not in ("start", "end", "sheet", "tbsheet", "manual")},
    }


def xlsx(rid, marks):
    """조서 엑셀 — 큰 분개장에서도 빨리 쓰도록 xlw(작은 xlsx 쓰개)로. 빈칸은 쓰지 않는다."""
    full = _LAST.get(str(rid or ""))
    if not full:
        raise ValueError("결과가 메모리에 없습니다 — [분석하기]를 다시 눌러 주세요 (대시보드를 다시 켜거나 다른 파일을 두 번 넘게 넣으면 지워집니다).")
    J, A, o = full["J"], full["A"], full["o"]
    ents = J["ents"]
    L_a, L_dr, L_cr, L_ds, L_pt = J["L_a"], J["L_dr"], J["L_cr"], J["L_ds"], J["L_pt"]
    a_code, a_name = J["a_code"], A["a_name"]
    marks = marks or {}
    GST = {"고": "hi", "중": "mid", "저": "low"}
    b = xlw.Book()

    def mk(k):
        e = ents[k]
        m = marks.get(f"{e.d.isoformat()}|{e.no}") or {}
        return ("확인함" if m.get("ok") else None), (m.get("memo") or None)

    ws = b.sheet("요약", widths=[24, 64, 12, 12, 16, 40, 40, 40])
    ws.row(["분개 전수 분석 조서"], ["title"])
    per = f"{o['start'] or '(시작 안 넣음)'} ~ {o['end'] or '(끝 안 넣음)'}"
    for r in (["분개장", full["file"]["name"] + (f" · 시트 {full['file']['sheet']}" if full["file"]["sheet"] else "")],
              ["시산표", full["tbname"] or "(넣지 않음)"], ["회계기간", per], ["만든 시각", full["made"]], ["만든 곳", "대시보드 ⑭ 분개 전수 분석"]):
        ws.row(r, ["b"])
    ws.blank()
    for r in (["줄 수", A["basic"]["lines"]], ["전표 수", A["basic"]["ents"]], ["기간 안 전표", A["basic"]["inper"]],
              ["기간 안 차변 합계", A["basic"]["dr"]], ["기간 안 대변 합계", A["basic"]["cr"]], ["본 지표", f"{A['seen_n']} / 9"]):
        ws.row(r, ["b", "num"])
    for w in full["warn"]:
        ws.row(["알림", w], ["b"])
    ws.blank()
    ws.head(["위험 등급", "전표 수", "금액"])
    for g in A["grades"]:
        ws.row([g["g"], g["n"], g["amt"]], [GST.get(g["g"], ""), "num", "num"])
    ws.blank()
    ws.head(["지표", "이름", "본 것", "전표 수(기간 안)", "금액", "근거", "못 본 까닭"])
    for r in A["ind"]:
        ws.row([r["code"], r["t"], "봄" if r["seen"] else "못 봄", r["n"] if r["seen"] else None, r["amt"] if r["seen"] else None, r["ref"], r["why"]],
               ["b", "", "", "num", "num"])
    ws.blank()
    ws.head(["시나리오", "이름", "본 것", "전표 수", "금액", "기준", "근거", "못 본 까닭"])
    for r in A["scn"]:
        ws.row([r["code"], r["t"], "봄" if r["seen"] else "못 봄", r["n"] if r["seen"] else None, r["amt"] if r["seen"] else None, r["rule"], r["ref"], r["why"]],
               ["b", "", "", "num", "num"])
    ws.blank()
    big = "(안 넣음)" if o["big"] is None else f"{o['big']:,.0f}"
    unit = "-" if not o["unit"] else f"{o['unit']:,.0f}"
    ws.row(["기준값", f"기말 전 {o['near']}일 · 끝자리 단위 {unit} · 기준 금액 {big} · "
                     f"드문 계정 {o['rare_acct']}개 이하 · 드문 입력자 {o['rare_user']}개 이하 · 업무시간 {o['h_from']}~{o['h_to']}시 · "
                     f"적요 {o['short']}글자 이하 · 되돌림 {o['rev']}일 · 고 {o['g_hi']}점·중 {o['g_mid']}점"], ["b"])
    ws.row(["주의 낱말", ", ".join(_words(o["words"]))], ["b"])
    ws.row(["근거", ISA], ["b"])
    ws.blank()
    for r in ("작성자", "검토자", "검토일"):
        ws.row([r], ["b"])

    head = ["등급", "점수"] + list(IND) + list(SCN) + ["전표일자", "전표번호", "입력일", "입력 시각", "입력자", "승인자", "전표 구분",
                                                 "차변 합계", "대변 합계", "줄 수", "적요", "확인", "메모"]
    cst = [""] * len(head)
    for c in ("차변 합계", "대변 합계"):
        cst[head.index(c)] = "num"
    ws = b.sheet("추출 전표", widths=[7, 5] + [4] * 9 + [5] * 20 + [11, 14, 11, 8, 10, 10, 10, 15, 15, 6, 40, 8, 30], freeze=1, filt=True, cst=cst)
    ws.head(head)
    mask, score, inset = A["mask"], A["score"], A["inp_set"]
    marked = {k for k in range(len(ents)) if f"{ents[k].d.isoformat()}|{ents[k].no}" in marks} if marks else set()
    order = sorted((k for k in range(len(ents)) if mask[k] or k in marked), key=lambda k: (-score[k], -A["amt"][k], ents[k].d, ents[k].no))
    iseen = [A["iseen"][I] for I in IND]
    ibits = list(IBIT.values())
    sbits = list(BIT.values())
    for k in order[:XLSX_ROWS]:
        e, m, s = ents[k], mask[k], score[k]
        g = A["grade"](s) if k in inset else "기간 밖"
        st = cst
        if g in GST:
            st = cst[:]
            st[0] = GST[g]
        ok, memo = mk(k)
        ws.row([g, s] + [("●" if sn and m & bt else None) for sn, bt in zip(iseen, ibits)] + [("●" if m & bt else None) for bt in sbits] +
               [e.d, e.no, e.ed, ("%02d:%02d" % divmod(e.tm, 60)) if e.tm is not None else None, e.u, e.a, e.s,
                e.dr, e.cr, len(e.ln), " / ".join(e.ds)[:250], ok, memo], st)
    if len(order) > XLSX_ROWS:
        ws.row([f"… {len(order) - XLSX_ROWS:,}개 더 있음 (한 시트 {XLSX_ROWS:,}줄까지)"])

    ws = b.sheet("전표 줄", widths=[7, 11, 14, 12, 22, 15, 15, 40, 20], freeze=1, filt=True, cst=["", "", "", "", "", "num", "num"])
    ws.head(["등급", "전표일자", "전표번호", "계정코드", "계정과목", "차변", "대변", "적요", "거래처"])
    keep = [k for k in order if k in inset and A["grade"](score[k]) in ("고", "중")]
    kept = set(keep)
    keep += [k for k in order if k in marked and k not in kept]
    rows = 0
    for k in keep:
        e = ents[k]
        g = A["grade"](score[k]) if k in inset else "기간 밖"
        for i in e.ln:
            if rows >= XLSX_ROWS:
                break
            ws.row([g, e.d, e.no, a_code[L_a[i]], a_name[L_a[i]], L_dr[i] or None, L_cr[i] or None, L_ds[i], L_pt[i]])
            rows += 1

    tb = A["tb"]
    if tb and tb.get("rows") is not None and not tb.get("need"):
        ws = b.sheet("시산표 대사", widths=[12, 12, 22, 15, 15, 15, 15, 15, 15, 60], cst=["", "", "", "num", "num", "num", "num", "num", "num"])
        for k, v in tb["cnt"].items():
            ws.row([k, f"{v:,}개 계정"], ["b"])
        if tb.get("say"):
            ws.row([tb["say"]])
        ws.blank()
        ws.head(["결과", "계정코드", "계정과목", "분개 차변", "분개 대변", "시산표 차변", "시산표 대변", "시산표 잔액", "차이", "까닭"])
        for r in tb["allrows"][:XLSX_ROWS]:
            ws.row([r["res"], r["code"], r["name"], r["jdr"], r["jcr"], r["tdr"], r["tcr"], r["bal"], r["diff"], r["why"]])

    ws = b.sheet("벤포드", widths=[10, 12, 12, 12, 12])
    ws.head(["첫 자리", "줄 수", "실제 비율", "기대 비율", "차이"])
    for d, c, act, exp in A["benford"]["rows"]:
        ws.row([d, c, act, exp, act - exp], ["", "num", "pct", "pct", "pct"])
    if A["benford"]["mad"] is not None:
        ws.blank()
        ws.row(["MAD", round(A["benford"]["mad"], 4), A["benford"]["verdict"]], ["b"])
    ws.row(["판정 기준", "Nigrini(2012) 표 7.1 — 0.006·0.012·0.015 · 참고용"], ["b"])

    ws = b.sheet("기준", widths=[10, 28, 70, 44])
    ws.head(["코드", "이름", "기준", "근거"])
    for c, S in SCN.items():
        ws.row([c, S["t"], _rule(c, o), S["ref"]])
    for I, v in IND.items():
        ws.row([I, v["t"], "시나리오 " + "·".join(v["sc"]) + " 가운데 하나", v["ref"]])
    ws.blank()
    ws.row(["근거", ISA], ["b"])
    ws.row(["쉬는 날", f"{OFF_FROM} ~ {OFF_TO} · {len(OFF)}일 — 관공서 공휴일(대체·임시공휴일, 선거일) + 근로자의 날"], ["b"])
    for r in OFF_REFS:
        ws.row(["", r["t"], r["url"]])
    name = f"분개전수분석_{(o['end'] or dt.date.today()).strftime('%Y%m%d')}.xlsx"
    return b.bytes(), name


def route(method, path, q, body):
    if path == "/api/jet/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/jet/run":
        return 200, run(st), JSON, None
    if path == "/api/jet/xlsx":
        data, name = xlsx(st.get("id"), st.get("marks") or {})
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
