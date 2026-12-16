"""⑯ 공시 점검표 — 감사보고서 주석에서 K-IFRS 기준서 문단별 필수 공시를 정해 둔 낱말로 찾아 '있음(주석 몇 번)·못 찾음'으로 적는다.

읽는 것: DART 공시의 감사보고서·연결감사보고서(⑬ 감사보고서 검산과 같은 길·같은 캐시) 또는 PC의 DART XML·HTML·ZIP 파일.
찾는 법: 점검 항목마다 '볼 곳'(주석·소제목의 제목 낱말)과 '그 안에 함께 있어야 할 낱말'을 정해 두고, 주석 하나(또는 소제목 한 덩어리)
         안에서 낱말이 모두 나오면 '있음'으로 적고 그 자리를 보여 준다. 내용이 충분한지·숫자가 맞는지는 보지 않는다 —
         '못 찾음'은 빠졌다는 뜻이 아니라 정해 둔 낱말로 찾지 못했다는 뜻이다.
해당 여부: 재무제표 본표에 그 계정 줄이 있는지(당기 금액 0 아님), 주석 제목·글에 그 거래가 나오는지로 가늠만 한다 — 판단은 감사인.
문단 번호는 kifrs.com의 기준서 원문으로 대조했다(CHECKED). 기준서 글은 옮기지 않고 짧게 내 말로 줄였다.
"""
import bisect
import datetime as dt
import json
import re
import time
from collections import Counter, OrderedDict
from urllib.parse import quote

import footing
import xlw

JSON = footing.JSON
XLSX = footing.XLSX
CHECKED = "2026-12-11"
SRC = "K-IFRS 기준서 원문 (kifrs.com)"
KEEP = 6
_LAST = OrderedDict()

STATUS = OrderedDict([("ok", "있음"), ("miss", "못 찾음"), ("cond", "해당할 때만"), ("unk", "해당 여부 모름"),
                      ("unseen", "재무제표에 안 보임"), ("na", "요구 안 함")])
STATUS_SAY = {
    "ok": "정해 둔 볼 곳에서 낱말을 모두 찾음 — 찾은 자리를 보여 줌 (내용이 충분한지는 감사인이 읽어 봄)",
    "miss": "해당하는 것 같은데 낱말을 찾지 못함 — 빠졌다는 뜻이 아니라 다른 말로 적었거나 다른 곳에 있을 수 있음",
    "cond": "그 사실이 있을 때만 요구되는 공시인데 찾지 못함 — 해당 사실이 없으면 문제 없음",
    "unk": "상장 여부나 재무제표 줄을 몰라 해당하는지 가리지 못했고, 낱말도 찾지 못함",
    "unseen": "재무제표·주석에 그 계정·거래가 보이지 않고 낱말도 없음 — 해당 없을 가능성이 큼",
    "na": "이 보고서 종류(연결·별도)나 상장 여부로 보아 기준서가 요구하지 않음 — 찾지 않음",
}

STD = {"1001": "재무제표 표시", "1002": "재고자산", "1007": "현금흐름표", "1008": "회계정책, 회계추정치 변경과 오류",
       "1010": "보고기간후사건", "1012": "법인세", "1016": "유형자산", "1019": "종업원급여",
       "1020": "정부보조금의 회계처리와 정부지원의 공시", "1021": "환율변동효과", "1023": "차입원가", "1024": "특수관계자 공시",
       "1027": "별도재무제표", "1033": "주당이익", "1036": "자산손상", "1037": "충당부채, 우발부채, 우발자산", "1038": "무형자산",
       "1040": "투자부동산", "1102": "주식기준보상", "1103": "사업결합", "1105": "매각예정비유동자산과 중단영업",
       "1107": "금융상품: 공시", "1108": "영업부문", "1112": "타 기업에 대한 지분의 공시", "1113": "공정가치 측정",
       "1115": "고객과의 계약에서 생기는 수익", "1116": "리스"}


class Cond:
    """해당 여부 — fn(ctx) → (True 보임 · False 안 보임 · None 모름, 까닭). say는 기준표에 쓰는 말"""

    def __init__(self, say, fn):
        self.say, self.fn = say, fn

    def __call__(self, x):
        memo = x.__dict__.setdefault("_cc", {})
        if id(self) not in memo:
            memo[id(self)] = self.fn(x)
        return memo[id(self)]


def _num(v, u):
    return f"{v:,.0f}" + (f" ({u})" if u and u != "?" else "")


def _rows(attr, label):
    def make(rx, what):
        r = re.compile(rx)

        def f(x):
            rows = getattr(x, attr)
            if not rows:
                return None, f"{label} 줄을 읽지 못함"
            for n, o, v, u in rows:
                if r.search(n) and v:
                    return True, f"{label} '{o}' {_num(v, u)}"
            return False, f"{label}에 {what} 줄이 없거나 당기 금액이 0"
        return Cond(f"{label}에 {what} 줄 (당기 금액 0 아님)", f)
    return make


BS = _rows("bs", "재무상태표")
IS = _rows("is_", "손익계산서")


def NOTE(rx, what):
    r = re.compile(rx)

    def f(x):
        for no, title in x.titles:
            if r.search(title):
                return True, f"주석 {no}. {title[:24]}"
        return (False if x.titles else None), f"제목에 {what}가 든 주석이 없음"
    return Cond(f"제목에 {what}가 든 주석", f)


def TEXT(rx, what):
    r = re.compile(rx)

    def f(x):
        for u in x.notes:
            m = r.search(u.text.c, u.cs, u.ce)
            if m:
                return True, f"주석 {u.label()}에 '{m.group()[:30]}'"
        return False, f"주석에 {what}가 없음"
    return Cond(f"주석에 {what}", f)


def HEAD(rx, what):
    r = re.compile(rx)

    def f(x):
        m = r.search(x.front)
        return (True, f"감사인 보고서에 '{m.group()[:40]}'") if m else (False, f"감사인 보고서에 {what}가 없음")
    return Cond(f"감사인 보고서(감사보고서 앞부분)에 {what}", f)


def TOPIC_HAS(topic, rx, what, notes_only=False):
    """제목이 topic인 주석(회계정책 주석의 소제목은 빼고, notes_only면 주석 제목만)에 rx가 있는가"""
    t, r = re.compile(topic), re.compile(rx)

    def f(x):
        for u in x.topic_units(t):
            if u.kind != "note" and (notes_only or POLRX.search(u.title)):
                continue
            m = r.search(u.text.c, u.cs, u.ce)
            if m:
                return True, f"주석 {u.label()}에 '{m.group()[:20]}'"
        return False, f"{what}가 없음"
    return Cond(what, f)


def LOSS():
    def f(x):
        if not x.is_:
            return None, "손익계산서 줄을 읽지 못함"
        for n, o, v, u in x.is_:
            if v is not None and re.fullmatch(r"(?:연결)?(?:당기|분기|반기)?순(?:이익|손실|손익)|(?:연결)?당기순(?:이익|손실|손익)", n):
                loss = v < 0 or ("손실" in n and v > 0)
                return loss, f"손익계산서 '{o}' {_num(v, u)}"
        return None, "손익계산서에서 당기순이익 줄을 찾지 못함"
    return Cond("당기순손실 (손익계산서 당기순이익 줄)", f)


def SEP():
    def f(x):
        if x.kind != "별도":
            return False, "연결재무제표"
        if x.both:
            return True, "연결재무제표도 같이 냄"
        for n, o, v, u in x.bs:
            if "종속기업" in n and v:
                return True, f"재무상태표 '{o}' {_num(v, u)}"
        return False, "연결재무제표가 같이 없고 재무상태표에 종속기업 투자 줄이 없음"
    return Cond("별도재무제표 (연결재무제표를 같이 내거나 종속기업 투자가 있음)", f)


def ANY(*cs):
    def f(x):
        unk, why = False, []
        for c in cs:
            v, w = c(x)
            if v:
                return True, w
            unk = unk or v is None
            why.append(w)
        return (None if unk else False), " · ".join(why)
    return Cond(" 또는 ".join(c.say for c in cs), f)


def ALL(*cs):
    def f(x):
        why = []
        for c in cs:
            v, w = c(x)
            if not v:
                return v, w
            why.append(w)
        return True, " · ".join(why)
    return Cond(" 그리고 ".join(c.say for c in cs), f)


class It:
    """점검 항목 하나 — topic: 볼 주석·소제목 제목 낱말(None이면 주석 어디든), need: 한 곳에 함께 있어야 할 낱말들,
    when: 해당 여부, cond: 그 사실이 있을 때만 요구(못 찾으면 '해당할 때만'), must: 이게 보이면 cond라도 꼭 있어야 함,
    scope: 'doc'(재무제표 본표까지 보고서 전체), kind: '연결'·'별도'만, listed: 상장사만, notboth: 연결과 같이 내는 별도에는 요구 안 함(문단),
    notsep: 별도재무제표에는 요구 안 함, face: 재무제표 본표도 봄, special: 따로 보는 항목"""

    def __init__(self, std, para, say, topic, need, when=None, cond="", must=None, scope=None, kind=None, listed=False,
                 notboth="", notsep=False, face=False, special=None, fallback=False):
        self.std, self.para, self.say = std, para, say
        self.id = f"{std}-{para}"
        self.topic_src = topic
        self.topic = re.compile(topic) if topic else None
        self.need_src = list(need or [])
        self.need = [re.compile(n) for n in self.need_src]
        self.when, self.cond, self.must = when, cond, must
        self.scope, self.kind, self.listed, self.notboth, self.notsep, self.face, self.special = scope, kind, listed, notboth, notsep, face, special
        self.fallback = fallback


T_EQ = r"자본금|자본잉여금|기타자본|자본조정|이익잉여금|결손금|납입자본|자본의구성|자본구성|^자본|주식|자기주식"
T_RES = r"이익잉여금|결손금|적립금|자본잉여금|기타자본|자본조정|^자본"
T_POL = r"회계정책|작성기준|재무제표의?작성|중요한회계|유의적인회계|재무제표의작성"
T_EST = r"추정|판단|가정"
T_CAP = r"자본관리|자본위험|위험관리|재무위험|금융위험"
T_GEN = r"일반사항|회사의개요|당사의개요|회사개요|일반적사항|보고기업|지배기업의개요|연결회사의개요|연결실체의개요|회사의현황|개요"
T_SGA = r"판매비와관리비|판매비및관리비|판관비|영업비용|비용의성격|성격별"
T_NAT = r"비용의성격|성격별|비용의분류|영업비용"
T_INV = r"재고자산"
T_CF = r"현금흐름|비현금|재무활동"
T_CASH = r"현금및현금성자산|현금성자산|현금및예금"
T_SUB = r"보고기간후|보고기간종료일(?:이)?후|후속사건|보고기간말이후|보고기간이후"
T_TAX = r"법인세|이연법인세"
T_PPE = r"유형자산"
T_EB = r"퇴직급여|종업원급여|확정급여|퇴직연금|순확정급여|퇴직|종업원"
T_GR = r"정부보조금|국고보조금|보조금"
T_RP = r"특수관계"
T_SUBS = r"종속기업|관계기업|공동기업|투자주식|지분법|관계회사|종속회사"
T_EPS = r"주당(?:순)?(?:이익|손익|손실)"
T_IMP = r"영업권|손상|현금창출단위"
T_PROV = r"충당부채"
T_CONT = r"우발|약정|소송|보증|담보"
T_INT = r"무형자산|영업권"
T_IP = r"투자부동산"
T_SBP = r"주식기준보상|주식선택권|주식매수선택권|주식보상|스톡옵션|양도제한조건부"
T_FI = r"범주|금융상품|금융자산|금융부채"
T_RISK = r"위험관리|재무위험|금융위험|위험"
T_SEG = r"부문"
T_FV = r"공정가치|범주|금융상품"
T_REV = r"수익|매출|고객과의계약|부문"
T_CON = r"계약자산|계약부채|수익|매출|고객과의계약"
T_LS = r"리스|사용권자산"

W_INV = BS(r"재고자산|^상품$|^제품$|원재료|재공품", "재고자산")
W_PPE = BS(r"유형자산", "유형자산")
W_DB = ANY(BS(r"확정급여|순확정급여|퇴직급여(?:충당부채|채무|부채)", "순확정급여부채(자산)"),
           TOPIC_HAS(T_EB, r"확정급여채무|확정급여형|확정급여제도", "퇴직급여 주석에 확정급여채무·확정급여제도", notes_only=True))
W_DC = TEXT(r"확정기여", "'확정기여'")
W_PLAN = ALL(W_DB, TEXT(r"사외적립자산", "'사외적립자산'"))
W_GR = ANY(BS(r"정부보조금|국고보조금", "정부보조금"), TEXT(r"정부보조금|국고보조금", "'정부보조금'"))
W_SEP = SEP()
W_CONV = TEXT(r"전환사채|신주인수권부사채|교환사채|전환우선주|상환전환우선주|주식선택권|주식매수선택권|신주인수권", "전환사채·신주인수권부사채·전환우선주·주식선택권")
W_GW = BS(r"영업권", "영업권")
W_PROV = BS(r"(?<!퇴직급여)(?<!퇴직)충당부채", "충당부채(퇴직급여충당부채 빼고)")
W_INT = BS(r"무형자산|개발비|영업권|산업재산권|소프트웨어", "무형자산")
W_IP = BS(r"투자부동산", "투자부동산")
W_SBP = ANY(NOTE(T_SBP, "주식기준보상·주식선택권"), BS(r"주식선택권|주식매수선택권|주식보상|주식기준보상", "주식선택권"),
            TEXT(r"부여(?:한|된|하였|되었)(?:주식선택권|주식매수선택권|양도제한조건부주식)|(?:주식선택권|주식매수선택권)(?:의)?(?:부여|변동|내역|수량)|주식보상비용|주식기준보상비용",
                 "주식선택권을 부여했다는 글·주식보상비용"))
W_OPT = ALL(W_SBP, TEXT(r"주식선택권|주식매수선택권|스톡옵션", "주식선택권"))
W_FV = ANY(BS(r"공정가치|파생", "공정가치 측정 금융상품·파생상품"), TEXT(r"공정가치서열|공정가치(?:의)?(?:위계|수준)|수준1|수준2|수준3|수준[ⅠⅡⅢ]", "공정가치 서열체계·수준"))
W_L3 = TEXT(r"수준3|수준Ⅲ|Level3", "'수준3'")
W_CON = ANY(BS(r"계약자산|계약부채", "계약자산·계약부채"), TEXT(r"계약부채|계약자산", "계약자산·계약부채"))
W_POC = TEXT(r"진행률|진행기준|투입법|누적발생원가", "진행률·투입법")
W_LS = BS(r"사용권자산|리스부채", "사용권자산·리스부채")
W_LR = TEXT(r"리스제공자|운용리스(?:수익|료수익)|리스료수익", "리스제공자·운용리스 수익")

ITEMS = [
    It("1001", "16", "한국채택국제회계기준을 지켰다는 명시적이고 제한 없는 문구", None,
       [r"한국채택국제회계기준.{0,60}(?:작성|준수|따라|의거|준거)"]),
    It("1001", "25", "계속기업으로서의 존속능력에 유의적 의문을 일으키는 불확실성", None,
       [r"계속기업[^.]{0,150}중요한불확실성|중요한불확실성[^.]{0,150}계속기업"],
       cond="경영진이 계속기업 존속능력에 유의적 의문을 일으키는 불확실성을 알고 있을 때만",
       must=HEAD(r"계속기업(?:관련|과관련된|가정과관련된|가정에관한|가정에대한)중요한불확실성", "'계속기업 관련 중요한 불확실성' 단락")),
    It("1001", "79(1)(가)", "수권주식수", T_EQ, [r"수권주식|발행할(?:수있는)?(?:총)?주식(?:의)?(?:총)?수|발행가능(?:한)?(?:총)?주식|발행예정(?:총)?주식"]),
    It("1001", "79(1)(나)", "발행주식수", T_EQ, [r"발행(?:한|된)?주식(?:의)?(?:총)?수|발행주식총수|발행된주식|발행주식"]),
    It("1001", "79(1)(다)", "주당 액면금액 (무액면주식이면 그 사실)", T_EQ, [r"액면|무액면|주당금액|1주의금액|1주당(?:금액|가액)|주당가액"]),
    It("1001", "79(1)(바)", "자기주식", T_EQ, [r"자기주식"], when=BS(r"자기주식", "자기주식")),
    It("1001", "79(2)", "자본 안 적립금의 성격과 목적", T_RES,
       [r"(?:이익준비금|법정적립금|적립금).{0,250}(?:상법|결손|자본전입|목적|사용)|결손(?:금)?(?:을|의)?보전|자본(?:금)?(?:으로)?(?:의)?전입"],
       when=TEXT(r"이익준비금|법정적립금|임의적립금", "이익준비금·적립금")),
    It("1001", "104", "기능별 손익계산서일 때 비용의 성격별 정보 (감가상각비·종업원급여 등)", T_NAT, [r"감가상각|상각비", r"급여|종업원"],
       when=IS(r"매출원가|판매비와관리비|판매비및관리비|판관비", "매출원가·판매비와관리비")),
    It("1001", "117", "중요한 회계정책 정보", T_POL, [r"회계정책"]),
    It("1001", "122", "회계정책을 적용하며 내린 경영진의 판단", T_EST + "|" + T_POL, [r"판단"]),
    It("1001", "125", "추정 불확실성의 주요 원천 (다음 해 장부금액을 크게 바꿀 수 있는 가정)", T_EST + "|" + T_POL,
       [r"추정(?:치)?(?:의)?불확실성|중요한(?:회계)?추정|유의적인(?:회계)?추정|회계추정(?:및|과|와)?가정|추정과가정|추정및가정|가정과추정"]),
    It("1001", "134", "자본관리의 목적·정책·절차", T_CAP, [r"자본관리|자본위험관리|자본을관리|자본구조"], fallback=True),
    It("1001", "135", "자본관리 대상의 양적 자료 (부채비율 등)", T_CAP, [r"부채비율|순부채|순차입금|자본조달비율|차입금비율|자본비율|부채및자본|부채총계"]),
    It("1001", "137(1)", "보고기간 뒤 제안·선언한 배당", None,
       [r"배당.{0,80}(?:제안|예정|결의|승인)|주당배당금|배당금총액|현금배당|배당률|배당금"], cond="배당을 제안하거나 선언했을 때만"),
    It("1001", "138(1)", "본점 소재지와 법적 형태", T_GEN, [r"본사|본점|소재|위치|설립"]),
    It("1001", "138(2)", "영업의 성격과 주요 활동", T_GEN, [r"영업|사업|제조|판매|목적|활동|서비스|용역"]),
    It("1001", "한138.1", "이익잉여금처분계산서 (또는 결손금처리계산서)", None, [r"이익잉여금처분|결손금처리"], scope="doc", kind="별도"),
    It("1001", "한138.2", "손익계산서 본문의 영업이익(손실) 줄", None, [], special="op"),
    It("1001", "한138.3", "영업이익에 들어간 주요 항목과 금액 (판매비와관리비 명세 등)", T_SGA, [r"급여|감가상각|지급수수료|광고선전"], face=True),
    It("1001", "한138.4", "따로 보인 조정영업이익 등의 계산 내역", None, [r"조정영업이익"], scope="doc",
       cond="영업이익 말고 조정영업이익 등을 따로 보일 때만"),
    It("1001", "한138.5", "가격 조정(리픽싱) 조건 때문에 부채로 분류한 전환권·신주인수권 — 장부금액, 평가손익, 그 손익을 뺀 법인세비용차감전계속영업손익", None,
       [r"법인세비용차감전.{0,120}(?:제외|반영하지|차감|가산|고려하지|조정)|(?:제외|반영하지않|고려하지않).{0,120}법인세비용차감전|한138\.5|138\.5"],
       when=W_CONV, cond="행사가격이 조정되는 조건 때문에 전환권·신주인수권을 금융부채로 분류했을 때만",
       must=TEXT(r"(?:전환권|신주인수권|교환권)(?:대가)?.{0,150}(?:금융부채로분류|부채로분류|파생상품부채|파생금융부채|파생상품금융부채)"
                 r"|(?:리픽싱|전환가(?:격|액)(?:의)?조정|행사가(?:격|액)(?:의)?조정).{0,150}(?:금융부채|부채로|파생)",
                 "전환권·신주인수권을 부채(파생상품부채)로 적은 글")),
    It("1002", "36(1)", "재고자산 원가 결정방법", T_INV, [r"총평균법|이동평균법|선입선출|개별법|가중평균|평균법|후입선출"], when=W_INV),
    It("1002", "36(2)", "분류별 재고자산 장부금액", T_INV, [r"상품|제품|원재료|재공품|저장품|원자재|반제품|미착품"], when=W_INV),
    It("1002", "36(4)", "당기에 비용으로 인식한 재고자산 원가", T_INV + "|매출원가|비용의성격|성격별",
       [r"비용으로인식|매출원가로인식|비용으로계상|원가로인식|매출원가에포함|매출원가로계상|비용인식|매출원가|재고자산(?:의)?변동|원재료(?:등)?(?:의)?사용|상품(?:의)?매입"],
       when=W_INV),
    It("1002", "36(5)", "재고자산 평가손실 (순실현가능가치로 감액)", T_INV, [r"평가손실|평가충당금|순실현가능가치|감액|저가법"], when=W_INV),
    It("1002", "36(6)", "평가손실 환입액", T_INV, [r"환입"], when=W_INV, cond="평가손실을 되돌렸을 때만"),
    It("1002", "36(8)", "부채의 담보로 제공한 재고자산", None, [r"재고자산.{0,100}담보|담보.{0,100}재고자산"], when=W_INV,
       cond="재고자산을 담보로 제공했을 때만"),
    It("1007", "43", "현금 유출입이 없는 투자·재무활동 (비현금거래)", T_CF,
       [r"비현금|현금의?유(?:출)?입이없는|현금유출입이없는|현금의유입과유출이없는|현금흐름이없는|현금(?:의)?유출이없는"], fallback=True),
    It("1007", "44A", "재무활동에서 생기는 부채의 변동 (현금 변동·비현금 변동)", T_CF, [r"재무활동", r"변동|기초|기말"], fallback=True),
    It("1007", "45", "현금및현금성자산의 구성요소", T_CASH, [r"보통예금|요구불|예금|당좌|현금성자산|현금"]),
    It("1007", "48", "사용이 제한된 현금·예금", None, [r"사용(?:이)?제한|사용제한|인출(?:이)?제한|질권"], cond="사용이 제한된 현금·예금이 있을 때만"),
    It("1008", "28", "기준서·해석서를 처음 적용한 내용과 영향", T_POL,
       [r"신규로적용|최초(?:로)?적용|새롭게적용|채택한제·?개정|당기부터적용|처음적용|새로이적용|신규적용|제·?개정(?:된)?기준서"],
       cond="당기에 처음 적용한 기준서·해석서가 있을 때만"),
    It("1008", "30", "공표됐지만 아직 시행되지 않은 기준서와 예상 영향", T_POL,
       [r"(?:공표|제정|개정|발표)(?:되었|됐|하였)으나.{0,60}(?:시행|적용)|아직(?:시행일이)?(?:도래|시행)|시행일이도래하지|시행되지않은|조기적용하지|적용하지아니한|미적용|시행일이도래"]),
    It("1008", "39", "회계추정치 변경의 성격과 금액", None, [r"(?:회계)?추정(?:치)?(?:의)?변경"], cond="당기에 회계추정치를 바꿨을 때만"),
    It("1008", "49", "전기오류수정의 성격과 수정 금액", None, [r"오류(?:의)?수정|전기오류|재작성"], cond="전기 재무제표 오류를 고쳤을 때만",
       must=NOTE(r"오류|재작성", "'오류·재작성'")),
    It("1010", "17", "재무제표 발행승인일과 승인한 곳", None,
       [r"(?:이사회|주주총회).{0,60}승인|승인.{0,60}(?:이사회|주주총회)|발행(?:이)?승인", r"\d{4}년\d{1,2}월\d{1,2}일|\d{4}\.\d{1,2}\.\d{1,2}"]),
    It("1010", "21", "수정을 요하지 않는 중요한 보고기간후사건의 성격과 재무적 영향", T_SUB, [r"."], cond="중요한 보고기간후사건이 있을 때만"),
    It("1012", "79·80", "법인세비용의 주요 구성요소 (당기법인세·이연법인세)", T_TAX, [r"당기법인세|법인세부담액|당기분법인세|법인세부담", r"이연법인세"]),
    It("1012", "81(1)·(1의2)", "자본·기타포괄손익에 직접 반영한 법인세", T_TAX,
       [r"자본에직접|기타포괄손익.{0,80}(?:법인세|세효과)|(?:법인세|세효과).{0,80}기타포괄"],
       cond="자본이나 기타포괄손익에 직접 반영한 법인세가 있을 때만", must=IS(r"기타포괄", "기타포괄손익")),
    It("1012", "81(3)", "법인세비용과 회계이익(법인세비용차감전순손익)의 관계", T_TAX, [r"적용세율|유효세율|법정세율|법인세율"]),
    It("1012", "81(4)", "세율이 바뀐 내용", T_TAX, [r"세율(?:의)?(?:변경|인하|인상)|(?:변경|개정)(?:된)?세율"], cond="적용세율이 바뀌었을 때만"),
    It("1012", "81(5)", "이연법인세자산으로 인식하지 않은 일시적차이·이월결손금·세액공제 (만료일)", T_TAX,
       [r"(?:인식하지|인식되지)(?:않|아니)|미인식"], cond="인식하지 않은 항목이 있을 때만"),
    It("1012", "81(6)", "종속기업 등 투자 관련 일시적차이 중 이연법인세부채로 인식하지 않은 것", T_TAX,
       [r"(?:종속기업|관계기업|공동기업|투자자산|투자주식).{0,150}(?:일시적차이|이연법인세)|(?:일시적차이|이연법인세).{0,150}(?:종속기업|관계기업|공동기업|투자자산|투자주식)"],
       cond="종속기업·관계기업 투자 관련 일시적차이가 있을 때만"),
    It("1012", "81(7)", "일시적차이 종류별 이연법인세자산·부채와 그 변동", T_TAX, [r"일시적차이", r"이연법인세자산|이연법인세부채|이연법인세"],
       when=ANY(BS(r"이연법인세", "이연법인세자산·부채"), TEXT(r"이연법인세", "'이연법인세'"))),
    It("1012", "82", "결손 상황에서 미래 과세소득에 기대는 이연법인세자산의 금액과 근거", T_TAX,
       [r"미래(?:의)?과세(?:소득|이익)|실현가능성|실현가능|실현될"], when=ALL(LOSS(), BS(r"이연법인세자산", "이연법인세자산"))),
    It("1012", "88A~88D", "글로벌최저한세(필라2) 관련 공시", None, [r"글로벌최저한세|최저한세|필라2|Pillar"], cond="글로벌최저한세 적용 대상 그룹일 때만"),
    It("1016", "73(1)", "유형자산 측정기준 (원가모형·재평가모형)", T_PPE, [r"원가모형|재평가모형|취득원가|역사적원가|원가로측정|원가에서|원가로표시|원가로"], when=W_PPE),
    It("1016", "73(2)", "감가상각방법", T_PPE, [r"정액법|정률법|생산량비례|연수합계|감가상각방법"], when=W_PPE),
    It("1016", "73(3)", "내용연수 또는 감가상각률", T_PPE, [r"내용연수|상각률"], when=W_PPE),
    It("1016", "73(4)", "총장부금액과 감가상각누계액", T_PPE, [r"감가상각누계액|상각누계액", r"취득원가|총장부금액|장부금액총액|원가"], when=W_PPE),
    It("1016", "73(5)", "기초에서 기말까지 장부금액 변동 (취득·처분·감가상각 등)", T_PPE, [r"기초", r"기말|합계|잔액", r"취득|처분|감가상각|대체"], when=W_PPE),
    It("1016", "74(1)", "소유권 제한·담보로 제공한 유형자산", None,
       [r"(?:유형자산|토지|건물|기계|공장).{0,120}담보|담보.{0,120}(?:유형자산|토지|건물|기계|공장)"], when=W_PPE,
       cond="유형자산을 담보로 제공했거나 소유권이 제한될 때만"),
    It("1016", "74(3)", "유형자산 취득 약정", None,
       [r"유형자산[^.]{0,40}(?:취득|구입|매입)(?!원가|자금)[가-힣]{0,8}(?:약정|계약)|(?:취득|구입|매입)(?!원가|자금)[가-힣]{0,8}(?:약정|계약)[^.]{0,60}유형자산"],
       when=W_PPE, cond="유형자산 취득 약정이 있을 때만"),
    It("1016", "77", "재평가모형: 재평가기준일과 독립 평가인 참여 여부 등", T_PPE, [r"재평가(?:기준)?일|평가기준일|재평가", r"평가인|감정평가|평가기관"],
       when=W_PPE, cond="유형자산에 재평가모형을 쓸 때만", must=TEXT(r"재평가모형을?(?:적용|선택|사용)", "재평가모형을 쓴다는 글")),
    It("1016", "한79.1", "원가모형 토지의 공시지가 (1113호 공정가치가 아니라는 사실 포함)", T_PPE + "|토지|공시지가", [r"공시지가"],
       when=ALL(W_PPE, TOPIC_HAS(T_PPE, r"토지", "유형자산 주석에 '토지'"))),
    It("1019", "53", "확정기여제도로 비용 인식한 금액", T_EB, [r"확정기여", r"비용|인식|납입|부담금|기여금"], when=W_DC),
    It("1019", "139", "확정급여제도의 특성과 그에 따른 위험", T_EB, [r"확정급여제도|퇴직급여제도|퇴직연금제도|확정급여형", r"위험|노출|특성|운영|가입"], when=W_DB),
    It("1019", "140·141", "순확정급여부채(자산)의 기초·기말 조정과 구성요소 (근무원가·이자·재측정 등)", T_EB,
       [r"확정급여채무", r"기초", r"기말", r"근무원가|이자(?:원가|비용)|재측정"], when=W_DB),
    It("1019", "142", "사외적립자산 종류별 공정가치", T_EB, [r"사외적립자산", r"예금|원리금보장|채권|보험|국공채|실적배당|퇴직연금"], when=W_PLAN),
    It("1019", "144", "주요 보험수리적 가정 (할인율·임금상승률 등)", T_EB,
       [r"할인율", r"임금상승률|급여상승률|임금인상률|급여인상률|승급률|임금상승|급여상승|임금인상|급여인상"], when=W_DB),
    It("1019", "145", "주요 보험수리적 가정의 민감도", T_EB, [r"민감도|변동(?:시|하는경우|할경우|에따른)|(?:증가|감소|상승|하락)(?:시|하는경우|할경우)"], when=W_DB),
    It("1019", "147(2)", "다음 연도 예상 기여금", T_EB,
       [r"예상(?:되는)?(?:기여금|부담금|납입|불입|출연)|(?:기여금|부담금|납입|불입|출연).{0,40}예상|납부할것으로|납입할것으로|불입할것으로|기여할것으로|출연할것으로"],
       when=W_PLAN),
    It("1019", "147(3)", "확정급여채무의 만기 정보 (가중평균만기)", T_EB, [r"가중평균(?:만기|듀레이션)|듀레이션|만기(?:구성|분석|정보)|가중평균잔존"], when=W_DB),
    It("1020", "39(1)·(2)", "정부보조금 회계정책(표시 방법)과 받은 보조금의 성격·범위", T_GR + "|" + T_POL,
       [r"정부보조금|국고보조금", r"차감|이연수익|수익으로|표시|상계|인식|수령|지원"], when=W_GR),
    It("1021", "52(1)", "당기손익에 인식한 외환차이", None,
       [r"외환차(?:익|손)|외화환산(?:이익|손실|손익)|외환(?:손익|이익|손실)|환산(?:손익|이익|손실)|외화환산"],
       when=ANY(IS(r"외환|외화|환산", "외환·외화환산 손익"),
                TEXT(r"외화(?:자산|부채|예금|채권|채무|금융자산|금융부채|매출채권|매입채무)|외화로표시된|외화표시", "외화 자산·부채"))),
    It("1021", "53", "표시통화가 기능통화와 다를 때 그 사실과 이유", None, [r"표시통화.{0,60}(?:다르|상이|다른)|기능통화(?:와|가)(?:다른|상이)"],
       cond="표시통화가 기능통화와 다를 때만"),
    It("1023", "26", "당기에 자본화한 차입원가와 자본화이자율", None, [r"자본화이자율|자본화율|자본화(?:이)?(?:가능)?(?:한)?(?:차입원가)?.{0,40}이자율"],
       cond="적격자산에 차입원가를 자본화했을 때만",
       must=TEXT(r"(?:자본화(?:한|된)차입원가|자본화금액)(?!(?:는|은|가|이)?(?:없|발생하지))|차입원가.{0,40}자본화(?:하였|되었)", "차입원가를 자본화했다는 글")),
    It("1024", "13", "지배기업과 최상위 지배자의 이름", T_RP, [r"지배기업|최상위지배|모회사|지배회사|최대주주"], cond="지배기업이 있을 때만"),
    It("1024", "17", "주요 경영진 보상 총액과 분류별 금액", T_RP + "|경영진", [r"주요(?:한)?경영진|주요경영|등기임원|임원", r"급여|보상|퇴직|단기"]),
    It("1024", "18", "특수관계자 거래 금액과 채권·채무 잔액", T_RP, [r"채권|채무", r"매출|매입|거래|수익|비용"], cond="특수관계자 거래가 있을 때만"),
    It("1024", "18(2)(나)", "특수관계자와 주고받은 지급보증", T_RP, [r"보증"], cond="특수관계자와 보증을 주고받았을 때만"),
    It("1024", "19", "특수관계자 범주별 구분 (지배기업·종속기업·관계기업·주요 경영진 등)", T_RP,
       [r"종속기업|관계기업|공동기업|지배기업|기타특수관계|기타의특수관계|주요경영진|종속회사|관계회사"]),
    It("1027", "17(1)", "별도재무제표라는 사실", None, [r"별도재무제표"], kind="별도", when=W_SEP),
    It("1027", "17(2)", "주요 투자의 이름·소재지·지분율", T_SUBS,
       [r"지분율|소유지분|지분비율|보유지분|소유비율", r"소재지|소재국|국가|대한민국|한국|국내|중국|미국|베트남|일본|소재"], kind="별도", when=W_SEP),
    It("1027", "17(3)", "종속기업·관계기업·공동기업 투자의 회계처리 방법", T_SUBS + "|" + T_POL,
       [r"원가법|원가로|원가에서|원가를|지분법|공정가치|1109"], kind="별도", when=W_SEP),
    It("1033", "70(1)", "기본·희석주당이익 계산의 분자 (보통주에 귀속되는 당기순손익)", T_EPS,
       [r"보통주(?:에)?(?:귀속|당기순|순이익|순손실|순손익|이익|손실)|귀속되는(?:당기)?순(?:이익|손실|손익)|보통주당기순|당기순(?:이익|손실|손익)"],
       listed=True, notboth="1033.4"),
    It("1033", "70(2)", "가중평균유통보통주식수", T_EPS, [r"가중평균(?:유통)?(?:보통)?주식수|가중평균주식수|유통보통주식수|가중평균유통"],
       listed=True, notboth="1033.4"),
    It("1033", "70(3)", "반희석효과로 희석주당이익 계산에서 뺀 잠재적보통주", T_EPS,
       [r"반희석|희석효과(?:가|는)?없|희석화효과(?:가)?없|희석효과를?(?:갖지|가지지)|희석성잠재적보통주가없|희석효과가발생하지|희석효과(?:가)?(?:존재하지|있지)않"],
       when=W_CONV, cond="희석 가능성이 있는데 반희석이라 뺀 잠재적보통주가 있을 때만", listed=True, notboth="1033.4"),
    It("1036", "130", "중요한 손상차손: 사건·금액·회수가능액(사용가치·순공정가치) 산정 근거", T_IMP + "|유형자산|무형자산|사용권자산|투자",
       [r"회수가능(?:액|가액|금액)", r"사용가치|순공정가치|처분부대원가|공정가치"], cond="중요한 손상차손을 인식하거나 되돌렸을 때만",
       must=TEXT(r"(?:유형자산|무형자산|영업권|사용권자산|투자부동산|현금창출단위|개발비|종속기업|관계기업|공동기업).{0,80}손상차손.{0,40}(?:인식하였|계상하였|인식했|인식되었)",
                 "비금융자산·투자주식에 손상차손을 인식했다는 글")),
    It("1036", "134(1)", "현금창출단위(집단)별 영업권 배분액", T_IMP + "|무형자산", [r"현금창출단위|사업부문|영업부문", r"영업권"], when=W_GW),
    It("1036", "134(4)", "회수가능액 산정의 핵심 가정 (할인율·성장률 등)", T_IMP + "|무형자산", [r"할인율", r"성장률|영구성장"], when=W_GW),
    It("1036", "134(6)", "핵심 가정이 합리적으로 바뀌면 손상이 날 수 있을 때 그 민감도", T_IMP + "|무형자산",
       [r"민감도|변동(?:시|하는경우|할경우)|(?:증가|감소|상승|하락)(?:하는경우|할경우|시)"], when=W_GW,
       cond="핵심 가정이 합리적으로 바뀔 때 장부금액이 회수가능액을 넘을 수 있을 때만"),
    It("1037", "84·85", "충당부채 종류별 기초·기말·증감과 성격·예상 시기", T_PROV, [r"충당부채", r"기초", r"기말|합계|잔액", r"전입|설정|증가|사용|환입|감소|추가"],
       when=W_PROV, fallback=True),
    It("1037", "86", "우발부채의 성격 (소송·보증 등)", T_CONT, [r"소송|우발부채|보증|약정|계류"]),
    It("1038", "118(1)·(2)", "무형자산 내용연수(또는 비한정)와 상각방법", T_INT, [r"내용연수|상각률|비한정", r"정액법|정률법|상각방법|생산량비례|상각하지|비한정"], when=W_INT),
    It("1038", "118(3)", "총장부금액과 상각누계액", T_INT, [r"상각누계액|손상차손누계액|상각누계", r"취득원가|총장부금액|원가"], when=W_INT),
    It("1038", "118(5)", "기초에서 기말까지 장부금액 변동", T_INT, [r"기초", r"기말|합계|잔액", r"취득|상각|대체|처분|손상"], when=W_INT),
    It("1038", "126", "비용으로 인식한 연구·개발 지출 총액", None,
       [r"(?:비용으로|비용처리|비용인식|당기비용|판매비와관리비|제조원가|매출원가).{0,80}(?:연구|개발)|(?:연구|개발).{0,80}(?:비용으로|비용처리|비용인식|당기비용)|경상연구개발비|경상개발비|연구개발비"],
       when=TEXT(r"연구개발|경상연구|개발비|연구비", "연구개발·개발비")),
    It("1040", "75(1)", "원가모형인지 공정가치모형인지", T_IP, [r"원가모형|공정가치모형|원가로측정|취득원가|원가로"], when=W_IP),
    It("1040", "75(5)", "공정가치가 독립 평가인의 평가에 따른 정도 (없으면 그 사실)", T_IP, [r"평가인|감정평가|평가기관|외부평가|공시지가|독립된|평가법인"], when=W_IP),
    It("1040", "75(6)", "임대수익과 직접운영비용", T_IP, [r"임대(?:료)?수익|임대료", r"운영비용|운영원가|비용|감가상각"], when=W_IP),
    It("1040", "79(4)", "원가모형: 기초에서 기말까지 장부금액 변동", T_IP, [r"기초", r"기말|합계|잔액", r"취득|감가상각|대체|처분"], when=W_IP),
    It("1040", "79(5)", "원가모형: 투자부동산의 공정가치", T_IP, [r"공정가치"], when=W_IP),
    It("1102", "45(1)", "약정 내용 (가득조건·행사기간·결제방식)", T_SBP, [r"가득|근무조건|행사가능|행사기간|부여일|행사가격"], when=W_SBP),
    It("1102", "45(2)", "주식선택권 수량과 가중평균행사가격의 변동 (기초·부여·행사·소멸·기말)", T_SBP,
       [r"가중평균행사가격|가중평균행사가|가중평균(?:행사)?가격|행사가격|행사가액", r"기초|기말|부여|소멸|취소|행사|상실"], when=W_OPT),
    It("1102", "47(1)", "당기 부여 선택권의 공정가치 측정 방법 (모형·입력변수·기대변동성)", T_SBP,
       [r"이항|블랙|Black|옵션가격결정모형|평가모형|몬테카를로|공정가치평가모형|모형", r"변동성"], when=W_SBP, cond="당기에 선택권을 부여했을 때만"),
    It("1102", "51(1)", "주식기준보상으로 당기 비용 인식한 금액", T_SBP, [r"주식보상비용|주식기준보상비용|보상원가|비용으로인식|비용인식|보상비용|비용"], when=W_SBP),
    It("1103", "B64", "당기 사업결합: 피취득자·취득일·이전대가·식별가능 순자산·영업권(또는 염가매수차익)", r"사업결합",
       [r"취득일", r"이전대가|취득대가|취득원가", r"식별가능|순자산|영업권|염가매수"], when=NOTE(r"사업결합", "'사업결합'"), cond="당기에 사업결합을 했을 때만"),
    It("1105", "33", "중단영업 손익과 현금흐름", r"중단영업|매각예정", [r"중단영업", r"수익|비용|손익|현금흐름"], when=IS(r"중단영업", "중단영업")),
    It("1105", "41", "매각예정 자산의 내용과 매각 예상 방법·시기", r"매각예정|중단영업", [r"매각예정", r"매각|처분"], when=BS(r"매각예정", "매각예정")),
    It("1107", "8", "금융상품 범주별 장부금액", T_FI, [r"상각후원가", r"당기손익-?공정가치|당기손익인식|기타포괄손익-?공정가치|공정가치측정"]),
    It("1107", "20(1)", "금융상품 범주별 순손익", T_FI + "|금융수익|금융원가|금융손익", [r"상각후원가|당기손익-?공정가치|범주", r"이자수익|이자비용|평가손익|처분손익|순손익|손상차손|외환"]),
    It("1107", "25", "금융상품 종류별 공정가치 (장부금액과 비교, 또는 근사치라는 사실)", T_FI + "|공정가치", [r"공정가치", r"장부금액|근사치|근사값"]),
    It("1107", "33", "위험의 성격과 관리 목적·정책 (신용·유동성·시장위험)", T_RISK, [r"신용위험", r"유동성위험", r"시장위험|환율|이자율|가격위험|환위험"]),
    It("1107", "35H", "손실충당금의 기초·기말 조정", T_RISK + "|매출채권|채권|금융자산|대손", [r"(?:대손|손실)충당금", r"기초", r"기말"],
       when=BS(r"대손충당금|손실충당금|매출채권|채권", "매출채권·대손충당금")),
    It("1107", "36", "신용위험 최대 노출금액", T_RISK, [r"최대(?:노출|신용위험|노출금액|한도|금액)|(?:신용위험|신용)에?(?:대한)?(?:최대)?노출|노출(?:된|되어있는)?(?:최대|정도|금액)|최대신용"]),
    It("1107", "39(1)", "금융부채 잔존계약만기 분석", T_RISK, [r"유동성위험|만기분석|잔존계약만기|계약상현금흐름|계약상만기|잔존만기", r"1년(?:이내|미만|이하|초과)|3개월(?:이내|미만)|1년~|5년|만기"]),
    It("1107", "40", "시장위험 민감도 분석 (환율·이자율 등)", T_RISK,
       [r"민감도|변동(?:시|하는경우|할경우)|(?:상승|하락|증가|감소|강세|약세)(?:시|하는경우|할경우)", r"환율|이자율|가격"]),
    It("1107", "14", "부채·우발부채의 담보로 제공한 금융자산", None,
       [r"(?:예금|금융상품|금융자산).{0,100}(?:담보|질권)|(?:담보|질권).{0,100}(?:예금|금융상품|금융자산)"], cond="금융자산을 담보로 제공했을 때만"),
    It("1107", "42D", "양도했지만 제거하지 않은 금융자산 (어음 할인 등)", None,
       [r"제거(?:되지|하지)(?:않|아니)|제거조건을?충족하지|담보부차입|단기차입금으로(?:계상|인식|처리)|차입금으로(?:계상|인식|처리)"],
       when=TEXT(r"(?:매출채권|받을어음|어음).{0,60}(?:할인|양도|팩토링)|(?:할인|양도|팩토링).{0,60}(?:매출채권|받을어음|어음)", "매출채권·어음 할인·양도"),
       cond="양도한 금융자산이 제거조건을 충족하지 못했을 때만"),
    It("1108", "22", "보고부문을 정한 기준과 부문별 제품·용역 (단일 부문이면 그 사실)", T_SEG, [r"보고부문|영업부문|단일(?:의)?(?:보고)?(?:영업)?부문|부문"],
       listed=True, notboth="1108.4"),
    It("1108", "23", "보고부문별 손익 (과 자산·부채)", T_SEG,
       [r"부문(?:별)?(?:손익|이익|영업이익|영업손익|매출|수익|손실)|부문.{0,60}(?:영업이익|영업손익|당기순|매출액)"],
       listed=True, notboth="1108.4", cond="보고부문이 둘 이상일 때만 (단일 부문이면 기업 전체 정보만)"),
    It("1108", "33", "지역별 수익 (과 비유동자산)", T_SEG + "|수익|매출", [r"지역|국내|해외|국외|수출|내수|아시아|미주|유럽|중국|미국"],
       listed=True, notboth="1108.4"),
    It("1108", "34", "매출의 10% 이상인 주요 고객 정보", T_SEG + "|수익|매출",
       [r"(?:10%|10％|10퍼센트)[^.]{0,60}고객|고객[^.]{0,60}(?:10%|10％|10퍼센트)"],
       listed=True, notboth="1108.4", cond="단일 외부고객 매출이 전체의 10% 이상일 때만"),
    It("1112", "10", "연결실체 구성 (종속기업 이름·소재지·지분율)", r"종속기업|연결대상|연결실체|일반사항|회사의개요|연결회사|연결범위|개요",
       [r"종속기업|연결대상|종속회사", r"지분율|소유지분|지분비율|보유지분|소유비율"], kind="연결"),
    It("1112", "12", "중요한 비지배지분이 있는 종속기업의 요약 재무정보 등", r"비지배지분|종속기업|연결|일반사항|개요",
       [r"비지배지분", r"요약재무|재무정보|자산|당기순|배당"], kind="연결", when=BS(r"비지배지분", "비지배지분"),
       cond="비지배지분이 연결실체에 중요할 때만"),
    It("1112", "21", "중요한 관계기업·공동기업의 이름·지분율·측정방법·요약 재무정보", r"관계기업|공동기업|지분법|관계회사",
       [r"지분율|소유지분|지분비율|보유지분|소유비율", r"자산|부채|매출|수익|당기순|순이익|요약재무"], notsep=True,
       when=BS(r"관계기업|공동기업|지분법", "관계기업·공동기업 투자")),
    It("1113", "93(2)", "공정가치 서열체계 수준(1·2·3)별 금액", T_FV, [r"수준(?:1|2|3|Ⅰ|Ⅱ|Ⅲ)|Level(?:1|2|3)|서열체계|공정가치위계|공정가치서열"], when=W_FV),
    It("1113", "93(4)", "수준 2·3 공정가치의 가치평가기법과 투입변수", T_FV,
       [r"가치평가기법|평가기법|평가방법|평가모형|현금흐름할인|이항|옵션|시장접근법|이익접근법", r"투입변수|투입요소|관측가능하지않은|관측불가능|할인율|변동성|가정"], when=W_FV),
    It("1113", "93(5)", "수준 3 공정가치의 기초·기말 조정", T_FV, [r"수준3|Level3|수준Ⅲ", r"기초|변동|기말"], when=W_L3, cond="수준 3으로 반복 측정하는 항목이 있을 때만"),
    It("1113", "93(8)", "수준 3 관측할 수 없는 투입변수의 민감도", T_FV,
       [r"민감도|변동(?:시|하는경우|할경우)|(?:상승|하락|증가|감소)(?:시|하는경우|할경우)"], when=W_L3, cond="수준 3으로 반복 측정하는 항목이 있을 때만"),
    It("1115", "114", "수익의 구분 (제품·지역·인식 시기 등)", T_REV, [r"한시점|기간에걸쳐|국내|해외|수출|내수|제품|상품|용역|서비스|재화"]),
    It("1115", "116(1)", "계약자산·계약부채의 기초·기말 잔액", T_CON, [r"계약부채|계약자산"], when=W_CON),
    It("1115", "116(2)", "기초 계약부채 중 당기에 수익으로 인식한 금액", T_CON,
       [r"계약부채", r"기초.{0,150}(?:수익|인식|매출)|수익인식액|(?:수익|매출)으?로(?:인식|대체)(?:한|된)?(?:금액|액)|(?:인식|인식한|인식된)(?:수익|매출).{0,80}(?:기초|전기말)|(?:당기|수익으로|수익을|매출로)(?:인식|대체)"],
       when=W_CON),
    It("1115", "119", "수행의무 정보 (이행 시기·지급 조건·반품·보증 등)", T_REV + "|" + T_POL + "|수익인식", [r"수행의무"]),
    It("1115", "120", "남은 수행의무에 배분한 거래가격과 인식 예상 시기", T_REV + "|계약|수주",
       [r"(?:남은|잔여|미이행|이행되지않은|미충족|이행되지아니한)수행의무|수주잔(?:고|액)|계약잔(?:액|고)"],
       cond="예상 기간이 1년을 넘는 계약이 있을 때만 (1115.121 실무적 간편법을 쓰면 그 사실)"),
    It("1115", "한129.1", "원가기준 투입법 계약(전기 매출의 5% 이상)별 계약일·완성기한·진행률·계약자산·채권", None,
       [r"진행률", r"계약일|수주일", r"(?:완성|완료|준공)(?:기한|예정일|예정|일)|계약상완성|계약기간|공사기간"], when=W_POC,
       cond="계약금액이 직전 연도 매출의 5% 이상인 원가기준 투입법 계약이 있을 때만"),
    It("1115", "한129.4", "추정 변경으로 생긴 계약이익·총계약원가 변동 (부문별)", None,
       [r"추정총계약원가|총계약원가.{0,60}(?:변동|추정|변경)|계약(?:손익|이익).{0,60}(?:변동|영향)|공사손익(?:의)?변동|추정총계약수익"],
       when=W_POC, cond="원가기준 투입법 계약이 있을 때만"),
    It("1116", "53(1)", "사용권자산 종류별 감가상각비", T_LS, [r"사용권자산", r"감가상각"], when=W_LS),
    It("1116", "53(2)", "리스부채 이자비용", T_LS, [r"이자비용|이자원가|이자"], when=W_LS),
    It("1116", "53(3)·(4)", "단기리스·소액 기초자산 리스 비용", T_LS, [r"단기리스|소액(?:기초자산)?(?:리스|자산)|소액기초자산"], when=W_LS,
       cond="단기리스·소액리스 간편법을 쓸 때만"),
    It("1116", "53(7)", "리스의 총 현금유출", T_LS, [r"현금유출|현금지출|현금(?:의)?유출|리스료(?:의)?(?:총)?지급|지급(?:한|된)?리스료|총지급액"], when=W_LS),
    It("1116", "53(10)", "사용권자산 종류별 장부금액", T_LS, [r"사용권자산", r"건물|토지|차량|기계|부동산|운반구|비품|기타"], when=W_LS),
    It("1116", "58", "리스부채 만기분석", T_LS + "|유동성위험|위험관리", [r"리스부채", r"1년(?:이내|미만|이하|초과)|만기|5년"], when=W_LS),
    It("1116", "97", "운용리스 리스제공자: 받을 리스료의 만기분석", T_LS,
       [r"(?:받게될|수취할|수령할|받을|수취하게될)(?:리스료|최소리스료|임대료)|리스료.{0,30}(?:수취|수령|받을)", r"1년|만기"],
       when=W_LR, cond="운용리스로 자산을 빌려줄 때만"),
]
IDS = {it.id: it for it in ITEMS}
assert len(IDS) == len(ITEMS), "점검 항목 번호가 겹칩니다"


RUNHEAD2 = re.compile(r"^.{0,60}?(?:주\s*석|감사보고서|재\s*무\s*제\s*표)\s*(?:[,，]\s*계\s*속|\(\s*계\s*속\s*\))\s*,?\s*")


class Rep(footing.Doc):
    """footing.Doc가 읽는 차례(문단·표)를 그대로 적어 둔다 — 검산(⑬)은 하지 않는다"""

    def __init__(self, name, xml, kind="", label=""):
        self.seq = []
        super().__init__(name, xml, kind, label)

    def para(self, t):
        n0 = len(self.paras)
        super().para(RUNHEAD2.sub("", t or ""))
        if len(self.paras) > n0:
            sec, note, tt = self.paras[-1]
            self.seq.append((sec, note, tt, None))

    def table(self, raw):
        super().table(raw)
        T, w = self.tables[-1]
        self.seq.append((w["sec"], w["note"], None, T))

    def vertical(self, T, w):
        return None

    def horizontal(self, T, w):
        return None

    def statements(self):
        return None


class Text:
    """글 한 덩어리 — 원래 글(t)과 빈칸을 뺀 글(c), c의 자리 → t의 자리(pos)"""

    def __init__(self, t):
        self.t = t
        self.pos = [i for i, ch in enumerate(t) if not ch.isspace()]
        self.c = "".join(t[i] for i in self.pos)

    def cidx(self, oi):
        return bisect.bisect_left(self.pos, oi)


class Unit:
    """찾을 자리 하나 — 주석 하나, 그 안 소제목 한 덩어리, 재무제표 본표, 보고서 전체"""
    __slots__ = ("kind", "no", "title", "sub", "text", "cs", "ce", "order")

    def __init__(self, kind, no, title, sub, text, cs, ce, order):
        self.kind, self.no, self.title, self.sub, self.text, self.cs, self.ce, self.order = kind, no, title, sub, text, cs, ce, order

    def label(self):
        if self.kind == "face":
            return self.title
        if self.kind == "doc":
            return "보고서 전체"
        if self.no:
            head = f"{self.no}. {self.title}"
        else:
            head = self.title if (self.title or "").replace(" ", "") not in ("", "주석") else "주석 첫머리"
        return f"{head} › {self.sub}" if self.sub else head

    def place(self):
        """못 찾은 까닭에 쓰는 곳 이름 — 주석이면 '주석 …'"""
        lb = self.label()
        return lb if self.kind in ("face", "doc") or lb.startswith("주석") else "주석 " + lb


NUMS = (("dot", re.compile(r"\d{1,2}\.\d{1,2}(?:\.\d{1,2})?\.?(?=\s*[^\d\s.,%])")),
        ("dash", re.compile(r"\d{1,2}-\d{1,2}\.?(?=\s*[^\d\s.,%])")),
        ("paren", re.compile(r"\(\d{1,2}\)")),
        ("half", re.compile(r"\d{1,2}\)")),
        ("num", re.compile(r"\d{1,2}\.(?=\s*[^\d\s.,%])")),
        ("kor", re.compile(r"[가나다라마바사아자차카타파하]\.(?=\s*\S)")),
        ("pkor", re.compile(r"\([가나다라마바사아자차카타파하]\)")),
        ("hkor", re.compile(r"[가나다라마바사아자차카타파하]\)")),
        ("circle", re.compile(r"[①-⑳]")),
        ("bracket", re.compile(r"[<\[【〈《](?=[^>\]】〉》]{2,30}[>\]】〉》])")))
TITLE_CUT = 30
FIRST = re.compile(r"(\(\d{1,2}\))|(?<![\d.])(\d{1,2}\))|([①-⑳])|(\([가-하]\))")
WIN = 1500
POLRX = re.compile(T_POL)


def _ctitle(s):
    return re.sub(r"\s+", "", s or "")[:TITLE_CUT]


class Report:
    """보고서 하나 → 찾을 자리들과 해당 여부를 가리는 자료"""

    def __init__(self, d, kind, both, listed):
        self.d, self.kind, self.both, self.listed = d, kind, bool(both), listed
        self.bs = self._rows("BS")
        self.is_ = self._rows("IS")
        self.notes, self.blocks, self.titles = [], [], []
        self._topic = {}
        groups, front, face = OrderedDict(), [], {"BS": [], "IS": [], "SCE": [], "CF": []}
        for sec, note, t, T in d.seq:
            s = t if t is not None else T.text()
            if not s:
                continue
            if sec == "주석":
                groups.setdefault(note, []).append((t is not None, s))
            elif sec in face:
                face[sec].append(s)
            elif sec == "앞부분":
                front.append(s)
        self.front = re.sub(r"\s+", "", " ".join(front))
        order = 0
        for note, parts in groups.items():
            m = re.match(r"(\d{1,2})\.\s*(.*)", note or "")
            no, title = (int(m.group(1)), m.group(2).strip()) if m else (None, "")
            if no is not None:
                self.titles.append((no, _ctitle(title)))
            text, offs = self._join(parts)
            order += 1
            self.notes.append(Unit("note", no, _ctitle(title) if no else "", "", text, 0, len(text.c), order))
            for lv, ttl, orig, a, b in self._blocks(parts, offs, no):
                order += 1
                self.blocks.append(Unit("block", no, _ctitle(title) if no else "", orig, text, text.cidx(a), text.cidx(b), order))
        self.titled = bool(self.titles)
        self.face = []
        for k, nm in (("BS", "재무상태표"), ("IS", "손익계산서"), ("SCE", "자본변동표"), ("CF", "현금흐름표")):
            if face[k]:
                tx = Text(" ".join(face[k]))
                self.face.append(Unit("face", None, nm, "", tx, 0, len(tx.c), 0))
        allp = [(True, x) for x in front] + [(True, x) for k in face for x in face[k]] + [(p, s) for parts in groups.values() for p, s in parts]
        dt_, _ = self._join(allp)
        self.doc = Unit("doc", None, "보고서 전체", "", dt_, 0, len(dt_.c), 0)
        self.sep = SEP()(self)[0] is True

    def _rows(self, sec):
        out = []
        for n, o, per, w in self.d.rows_of(sec):
            v = per[0][0] if per and per[0] else None
            out.append((n, o, v, w.get("unit")))
        return out

    @staticmethod
    def _join(parts):
        buf, offs, at = [], [], 0
        for isp, s in parts:
            offs.append((at, at + len(s), isp, s))
            buf.append(s)
            at += len(s) + 1
        return Text(" ".join(buf)), offs

    @staticmethod
    def _blocks(parts, offs, no):
        """주석 안 소제목 — 번호 모양('2.8'·'(1)'·'1)'·'가.'·'①' 등)이 처음 나온 차례로 층을 매기고, 같거나 위 층 소제목이 나올 때까지를 한 덩어리로"""
        heads, styles = [], []
        for k, (a, b, isp, s) in enumerate(offs):
            if not isp:
                continue
            s2 = s.strip()
            if k == 0 and no is not None and re.match(rf"{no}\s*\.", s2):
                m = FIRST.search(s2, 2, 90)
                rest = s2[m.end():].strip() if m else ""
                if m and re.search(r"[가-힣A-Za-z]", rest[:12]):
                    st = m.group(1) and "paren" or m.group(2) and "half" or m.group(3) and "circle" or "pkor"
                    heads.append((k, st, rest[:40], a + m.start()))
                    if st not in styles:
                        styles.append(st)
                continue
            for st, rx in NUMS:
                m = rx.match(s2)
                if not m:
                    continue
                rest = s2[m.end():].strip()
                if not re.search(r"[가-힣A-Za-z]", rest[:12]):
                    break
                heads.append((k, st, rest[:40], a))
                if st not in styles:
                    styles.append(st)
                break
        lv = {st: i for i, st in enumerate(styles)}
        out = []
        for h, (k, st, orig, at) in enumerate(heads):
            end = len(offs)
            for k2, st2, _, _ in heads[h + 1:]:
                if lv[st2] <= lv[st]:
                    end = k2
                    break
            out.append((lv[st], _ctitle(orig), orig, at, offs[end - 1][1]))
        return out

    def topic_units(self, rx):
        key = rx.pattern
        got = self._topic.get(key)
        if got is None:
            got = [u for u in self.blocks if rx.search(_ctitle(u.sub))] + [u for u in self.notes if u.no is not None and rx.search(u.title)]
            self._topic[key] = got
        return got

    def window_units(self, rx):
        """회계정책 주석 안에서 번호 없이 적은 소제목 — 볼 곳 낱말이 나온 자리부터 1,500자(빈칸 뺀 글자)를 한 자리로 본다"""
        key = "w:" + rx.pattern
        got = self._topic.get(key)
        if got is None:
            got = []
            for u in self.notes:
                if u.no is None or not POLRX.search(u.title):
                    continue
                last = -10 ** 9
                for m in rx.finditer(u.text.c, u.cs, u.ce):
                    if m.start() < last + 400:
                        continue
                    last = m.start()
                    got.append(Unit("win", u.no, u.title, f"'{m.group()}' 둘레", u.text, m.start(), min(u.ce, m.start() + WIN), u.order))
                    if len(got) >= 40:
                        break
            self._topic[key] = got
        return got

    def units(self, it):
        if it.scope == "doc":
            return [self.doc]
        if not self.titled:
            return [self.doc] if it.face else self.notes
        if it.topic is None:
            return self.notes
        us = self.topic_units(it.topic)
        return us + self.face if it.face else us


TOKS = re.compile(r"[가-힣A-Za-z]{2,}|\d+%")


def _toks(srcs):
    out = set()
    for s in srcs:
        s = re.sub(r"\(\?<?![^()]*\)|\\[dDsSwW]|\{\d+(?:,\d+)?\}|\[[^\]]*\]", " ", s)
        out.update(TOKS.findall(s))
    return sorted(out, key=len, reverse=True)


def snippet(u, m, needs):
    """찾은 자리 둘레 글 (원래 띄어쓰기) — hl = 낱말 자리 [[처음, 끝], …] (글 안 자리)"""
    tx = u.text
    o1 = tx.pos[m.start()]
    o2 = tx.pos[min(m.end(), len(tx.pos)) - 1] + 1
    ua = tx.pos[u.cs] if u.cs < len(tx.pos) else 0
    ub = tx.pos[u.ce - 1] + 1 if u.ce > 0 else len(tx.t)
    a = max(ua, o1 - 70)
    b = min(ub, max(o2, o1 + 120) + 60, a + 320)
    ca, cb = tx.cidx(a), tx.cidx(b)
    win = tx.c[ca:cb]
    taken = bytearray(len(win))
    hl = []
    for tk in _toks([n.pattern for n in needs]):
        for mm in re.finditer(re.escape(tk), win):
            if any(taken[mm.start():mm.end()]):
                continue
            taken[mm.start():mm.end()] = b"\x01" * (mm.end() - mm.start())
            hl.append([tx.pos[ca + mm.start()] - a, tx.pos[ca + mm.end() - 1] + 1 - a])
            if len(hl) >= 24:
                break
    text = tx.t[a:b]
    return {"text": text, "hl": sorted(hl), "pre": a > ua, "post": b < ub}


def find(it, R):
    """→ (찾은 자리, 맞은 것들) 또는 (None, 가장 많이 맞은 자리, 못 찾은 낱말)"""
    us = R.units(it)
    if it.topic is not None and it.scope is None and R.titled:
        us = us + R.window_units(it.topic)
        if it.fallback:
            us = us + R.notes
    best = (None, -1, None)
    for u in us:
        ms = []
        for rx in it.need:
            m = rx.search(u.text.c, u.cs, u.ce)
            if not m:
                break
            ms.append(m)
        if len(ms) == len(it.need):
            return u, ms, None
        if len(ms) > best[1]:
            best = (u, len(ms), it.need[len(ms)])
    return None, best, us


def words(rx):
    """정규식 → 기준표에 보일 낱말 (나온 차례, 8개까지). 빼는 낱말 (?!원가|자금)은 넣지 않는다"""
    s = rx.pattern if hasattr(rx, "pattern") else str(rx)
    s = re.sub(r"\(\?<?![^()]*\)|\\[dDsSwW]|\{\d+(?:,\d+)?\}|\[[^\]]*\]", " ", s)
    out = []
    for t in TOKS.findall(s):
        if t not in out:
            out.append(t)
    if not out and "\\d{4}" in rx_src(rx):
        return "날짜 (YYYY년 M월 D일)"
    return " · ".join(out[:8]) or "글자"


def rx_src(rx):
    return rx.pattern if hasattr(rx, "pattern") else str(rx)


def judge(it, R):
    out = {"id": it.id, "std": it.std, "sname": STD[it.std], "para": it.para, "say": it.say, "cond": it.cond, "st": "", "why": "", "where": "", "snip": None, "app": ""}
    if it.kind and R.kind != it.kind:
        out.update(st="na", why=f"{it.kind}재무제표 항목 — 이 보고서는 {R.kind}재무제표")
        return out
    if it.notboth and R.kind == "별도" and R.both:
        out.update(st="na", why=f"연결재무제표와 같이 내는 별도재무제표에는 요구하지 않음 ({it.notboth})")
        return out
    if it.notsep and R.sep:
        out.update(st="na", why="1027호를 적용하는 별도재무제표에는 1112호를 적용하지 않음 (1112.6(2))")
        return out
    if it.listed and R.listed is False:
        out.update(st="na", why="비상장 — 보통주(또는 채무·지분상품)가 공개시장에서 거래되는 회사에만 요구 (1033.2·1108.2)")
        return out
    w = it.when(R) if it.when else (True, "")
    out["app"] = w[1]
    if it.special == "op":
        if not R.is_:
            out.update(st="unk", why="손익계산서 줄을 읽지 못함")
            return out
        for n, o, v, u in R.is_:
            if re.match(r"영업(?:이익|손실|손익)", n):
                out.update(st="ok", where="손익계산서", why=f"손익계산서 '{o}' 줄", snip={"text": f"{o}  {_num(v, u) if v is not None else ''}", "hl": [[0, len(o)]], "pre": False, "post": False})
                return out
        out.update(st="miss", why="손익계산서에 '영업이익(손실)' 줄이 없음")
        return out
    u, ms, extra = find(it, R)
    if u is not None:
        out.update(st="ok", where=u.label(), snip=snippet(u, ms[0], it.need))
        if u.kind == "doc" or not R.titled:
            out["where"] = "보고서 안 (주석 제목을 읽지 못함)" if not R.titled else "보고서 안"
        return out
    bu, nmatch, miss_rx = ms if isinstance(ms, tuple) else (None, 0, None)
    us = extra or []
    if not us:
        place = f"제목에 '{words(it.topic)}'가 든 주석·소제목을 찾지 못함" if it.topic is not None else "주석을 읽지 못함"
    elif bu is not None and miss_rx is not None:
        place = f"{len(us)}곳(예: {bu.place()})을 봤으나 '{words(miss_rx)}'를 찾지 못함"
    else:
        place = "낱말을 찾지 못함"
    must = it.must(R) if it.must else (None, "")
    if it.listed and R.listed is None:
        out.update(st="unk", why="상장 여부를 몰라 해당하는지 가리지 못함 · " + place)
    elif w[0] is False:
        out.update(st="unseen", why=w[1] + " · " + place)
    elif w[0] is None:
        out.update(st="unk", why=w[1] + " · " + place)
    elif it.cond and must[0] is not True:
        out.update(st="cond", why=place)
    else:
        out.update(st="miss", why=(f"해당: {must[1]} · " if must[0] else "") + place)
    return out


def check(d, kind, both, listed):
    R = Report(d, kind, both, listed)
    items = [judge(it, R) for it in ITEMS]
    cnt = Counter(x["st"] for x in items)
    say = []
    if not R.titled:
        say.append("주석 제목('1. 일반사항' 같은 번호 제목)을 읽지 못해 주석을 가르지 않고 보고서 전체에서 낱말을 찾았습니다 — '있음'이 실제보다 많을 수 있습니다.")
    if not R.bs:
        say.append("재무상태표 줄을 읽지 못해 계정으로 가리는 해당 여부는 '해당 여부 모름'으로 두었습니다.")
    if listed is None and any(it.listed for it in ITEMS):
        say.append("상장 여부를 몰라 상장사에만 요구되는 주당이익·영업부문 항목은 찾기만 했습니다.")
    return R, items, {k: cnt.get(k, 0) for k in STATUS}, say


def docline(d, kind, src, url):
    return {"label": f"{kind}감사보고서" if kind == "연결" else "감사보고서", "name": d.name, "src": src, "url": url,
            "fy": f"{d.fy[0]}-{d.fy[1]:02d}-{d.fy[2]:02d}" if d.known else ""}


def assemble(docs, head):
    """docs: [(kind, Rep, src, url)] — 같은 해 보고서들. 연결과 별도가 모두 있으면 별도에는 '연결과 같이 내는' 규칙이 걸린다"""
    kinds = {k for k, *_ in docs}
    both = {"연결", "별도"} <= kinds
    groups = []
    for k, d, src, url in docs:
        R, items, cnt, say = check(d, k, both, head.get("listed"))
        groups.append(dict(kind=k, doc=docline(d, k, src, url), notes=len(R.titles), count=cnt, items=items, say=say))
    rid = f"{int(time.time() * 1000):x}"
    out = dict(head, id=rid, made=dt.datetime.now().strftime("%Y-%m-%d %H:%M"), groups=groups, both=both)
    _LAST[rid] = out
    while len(_LAST) > KEEP:
        _LAST.popitem(last=False)
    return out


def listed_of(v):
    if v in (True, "true", "상장", "y", "1", 1):
        return True
    if v in (False, "false", "비상장", "n", "0", 0):
        return False
    return None


def from_dart(corp_code, year=None, name="", listed=None):
    lst, nm = footing.reports(corp_code)
    name = name or nm
    if not lst:
        raise ValueError("최근 4년 안에 사업보고서·감사보고서 공시가 없습니다 (DART 정기공시·외부감사관련 목록).")
    years = sorted({o["y"] for o in lst}, reverse=True)
    y = int(year) if str(year or "").strip() else years[0]
    if y not in years:
        raise ValueError(f"{y}년 사업보고서·감사보고서가 없습니다 — 있는 해: {', '.join(map(str, years))}")
    cur = footing.load_period(lst, y)
    if not cur:
        raise ValueError(f"{y}년 공시에서 감사보고서 원문을 찾지 못했습니다.")
    url = "https://dart.fss.or.kr/dsaf001/main.do?rcpNo="
    docs = []
    for k in ("연결", "별도"):
        if k in cur:
            x, o = cur[k]
            lab = f"{k}감사보고서" if k == "연결" else "감사보고서"
            docs.append((k, Rep(o["rcept_no"], x, k, lab), f"{o['nm']} · {o['date']} 접수" + (" · 붙임" if o["kind"] == "사업" else ""), url + o["rcept_no"]))
    return assemble(docs, {"mode": "dart", "corp": name, "year": y, "listed": listed})


def from_files(st):
    fs = st.get("files") or ([st["cur"]] if st.get("cur") else [])
    if not fs:
        raise ValueError("감사보고서 파일을 넣어 주세요.")
    got = OrderedDict()
    for f in fs[:2]:
        for n, k, t in footing.file_docs(f):
            got.setdefault(k, (n, t))
    docs = []
    for k in ("연결", "별도"):
        if k in got:
            n, t = got[k]
            docs.append((k, Rep(n, t, k, f"{k}감사보고서" if k == "연결" else "감사보고서"), f"파일 {n}", ""))
    if not docs:
        raise ValueError("파일에서 감사보고서를 찾지 못했습니다.")
    return assemble(docs, {"mode": "file", "corp": str(st.get("corp") or ""), "listed": listed_of(st.get("listed"))})


def criteria():
    stds = []
    for it in ITEMS:
        if not stds or stds[-1]["std"] != it.std:
            stds.append({"std": it.std, "name": STD[it.std], "items": []})
        scope = []
        if it.kind:
            scope.append(f"{it.kind}재무제표만")
        if it.listed:
            scope.append("상장사만")
        if it.notboth:
            scope.append(f"연결과 같이 내는 별도에는 요구 안 함 ({it.notboth})")
        if it.notsep:
            scope.append("별도재무제표에는 요구 안 함 (1112.6(2))")
        if it.special == "op":
            where, need = "손익계산서 본문", "'영업이익(손실)'로 시작하는 줄"
        else:
            where = ("보고서 전체 (재무제표 본표 포함)" if it.scope == "doc" else "주석 어디든" if it.topic is None
                     else f"제목에 {words(it.topic)}" + (" (재무제표 본표도)" if it.face else ""))
            need = " + ".join(f"[{words(n)}]" for n in it.need if n.pattern != ".") or "제목만 있으면 됨"
        stds[-1]["items"].append({"para": it.para, "say": it.say, "where": where, "need": need,
                                  "when": it.when.say if it.when else "늘 해당", "cond": it.cond,
                                  "must": it.must.say if it.must else "", "scope": " · ".join(scope)})
    return {
        "stds": stds,
        "n": len(ITEMS),
        "status": [{"k": k, "name": STATUS[k], "say": STATUS_SAY[k]} for k in STATUS],
        "how": "항목마다 '볼 곳'(주석이나 소제목의 제목 낱말)을 먼저 고르고, 그 주석 하나 또는 소제목 한 덩어리 안에서 '함께 있어야 할 낱말' 묶음이 "
               "모두 나오면 '있음'으로 적습니다 (낱말은 띄어쓰기를 빼고 찾고, 한 묶음 안의 낱말은 그 가운데 하나만 있으면 됩니다). "
               "소제목은 '2.8'·'(1)'·'1)'·'가.'·'①' 같은 번호 모양이 주석 안에서 처음 나온 차례로 층을 매겨 가릅니다.",
        "when": "해당 여부는 재무제표 본표의 계정 줄(당기 금액이 0이 아닌 줄)과 주석의 제목·글로 가늠만 합니다 — 중요성, 거래의 실제 성격은 감사인이 판단합니다.",
        "means": "'못 찾음'은 공시가 빠졌다는 뜻이 아니라 정해 둔 낱말로 찾지 못했다는 뜻입니다. '있음'도 내용이 충분하다는 뜻이 아니라 그 자리에 공시가 있는 듯하다는 뜻입니다 — 찾은 글을 눈으로 읽어 확인해 주세요.",
        "read": "공시: 사업보고서에 붙은 감사보고서·연결감사보고서(사업보고서가 없으면 감사보고서 공시 본문)를 DART에서 한 번씩 받습니다 — 회사마다 2~3회 조회, ⑬ 감사보고서 검산과 같은 캐시. "
                "PC 파일: DART XML·HTML·ZIP(DART 원문 묶음)·DSD — 이 화면 안에서만 읽고 저장하지 않으며 바깥으로 보내지 않습니다.",
        "listed": "상장 여부: 공시에서 부르면 회사 목록의 종목코드가 있으면 상장으로 봅니다(바꿀 수 있음). 파일로 넣으면 고른 값을 씁니다.",
        "skip": ["공시 내용이 충분한지, 숫자가 맞는지 (숫자 대사는 ⑬ 감사보고서 검산)",
                 "기준서의 모든 공시 문단 — 상장사 감사보고서에 자주 나오는 문단만 골랐습니다. 금융업(1104 보험계약 등)·농림어업(1041)·탐사평가(1106)·초인플레이션(1029)·중간재무제표(1034)·최초채택(1101)·연결범위 판단(1110) 등은 없음",
                 "중요성 — 금액이 작아 공시를 생략한 경우를 가리지 못합니다",
                 "그림으로 넣은 표, PDF·한글·워드 파일",
                 "사업보고서 본문의 다른 장 (감사보고서 원문만 읽음)",
                 "상법·자본시장법 등 다른 법령이 요구하는 공시 (한138.1 이익잉여금처분계산서만 봄)"],
        "src": SRC, "checked": CHECKED,
        "tested": "낱말은 DART에 공시된 사업보고서 37건에 붙은 감사보고서 61건(연결 24·별도 37, 2025~2026년 공시)으로 맞춰 봤습니다.",
    }


def xlsx(rid, marks):
    R = _LAST.get(str(rid or ""))
    if not R:
        raise ValueError("결과가 메모리에 없습니다 — [점검하기]를 다시 눌러 주세요 (대시보드를 다시 켜거나 결과를 여러 번 새로 만들면 지워집니다).")
    marks = marks or {}
    bk = xlw.Book()
    s = bk.sheet("요약", widths=[26, 100])
    s.row(["공시 점검표 — 감사보고서 주석의 K-IFRS 필수 공시"], ["title"])
    s.blank()
    lst = {True: "상장", False: "비상장", None: "모름"}[R.get("listed")]
    info = [("회사", R.get("corp") or ""), ("사업연도", str(R.get("year") or "")), ("읽은 곳", "DART 공시" if R.get("mode") == "dart" else "PC 파일"),
            ("상장 여부", lst), ("만든 시각", R["made"]), ("만든 곳", "대시보드 ⑯ 공시 점검표"),
            ("점검 항목", f"{len(ITEMS)}개 (기준서 {len({it.std for it in ITEMS})}개)"), ("기준서 대조", f"{SRC} · {CHECKED}")]
    for k, v in info:
        s.row([k, v], ["b", ""])
    s.blank()
    s.head(["보고서"] + [STATUS[k] for k in STATUS])
    for g in R["groups"]:
        s.row([f"{g['doc']['label']} ({g['doc']['src']})"] + [g["count"][k] for k in STATUS], ["b"] + ["num"] * len(STATUS))
    s.blank()
    for k in STATUS:
        s.row([STATUS[k], STATUS_SAY[k]], ["b", ""])
    for g in R["groups"]:
        for x in g["say"]:
            s.row(["알림", f"{g['kind']}: {x}"], ["b", ""])
    s.row(["읽는 법", "'못 찾음'은 빠졌다는 뜻이 아니라 정해 둔 낱말로 찾지 못했다는 뜻입니다. '있음'은 찾은 자리를 눈으로 읽어 확인해 주세요."], ["b", ""])

    s = bk.sheet("점검표", widths=[8, 26, 12, 46, 14, 34, 70, 44, 34, 8, 8, 36], freeze=1, filt=True)
    s.head(["보고서", "기준서", "문단", "점검할 공시", "판정", "찾은 곳", "찾은 글", "까닭 · 해당 근거", "해당할 때만", "확인함", "해당 없음", "메모"])
    for gi, g in enumerate(R["groups"]):
        for x in g["items"]:
            m = marks.get(f"{gi}:{x['id']}") or {}
            snip = x["snip"]["text"] if x["snip"] else ""
            why = " · ".join(v for v in (x["why"], (f"해당 근거: {x['app']}" if x["app"] and x["st"] in ("ok", "miss") else "")) if v)
            s.row([g["kind"], f"{x['std']} {STD[x['std']]}", x["para"], x["say"], STATUS[x["st"]], x["where"], snip, why, x["cond"],
                   "○" if m.get("ok") else "", "○" if m.get("na") else "", m.get("memo") or ""])

    c = criteria()
    s = bk.sheet("기준", widths=[24, 12, 46, 34, 50, 40, 36, 30], freeze=1, filt=True)
    s.head(["기준서", "문단", "점검할 공시", "볼 곳", "함께 있어야 할 낱말", "해당 여부", "해당할 때만", "요구 범위"])
    for sd in c["stds"]:
        for x in sd["items"]:
            s.row([f"{sd['std']} {sd['name']}", x["para"], x["say"], x["where"], x["need"], x["when"] + (f" · 이게 보이면 꼭: {x['must']}" if x["must"] else ""),
                   x["cond"], x["scope"]])
    s.blank()
    for k in ("how", "when", "means", "read", "listed"):
        s.row([c[k]])
    for x in c["skip"]:
        s.row(["보지 않는 것: " + x])
    s.row([f"기준서 문단은 {SRC}으로 {CHECKED}에 대조했습니다. {c['tested']}"])
    corp = re.sub(r'[\\/:*?"<>|]', "", R.get("corp") or "") or "회사"
    return bk.bytes(), f"공시점검표_{corp}_{R.get('year') or ''}.xlsx".replace("_.xlsx", ".xlsx")


def route(method, path, q, body):
    if path == "/api/disclose/rules":
        return 200, criteria(), JSON, None
    if method != "POST":
        return 404, {"error": "not found"}, JSON, None
    st = json.loads(body or "{}")
    if path == "/api/disclose/dart":
        cc = str(st.get("corp_code") or "")
        if not re.fullmatch(r"\d{8}", cc):
            raise ValueError("회사를 먼저 찾아 주세요.")
        return 200, from_dart(cc, st.get("year"), str(st.get("name") or ""), listed_of(st.get("listed"))), JSON, None
    if path == "/api/disclose/file":
        return 200, from_files(st), JSON, None
    if path == "/api/disclose/xlsx":
        data, name = xlsx(st.get("id"), st.get("marks") or {})
        return 200, data, XLSX, {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(name)}"}
    return 404, {"error": "not found"}, JSON, None
