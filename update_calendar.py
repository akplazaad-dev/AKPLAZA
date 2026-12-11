# -*- coding: utf-8 -*-
"""
================================================================================
 AK PLAZA 카드 사은혜택 자동 입력 프로그램  (PPT / PDF 지원)
================================================================================

[이 프로그램이 하는 일]
  1) 이번 달 "제휴 판촉 캘린더" 파일(PPT 권장, PDF도 가능)에서
     카드 사은혜택 내용을 읽어옵니다.
  2) 엑셀 양식의 노란색 칸(주차별 "지원 사항" 칸)에 그 내용을 채워 넣습니다.
     - 월간(한 달 내내) 공통 혜택 → 5개 주차 칸 모두에
     - 특정 날짜 행사 → 날짜가 속한 그 주차 칸에만
  3) 원본은 그대로 두고, 내용이 채워진 "새 엑셀 파일"을 만들어 줍니다.
  4) 사람이 눈으로 확인하기 좋게 "검토용 텍스트 파일"도 함께 만들어 줍니다.

[왜 PPT를 권장하나요?]
  PDF는 글자를 화면 위치 순서로 뽑아, 이미지에 겹친 행사 글자가 뒤섞일 수
  있습니다. PPT는 글상자마다 글자가 온전히 남아 있어, 특정 날짜 행사까지
  정확하게 읽어 각 주차에 배치할 수 있습니다.

[사용 방법 - 아주 간단하게]
  - 이 프로그램 파일과 같은 폴더에
      · 엑셀 양식 파일 1개 (예: 사전고지_양식.xlsx)
      · 이번 달 PPT 파일 1개 (없으면 PDF 파일)
    를 넣어 두고 "실행하기.bat" 을 더블클릭하면 됩니다.
  - 자세한 설치/실행 방법은 함께 들어 있는 "사용설명서.md" 파일을 보세요.

  (고급) 파일을 직접 지정하려면:
      python update_calendar.py  "양식.xlsx"  "이번달.pptx"
--------------------------------------------------------------------------------
"""

import os
import re
import sys
import glob
import datetime
import calendar

# 윈도우 한글 콘솔에서 특수문자를 출력해도 오류로 멈추지 않도록 설정합니다.
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# ------------------------------------------------------------------------------
# [설정] 여기 값만 필요할 때 바꾸면 됩니다. (보통은 그대로 두세요)
# ------------------------------------------------------------------------------

프로그램_버전 = "2026.12.11c"                         # 문제 확인 시 어떤 버전인지 알 수 있도록 표시

SHEET_NAME = "사전고지(본부)"                      # 내용을 채울 시트(탭) 이름
YELLOW_CELLS = ["H9", "H14", "H18", "H22", "H26"]  # 1~5주차 노란색 칸 위치
PERIOD_CELLS = ["E6", "E11", "E15", "E19", "E23"]  # 1~5주차 '기간' 칸 위치
SEND_CELLS = ["H6", "H11", "H15", "H19", "H23"]    # 1~5주차 '발송일' 칸 위치
# 1~5주차 채널별 세부 발송 일정 칸 (APP DM, 카카오톡) - 안의 '10/2字' 같은 날짜도 발송일에 맞춰 옮깁니다
CHANNEL_CELLS = [("H8", "I8"), ("H13", "I13"), ("H17", "I17"), ("H21", "I21"), ("H25", "I25")]

# 특정 날짜 행사에서 카드사로 인정할 낱말들
CARD_KW = ("신한", "네이버", "KB", "NH", "PAYCO", "페이", "일반", "BC", "카카오")

# 행사 기간과 상관없이 '1~5주차 모든 칸'에 넣을 행사 (행사명 일부만 적어도 됩니다)
#   예) 그랜드 세일 은 10/30~11/1 행사지만 모든 주차 칸에 넣습니다.
전주차_행사 = ["그랜드 세일"]

# 실행할 때 '포함할지 선택'할 수 있는 특정 날짜 행사
에이클래스_행사명 = "A*CLASS"


# ==============================================================================
# 공통 도우미 함수
# ==============================================================================

def sp(s):
    """여러 칸의 공백을 한 칸으로 정리합니다."""
    return re.sub(r"[ \t]+", " ", str(s)).strip()


def md(m, d, 기준월=None):
    """월/일을 비교하기 쉬운 숫자로: 10월 5일 → 1005.
    해가 바뀌는 주차도 순서가 맞도록, 문서가 연말(10~12월)인데 1~3월 날짜면 다음 해로,
    문서가 연초(1~3월)인데 10~12월 날짜면 전년도로 계산합니다. (예: 12월 문서의 1/2 → 1302)"""
    if 기준월:
        if 기준월 >= 10 and m <= 3:
            m += 12
        elif 기준월 <= 3 and m >= 10:
            m -= 12
    return m * 100 + d


def 날짜구간_파싱(txt, 기준월=None):
    """'10/2~5', '10/16~22', '10/30~11/1', '10/1~31' → (시작, 끝) 숫자. 없으면 None.
    '10/30~2' 처럼 끝 날짜의 월이 생략됐는데 시작일보다 작으면 다음 달로 봅니다."""
    m = re.search(r"(\d{1,2})/(\d{1,2})\s*~\s*(?:(\d{1,2})/)?(\d{1,2})", txt)
    if not m:
        return None
    m1, d1 = int(m.group(1)), int(m.group(2))
    d2 = int(m.group(4))
    if m.group(3):
        m2 = int(m.group(3))
    else:
        m2 = m1 + 1 if d2 < d1 else m1
        if m2 == 13:
            m2 = 1
    return (md(m1, d1, 기준월), md(m2, d2, 기준월))


def 기간정리(paren):
    """'월간, 수/분/평/원, 점-페이각 50%' → '월간, 수/분/평/원' 처럼 앞부분만 남깁니다.
    '월간, 4개점+광' 처럼 적혀 있으면 '월간, 수/분/평/원/광' 으로 바꿉니다."""
    inner = 점포정리(sp(paren))
    inner = re.sub(r"(수/분/평/원)\s*\+\s*", r"\1/", inner)
    m = re.match(r"(월간|\d{1,2}/\d{1,2}[~\d/]*)\s*,\s*([수분평원광/]+)", inner)
    return "{}, {}".format(m.group(1), m.group(2)) if m else inner


def 카드사_정리(s):
    """'신한 Plus 발급 ①' → '신한Plus 발급①' 처럼 보기 좋게 다듬습니다."""
    return (sp(s).replace("신한 Plus", "신한Plus")
                 .replace("발급 ①", "발급①").replace("발급 ②", "발급②"))


def 점포정리(s):
    """'4개점' 같은 표현을 실제 점포 표기 '수/분/평/원'으로 바꿉니다. ('분' 등 단일점포는 유지)"""
    return re.sub(r"\d+\s*개점", "수/분/평/원", str(s))


def 예_아니오(질문, 기본=True):
    """사용자에게 예/아니오를 물어봅니다. 그냥 Enter를 누르면 '기본'값을 씁니다.
    (자동 실행 등으로 입력을 받을 수 없으면 기본값을 사용합니다.)"""
    표시 = "Y/n" if 기본 else "y/N"
    try:
        답 = input("{} ({}): ".format(질문, 표시)).strip().lower()
    except Exception:
        return 기본
    if 답 == "":
        return 기본
    if 답 in ("y", "yes", "네", "예", "o", "ㅛ"):
        return True
    if 답 in ("n", "no", "아니오", "아니요", "x", "ㅜ"):
        return False
    return 기본


def 기본율_노트(t1):
    """
    가전/가구 글상자에서 '기본 9%'(또는 '기본 7.5%')와 '등록 신한P 10%'(또는 '등록 신한 9%')를
    찾아 ※ 문구를 만듭니다. 카드 이름(신한P / 신한)은 PPT에 적힌 대로 씁니다.
    """
    기본 = re.search(r"기본\s*(\d+(?:\.\d+)?)\s*%", t1)
    등록 = re.search(r"등록\s*(신한\s*P?)\s*(\d+(?:\.\d+)?)\s*%", t1)
    카드 = 등록.group(1).replace(" ", "") if 등록 else "신한P"
    증정 = re.search(r"증정률\s*\+\s*(\d+(?:\.\d+)?)\s*%", t1)
    증정률 = "+{}%".format(증정.group(1)) if 증정 else "+1%"
    if 기본 and 등록:
        return "※ 기본 {}%, {} 네이버페이 등록 시 {}%".format(기본.group(1), 카드, 등록.group(2))
    if 기본:
        return "※ 기본 {}%, {} 네이버페이 등록 시 증정률 {}".format(기본.group(1), 카드, 증정률)
    return "※ {} 네이버페이 등록 시 증정률 {}".format(카드, 증정률)


def 일부브랜드_노트(t1):
    """'(일부 참여 브랜드 9%)' 가 있으면 '※ 일부 참여브랜드 9%' 문구를 만듭니다. 없으면 ''."""
    m = re.search(r"일부\s*참여\s*브랜드\s*(\d+(?:\.\d+)?)\s*%", t1)
    return "※ 일부 참여브랜드 {}%".format(m.group(1)) if m else ""


# ==============================================================================
# 주차 범위 읽기 (엑셀의 '기간' 칸에서)
# ==============================================================================

def 주차범위_읽기(ws, 월):
    """
    엑셀 E칸('10월 1주차 10/1~10/7')에서 주차별 (시작,끝) 날짜를 읽어옵니다.
    못 읽으면 그 달 기준의 기본값으로 대체합니다.
    """
    구간 = []
    for cell in PERIOD_CELLS:
        try:
            v = str(ws[cell].value or "")
        except Exception:
            v = ""
        구간.append(날짜구간_파싱(v, 월))
    # 하나라도 못 읽었으면, 못 읽은 칸만 넉넉한 기본값으로 채웁니다.
    for i, g in enumerate(구간):
        if g is None:
            구간[i] = (md(월 or 1, 1, 월), md((월 or 1) % 12 + 1, 5, 월))
    return 구간


def 양식월_확인(구간, 문서월):
    """
    엑셀 양식의 주차 기간이 문서(PPT/PDF)의 달을 포함하는지 확인합니다.
    예) 11월 PPT인데 양식 기간이 10/1~10/29 뿐이면 → 지난달 양식을 쓴 것.
    돌려주는 값: 경고 문장 (문제 없으면 "")
    """
    if not 문서월 or not 구간:
        return ""
    시작, 끝 = md(문서월, 1, 문서월), md(문서월, 31, 문서월)
    겹침 = [g for g in 구간 if g and g[0] <= 끝 and g[1] >= 시작]
    # 주차 대부분이 그 달에 걸쳐 있어야 정상입니다. (지난달 양식은 마지막 주만 살짝 겹침)
    if len(겹침) * 2 > len(구간):
        return ""
    return ("엑셀 양식의 주차 기간(E칸)이 {}월과 맞지 않습니다. "
            "지난달 양식을 넣으신 것 같습니다. {}월 양식을 넣어 주세요.").format(문서월, 문서월)


def 주차찾기(rng, 주차구간):
    """날짜 구간이 겹치는 주차 번호(0~4) 목록. 날짜가 없으면 모든 주차."""
    if rng is None:
        return list(range(len(주차구간)))
    s, e = rng
    return [i for i, g in enumerate(주차구간) if g and s <= g[1] and e >= g[0]]


# ==============================================================================
# 양식의 '기간' / '발송일' 자동 업데이트
#   - 기간: 금요일 ~ 다음 주 목요일 (예: 2027년 1월 1주차 1/1~1/7, 2주차 1/8~1/14 …)
#   - 1주차: 그 달 날짜가 4일 이상 들어간 첫 '금~목' 주
#     (예: 11월은 10/30~11/5, 2027년 1월은 1/1~1/7, 12월은 12/4~12/10)
#   - 발송일: 각 주의 금요일 (창에서 달력으로 바꿀 수 있음)
# ==============================================================================

요일글자 = "월화수목금토일"
_하루 = datetime.timedelta(days=1)


def 날짜글(d):
    """date → '1/8'"""
    return "{}/{}".format(d.month, d.day)


def 날짜요일글(d):
    """date → '1/8(금)'"""
    return "{}/{}({})".format(d.month, d.day, 요일글자[d.weekday()])


def 문서연도(연):
    """'26년'의 26 → 2026. 없으면 올해."""
    return 2000 + 연 if 연 is not None else datetime.date.today().year


def 월간기간(연도, 월):
    """그 달의 1일~말일: (2027, 1) → '1/1~1/31', (2027, 2) → '2/1~2/28'"""
    return "{0}/1~{0}/{1}".format(월, calendar.monthrange(연도, 월)[1])


def 월간_날짜로(덩어리, 연도, 월):
    """혜택 문장의 '※ 월간, 수/분/평/원' 줄을 '※ 1/1~1/31, 수/분/평/원' 처럼 바꿉니다."""
    return re.sub(r"(?m)^※ 월간(?=\s*,|\s*$)", "※ " + 월간기간(연도, 월), 덩어리)


def 기본_주차설정(연도, 월, 주수=5):
    """
    그 달의 기본 주차를 계산합니다. 각 주는 금요일 시작, 다음 주 목요일 끝.
    돌려주는 값: [{"시작": date, "끝": date, "발송일": date}, ...] (5개)
    """
    첫날 = datetime.date(연도, 월, 1)
    시작 = 첫날 - (첫날.weekday() - 4) % 7 * _하루      # 1일이 들어 있는 주의 금요일
    if (시작 + 3 * _하루).month != 월:                  # 그 달 날짜가 3일 이하인 주면 다음 주부터
        시작 += 7 * _하루
    return [{"시작": 시작 + 7 * i * _하루,
             "끝": 시작 + (7 * i + 6) * _하루,
             "발송일": 시작 + 7 * i * _하루} for i in range(주수)]


def 주차설정_구간(설정, 기준월):
    """주차 설정(date) → 행사 배치에 쓰는 (시작, 끝) 숫자 구간."""
    return [(md(s["시작"].month, s["시작"].day, 기준월), md(s["끝"].month, s["끝"].day, 기준월))
            for s in 설정]


def _월일(글):
    """'10/30字', '10월 5주차\\n10/30~11/5' 등에서 첫 'M/D'를 (월, 일)로."""
    m = re.search(r"(\d{1,2})/(\d{1,2})", str(글 or ""))
    return (int(m.group(1)), int(m.group(2))) if m else None


def _날짜로(월일, 연도, 주월):
    """(월, 일)을 date로. 주월(그 양식의 주된 달)과 해가 다르면 앞뒤 해로 맞춥니다."""
    월, 일 = 월일
    if 주월 == 12 and 월 == 1:
        연도 += 1
    elif 주월 == 1 and 월 == 12:
        연도 -= 1
    try:
        return datetime.date(연도, 월, 일)
    except ValueError:
        return None


def _양식연도추정(ws, 기준연도):
    """
    지난 양식에 적힌 날짜(기간 시작일, 발송일)가 금요일에 가장 많이 맞는 해를 찾습니다.
    (지난 양식은 연도가 안 적혀 있어서, 요일로 연도를 알아냅니다. 확실치 않으면 None)
    돌려주는 값: (연도, 주월) 또는 (None, None)
    """
    월일들 = [_월일(ws[c].value) for c in PERIOD_CELLS + SEND_CELLS]
    월일들 = [x for x in 월일들 if x]
    if not 월일들:
        return None, None
    월들 = [x[0] for x in 월일들]
    주월 = max(set(월들), key=월들.count)
    점수 = []
    for 연도 in range(기준연도 - 2, 기준연도 + 2):
        날짜들 = [_날짜로(x, 연도, 주월) for x in 월일들]
        금 = sum(1 for d in 날짜들 if d and d.weekday() == 4)
        점수.append((금, -abs(연도 - 기준연도), 연도))
    금, _, 연도 = max(점수)
    if 금 < 3:
        return None, None
    return 연도, 주월


def _가까운금요일(d):
    for k in (0, 1, -1, 2, -2, 3, -3):
        x = d + k * _하루
        if x.weekday() == 4:
            return x
    return d


def 양식_주차갱신(ws, 설정, 문서월, 기준연도):
    """
    양식의 기간(E칸)·발송일(H칸)을 새 주차 설정으로 바꾸고,
    채널 세부 일정 칸(APP DM·카카오톡)의 'M/D字' 날짜도 발송일에 맞춰 옮깁니다.
      - 세부 일정은 '발송 주의 금요일'에서 며칠 떨어졌는지를 그대로 유지합니다.
        예) 지난 양식이 '목요일 저녁 카카오톡, 금요일 APP DM' 이었다면 새 발송일 기준으로 똑같이.
    돌려주는 값: (변경목록[(칸, 이전, 이후)], 경고목록)
    """
    변경, 경고 = [], []
    옛연도, 옛주월 = _양식연도추정(ws, 기준연도)
    for i, 주 in enumerate(설정[:len(PERIOD_CELLS)]):
        # 1) 기간
        칸 = PERIOD_CELLS[i]
        새값 = "{}월 {}주차\n{}~{}".format(문서월, i + 1, 날짜글(주["시작"]), 날짜글(주["끝"]))
        변경.append((칸, ws[칸].value, 새값))
        ws[칸].value = 새값

        # 2) 발송일 (+ 세부 일정 옮길 기준 계산)
        칸 = SEND_CELLS[i]
        옛발송 = _월일(ws[칸].value)
        새값 = "{}字".format(날짜글(주["발송일"]))
        변경.append((칸, ws[칸].value, 새값))
        ws[칸].value = 새값

        # 3) 채널 세부 일정 날짜 옮기기
        세부칸 = CHANNEL_CELLS[i] if i < len(CHANNEL_CELLS) else ()
        세부값 = [ws[c].value for c in 세부칸]
        if not any(re.search(r"\d{1,2}/\d{1,2}\s*字", str(v or "")) for v in 세부값):
            continue
        if 옛연도 is None:
            경고.append("{}주차 APP DM·카카오톡 세부 일정의 날짜는 지난 양식의 연도를 알 수 없어 바꾸지 못했습니다. "
                       "직접 확인해 주세요.".format(i + 1))
            continue
        기준점 = 옛발송 or _월일(" ".join(str(v or "") for v in 세부값))
        옛기준 = _날짜로(기준점, 옛연도, 옛주월) if 기준점 else None
        if not 옛기준:
            continue
        옛금 = _가까운금요일(옛기준)
        이동 = 주["발송일"] - 옛금

        def 바꾸기(m, 옛금=옛금, 이동=이동):
            후보 = [_날짜로((int(m.group(1)), int(m.group(2))), y, 0) for y in (옛금.year - 1, 옛금.year, 옛금.year + 1)]
            후보 = [d for d in 후보 if d]
            if not 후보:
                return m.group(0)
            옛날 = min(후보, key=lambda d: abs((d - 옛금).days))
            return 날짜글(옛날 + 이동) + m.group(3)

        for c in 세부칸:
            v = ws[c].value
            if v is None:
                continue
            새 = re.sub(r"(\d{1,2})/(\d{1,2})(\s*字)", 바꾸기, str(v))
            if 새 != v:
                변경.append((c, v, 새))
                ws[c].value = 새
    return 변경, 경고


# ==============================================================================
# PPT(.pptx) 읽기
# ==============================================================================

def PPT_도형목록(pptx_경로):
    """
    PPT의 모든 글상자(그룹 안까지)마다 글자와 위치(인치 단위)를 돌려줍니다.
    표(예: 날짜 격자, 예산 CAP 표)는 사은혜택 내용이 아니므로 제외합니다.
    돌려주는 값: [{"t": 글자, "l": 왼쪽, "top": 위, "w": 너비, "h": 높이}, ...]
    """
    from pptx import Presentation
    EMU = 914400.0

    def 안쪽텍스트(shape):
        if shape.shape_type == 6:  # GROUP
            return "\n".join(안쪽텍스트(s) for s in shape.shapes).strip()
        return shape.text_frame.text if shape.has_text_frame else ""

    prs = Presentation(pptx_경로)
    결과 = []
    for slide in prs.slides:
        for s in slide.shapes:
            if getattr(s, "has_table", False):
                continue
            t = 안쪽텍스트(s)
            if t and t.strip():
                결과.append({"t": t,
                             "l": (s.left or 0) / EMU, "top": (s.top or 0) / EMU,
                             "w": (s.width or 0) / EMU, "h": (s.height or 0) / EMU})
    return 결과


def PPT_도형텍스트(pptx_경로):
    """PPT의 모든 글상자 텍스트를 목록으로 돌려줍니다(그룹 안까지)."""
    return [d["t"] for d in PPT_도형목록(pptx_경로)]


def PPT_월간혜택(도형들):
    """
    PPT에서 '한 달 내내 유효한' 공통 혜택을 뽑습니다.
    돌려주는 값: [(제목, 문장덩어리), ...]  (제목으로 발급/정기 포함여부를 걸러낼 수 있음)
    """
    항목 = []      # (정렬순서, 제목, 덩어리)

    def 넣기(순서, 제목, 줄들):
        항목.append((순서, 제목, "\n".join(줄들)))

    for t in 도형들:
        L0 = sp(t.split("\n")[0])
        t1 = sp(t.replace("\n", " "))
        c = L0.replace(" ", "")   # 공백 제거본(판별용)

        if "발급①" in c and c.startswith("[신한"):
            m = re.match(r"\[([^\]]+)\]\s*(.+?)\s*\[([^\]]+)\]\s*\(([^)]+)\)", L0)
            if m:
                넣기(1, "신한Plus 발급①",
                    ["ㆍ[{}] {} ({})".format(카드사_정리(m.group(1)), sp(m.group(2)), sp(m.group(3))),
                     "※ {}".format(기간정리(m.group(4)))])

        elif "발급②" in c and c.startswith("[신한"):
            m = re.match(r"\[([^\]]+)\]\s*(.+?)\s*\(([^)]+)\)", L0)
            if m:
                본문 = sp(m.group(2)).replace(" / ", "/")
                줄들 = ["ㆍ[{}] {}".format(카드사_정리(m.group(1)), 본문)]
                상세 = re.search(r"(\(신규 ?발급\).*?증정\s*\))", t1)
                if 상세:
                    줄들.append("※ {}".format(sp(상세.group(1)).replace(" / ", "/")))
                줄들.append("※ {}".format(기간정리(m.group(3))))
                넣기(2, "신한Plus 발급②", 줄들)

        elif "정기]" in c and c.startswith("[신한"):
            m = re.match(r"\[([^\]]+)\]\s*(.+?)\s*\[([^\]]+)\]\s*\(([^)]+)\)", L0)
            if m:
                넣기(3, "신한Plus 정기",
                    ["ㆍ[{}] {} ({})".format(카드사_정리(m.group(1)), sp(m.group(2)), sp(m.group(3))),
                     "※ {}".format(기간정리(m.group(4)))])

        elif c.startswith("[PAYCO"):
            순번 = 4
            for mm in re.finditer(r"[①②③]\s*(.+?)\s*\[([^\]]+)\]\s*\(([^)]+)\)", t1):
                본문, 혜택, 기간 = sp(mm.group(1)), sp(mm.group(2)), mm.group(3)
                if "평일" in 혜택:
                    줄들 = ["ㆍ[PAYCO(포인트)] {} (7~10%)".format(본문)]
                    pr = re.search(r"평일\s*\d+%\s*,?\s*주말\s*\d+%", 혜택)
                    if pr:
                        줄들.append("※ {}".format(sp(pr.group(0))))
                    줄들.append("※ {}".format(기간정리(기간)))
                else:
                    줄들 = ["ㆍ[PAYCO(포인트)] {} ({})".format(본문, 혜택),
                           "※ {}".format(기간정리(기간))]
                넣기(순번, "PAYCO 포인트", 줄들)
                순번 += 0.1

        elif "가전단일" in c:
            # 기간 괄호는 '(11/1~30, 수/분/평/원/광)' 처럼 날짜일 수도, '(월간, 4개점+광)' 일 수도 있음
            m = re.match(r"\[([^\]]+)\]\s*(가전.+?)\s*\[([^\]]+)\].*?\(([^)]*(?:\d/\d|월간)[^)]*)\)", L0)
            if m:
                줄들 = ["ㆍ[{}] {} ({})".format(sp(m.group(1)), sp(m.group(2)), sp(m.group(3))),
                       기본율_노트(t1),
                       "※ {}".format(기간정리(m.group(4)))]
                넣기(7, "가전", [x for x in 줄들 if x])

        elif "가구단일" in c:
            m = re.match(r"\[([^\]]+)\]\s*(가구.+?)\s*\[([^\]]+)\].*?\(([^)]*(?:\d/\d|월간)[^)]*)\)", L0)
            if m:
                줄들 = ["ㆍ[{}] {} ({})".format(sp(m.group(1)), sp(m.group(2)), sp(m.group(3))),
                       기본율_노트(t1),
                       일부브랜드_노트(t1),
                       "※ {}".format(기간정리(m.group(4)))]
                넣기(8, "가구", [x for x in 줄들 if x])

    항목.sort(key=lambda x: x[0])
    return [(제목, c) for _, 제목, c in 항목]


날짜괄호 = r"\((\d{1,2}/\d{1,2}[^)]*)\)"


def 행사명_정리(raw):
    """'패션 초대회 1.5억' → '패션 초대회' 처럼 행사명에 섞인 예산을 떼어냅니다."""
    n = sp(raw)
    n = re.sub(r"\s*\d+(?:\.\d+)?\s*억.*$", "", n)
    return n.strip() or "행사"


def _행사도형인가(t):
    """☆행사명★ 상자, 또는 '② [카드사]' 처럼 번호로 시작하는 이어진 행사 상자인지."""
    L0 = sp(t.split("\n")[0])
    return ("☆" in t) or bool(re.match(r"[①②③④⑤]\s*\[", L0))


def _박스메모_나누기(t):
    """
    행사 상자 안의 '※ ...' 문구(예: '※ 분당 10%', '※ 1인 1회')를
    상자 안의 각 세부 행사(날짜 괄호 순서)에 나눠 붙입니다.
      - 날짜 괄호와 같은 줄, 괄호 바로 뒤의 ※ → 그 행사
      - 그 밖의 ※ → 바로 다음에 나오는 날짜 괄호의 행사 (없으면 마지막 행사)
    """
    parens = list(re.finditer(날짜괄호, t))
    메모 = [[] for _ in parens]
    if not parens:
        return 메모
    for nm in re.finditer(r"※\s*([^\n※]+)", t):
        글 = sp(nm.group(1))
        if not 글:
            continue
        p = nm.start()
        k = None
        for i, pm in enumerate(parens):
            if pm.end() <= p and "\n" not in t[pm.end():p]:
                k = i
        if k is None:
            뒤 = [i for i, pm in enumerate(parens) if pm.start() > p]
            k = 뒤[0] if 뒤 else len(parens) - 1
        메모[k].append(글)
    return 메모


def _겹치는너비(a, b):
    return min(a["l"] + a["w"], b["l"] + b["w"]) - max(a["l"], b["l"])


def _이름해당(행사명, 목록):
    """행사명이 목록의 이름 중 하나를 포함하는지 (띄어쓰기·대소문자 무시)."""
    n = 행사명.replace(" ", "").upper()
    return any(x.replace(" ", "").upper() in n for x in 목록 if x)


def PPT_날짜행사(도형목록, 주차구간, 기준월=None, 제외행사=()):
    """
    PPT에서 '특정 날짜 행사'를 뽑아, 각 행사가 속한 주차에 배치합니다.
    도형목록은 PPT_도형목록()의 결과(글자+위치)이며, 글자 목록만 넘겨도 동작합니다.
    돌려주는 값: (주차별, 로그, 미배치, 메모)
      - 주차별 : [[1주차행사들], [2주차...], ...]
      - 미배치 : 날짜가 어느 주차에도 맞지 않아 넣지 못한 행사 (반드시 사용자에게 알림)
      - 메모   : 행사 상자 밖에 따로 떠 있는 안내 문구 [(문구, 근처 행사명)] (검토용)
    제외행사: 포함하지 않을 행사명 목록 (예: ["A*CLASS"])
    """
    도형목록 = [d if isinstance(d, dict) else {"t": d} for d in 도형목록]
    주차별 = [[] for _ in 주차구간]
    로그 = []
    미배치 = []
    행사도형 = []   # (도형, 행사명) - 떠 있는 메모의 '근처 행사'를 찾을 때 사용

    for 도형 in 도형목록:
        t = 도형["t"]
        if not _행사도형인가(t):
            continue

        t1 = sp(t.replace("\n", " "))
        t1 = re.sub(r"★\s*[^ ]*?억", "", t1)                       # ★0.6억 등 예산 제거
        t1 = re.sub(r"★\s*신한[^,]*?/\s*네이버[^ ]*억", "", t1)    # A*CLASS식 예산 제거

        nm = re.search(r"☆\s*(.+?)\s*★", t)
        행사명 = 행사명_정리(nm.group(1)) if nm else ("멤버스 페스티벌" if "멤페" in t else "행사")
        if _이름해당(행사명, 제외행사):           # 사용자가 '포함 안 함'으로 고른 행사 (예: A*CLASS)
            continue
        행사도형.append((도형, 행사명))

        parens = list(re.finditer(날짜괄호, t1))
        박스메모 = _박스메모_나누기(t)
        if len(박스메모) != len(parens):          # 혹시 개수가 어긋나면 메모는 붙이지 않음
            박스메모 = [[] for _ in parens]
        cur = 0
        for k, pm in enumerate(parens):
            seg = t1[cur:pm.start()]
            cur = pm.end()
            날짜점포 = 점포정리(sp(pm.group(1)))   # '4개점' → '수/분/평/원'

            대상들 = re.findall(
                r"([가-힣A-Za-z*]+(?:\s[가-힣A-Za-z*]+)*\s*(?:합산|단일)\s*[\d/,~]+\s*만?)", seg)
            if not 대상들:
                continue
            본문 = sp(대상들[-1])

            혜택들 = re.findall(r"\[([^\]]*\d+\s*%[^\]]*)\]", seg)
            카드들 = [b for b in re.findall(r"\[([^\]]+)\]", seg)
                     if any(k in b for k in CARD_KW)]
            카드사 = sp(카드들[-1]) if 카드들 else ""

            혜택률 = sp(혜택들[-1]) if 혜택들 else ""
            if not 혜택률 and 카드사 and "%" in 카드사:
                혜택률 = 카드사
            # 혜택률 문자열에 카드/조건 글자가 섞이면 숫자%만 혜택률로, 나머지는 카드사로
            if 혜택률 and any(k in 혜택률 for k in CARD_KW):
                rm = re.search(r"\d+\s*%", 혜택률)
                카드사 = sp(re.sub(r"\d+\s*%", "", 혜택률)).rstrip("시 ").strip()
                혜택률 = sp(rm.group(0)) if rm else ""

            # 상자 안 ※ 문구: '분당 10%' 처럼 %가 든 짧은 문구는 혜택률 괄호에 함께 표기,
            # '1인 1회' 같은 나머지는 ※ 줄로 따로 표기
            메모들 = 박스메모[k]
            비율메모 = [m for m in 메모들 if re.search(r"\d+\s*%", m) and len(m) <= 25]
            기타메모 = [m for m in 메모들 if m not in 비율메모]
            표시율 = ", ".join([x for x in [혜택률] + 비율메모 if x])

            머리 = "ㆍ[{}] ".format(행사명)
            if 카드사:
                머리 += "[{}] ".format(카드사)
            머리 += 본문 + ((" ({})".format(표시율)) if 표시율 else "")

            줄들 = [머리]
            노트 = re.search(r"신한P\s*\d+%\s*,\s*네이버페이\s*\d+%", seg)
            if 노트:
                줄들.append("※ {}".format(sp(노트.group(0))))
            for m in 기타메모:
                줄들.append("※ {}".format(m))
            줄들.append("※ {}".format(날짜점포))

            rng = 날짜구간_파싱(날짜점포, 기준월)
            덩어리 = "\n".join(줄들)
            로그.append((행사명, 날짜점포))
            if _이름해당(행사명, 전주차_행사):        # 설정에서 '모든 주차'로 지정한 행사
                넣을주차 = list(range(len(주차구간)))
            else:
                넣을주차 = 주차찾기(rng, 주차구간)
            if not 넣을주차:
                미배치.append((행사명, 날짜점포, 덩어리))
            for w in 넣을주차:
                주차별[w].append((rng[0] if rng else 0, 덩어리))

    # 각 주차 안에서 날짜 순으로 정렬
    for w in range(len(주차별)):
        주차별[w].sort(key=lambda x: x[0])
        주차별[w] = [c for _, c in 주차별[w]]

    # 행사 상자 밖에 따로 떠 있는 안내 문구 (예: '공개모집 참여 패션 브랜드 限')
    # → 표의 제목/라벨일 수도 있어 칸에 자동으로 넣지 않고, 검토용 파일에 '참고 메모'로 정리
    메모 = []
    for 도형 in 도형목록:
        t = 도형["t"]
        글 = sp(t.replace("\n", " "))
        if (_행사도형인가(t) or "(월간" in t or re.search(r"\[[^\]]*%[^\]]*\]", t)
                or "판촉 캘린더" in 글 or len(글) <= 3 or 글 in ("사은 리워드",)):
            continue
        근처 = ""
        if "l" in 도형:
            후보 = [(ev["top"] - 도형["top"], 이름) for ev, 이름 in 행사도형
                    if "l" in ev and -0.05 <= ev["top"] - 도형["top"] <= 1.2
                    and _겹치는너비(ev, 도형) > 0.1]
            이름들 = []
            for _, 이름 in sorted(후보):
                if 이름 not in 이름들:
                    이름들.append(이름)
            근처 = ", ".join(이름들)
        메모.append((글, 근처))
    return 주차별, 로그, 미배치, 메모


# ==============================================================================
# PDF(.pdf) 읽기 (PPT가 없을 때의 대비책 - 월간 공통 혜택만 추출)
# ==============================================================================

def PDF_글자(pdf_경로):
    import pdfplumber
    글자 = []
    with pdfplumber.open(pdf_경로) as pdf:
        for page in pdf.pages:
            글자.append(page.extract_text() or "")
    return "\n".join(글자)


def PDF_월간혜택(글자):
    """
    PDF에서 월간 공통 혜택만 추출합니다(줄 겹침 때문에 날짜 행사는 검토용으로만).
    돌려주는 값: [(제목, 문장덩어리), ...]
    """
    한줄 = sp(글자.replace("\n", " "))
    항목 = []

    def 넣기(제목, 줄들):
        항목.append((제목, "\n".join(줄들)))

    m = re.search(r"\[신한Plus 발급①\][^\[]*?(전관\s*합산\s*[\d/]+만)\s*\[([^\]]+)\]\s*\(([^)]*)\)", 한줄)
    if m:
        넣기("신한Plus 발급①", ["ㆍ[신한Plus 발급①] {} ({})".format(sp(m.group(1)), sp(m.group(2))),
                              "※ {}".format(sp(m.group(3)))])
    m = re.search(r"\[신한Plus 발급②\]\s*(전관합산[^\[]*?캐시백)", 한줄)
    if m:
        본문 = sp(m.group(1)).replace("첫결제조건충족시", "첫결제 조건 충족 시 ").replace("/ ", "/")
        상세 = re.search(r"(\(신규발급\).*?\(익월말[^)]*\))", 한줄)
        줄들 = ["ㆍ[신한Plus 발급②] {}".format(sp(본문))]
        if 상세:
            줄들.append("※ {}".format(sp(상세.group(1)).replace("/ ", "/")))
        줄들.append("※ 월간, 수/분/평/원")
        넣기("신한Plus 발급②", 줄들)
    m = re.search(r"\[신한Plus 정기\]\s*(APP쿠폰전관단일[\d/]+만)\s*\[([^\]]+)\]\s*\(([^)]*)\)", 한줄)
    if m:
        넣기("신한Plus 정기", ["ㆍ[신한Plus 정기] {} ({})".format(sp(m.group(1)), sp(m.group(2))),
                            "※ {}".format(sp(m.group(3)))])
    m = re.search(r"①\s*(전관합산[\d/]+만)\s*\[([^\]]+)\]\s*\(([^)]*)\)", 한줄)
    if m:
        줄들 = ["ㆍ[PAYCO(포인트)] {} (7~10%)".format(sp(m.group(1)))]
        pr = re.search(r"평일\s*\d+%\s*,?\s*주말\s*\d+%", m.group(2))
        if pr:
            줄들.append("※ {}".format(sp(pr.group(0))))
        줄들.append("※ {}".format(sp(m.group(3))))
        넣기("PAYCO 포인트 ①", 줄들)
    m = re.search(r"②\s*(해외명품/골드바단일[\d~,]+만)\s*\[([^\]]+)\]\s*\(([^)]*)\)", 한줄)
    if m:
        넣기("PAYCO 포인트 ②", ["ㆍ[PAYCO(포인트)] {} ({})".format(sp(m.group(1)), sp(m.group(2))),
                             "※ {}".format(sp(m.group(3)))])
    m = re.search(r"③\s*(무신사/나이키단일[\d/]+만)\s*\[([^\]]+)\]", 한줄)
    if m:
        넣기("PAYCO 포인트 ③", ["ㆍ[PAYCO(포인트)] {} ({})".format(sp(m.group(1)), sp(m.group(2))),
                             "※ 월간, 수/분/평/원"])
    # 가전/가구: 카드사 괄호는 [네이버페이/NH] 또는 [네이버페이] 등, 기간 괄호는 날짜 또는 '월간'
    for 제목 in ("가전", "가구"):
        m = re.search(r"\[([^\]\[]+)\]\s*(" + 제목 + r"\s*단일\s*[\d/,]+만)\s*\[([^\]]+)\]"
                      r".*?\(([^)]*(?:\d{1,2}/\d{1,2}~|월간)[^)]*)\)", 한줄)
        if m:
            뒤 = 한줄[m.start():]          # 이 항목부터 뒤쪽에서만 '기본 N%' 등을 찾음 (가전/가구 섞임 방지)
            줄들 = ["ㆍ[{}] {} ({})".format(sp(m.group(1)), sp(m.group(2)), sp(m.group(3))),
                   기본율_노트(뒤)]
            if 제목 == "가구":
                줄들.append(일부브랜드_노트(뒤))
            줄들.append("※ {}".format(기간정리(m.group(4))))
            넣기(제목, [x for x in 줄들 if x])
    return 항목


def PDF_날짜행사후보(글자):
    """PDF에서 날짜 구간이 있는 줄을 그대로 뽑습니다(검토용)."""
    후보 = []
    pat = re.compile(r"\d{1,2}/\d{1,2}\s*~\s*\d{1,2}(?:/\d{1,2})?")
    for line in 글자.split("\n"):
        line = line.strip()
        if line and pat.findall(line):
            후보.append((line, pat.findall(line)))
    return 후보


# ==============================================================================
# 연/월 찾기, 엑셀 쓰기, 파일 찾기
# ==============================================================================

def 연월_찾기(글자):
    m = re.search(r"(\d{2})\s*년\s*(\d{1,2})\s*월", 글자)
    return (int(m.group(1)), int(m.group(2))) if m else (None, None)


def 엑셀에_쓰기(양식_경로, 결과_경로, 셀내용, 추가작업=None):
    """노란색 칸을 채워 새 파일로 저장합니다. 추가작업(ws)이 있으면 저장 전에 실행합니다."""
    import openpyxl
    from openpyxl.styles import Alignment
    wb = openpyxl.load_workbook(양식_경로)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
    if 추가작업:
        추가작업(ws)
    for 셀, 내용 in 셀내용.items():
        칸 = ws[셀]
        칸.value = 내용
        기존 = 칸.alignment
        칸.alignment = Alignment(wrap_text=True,
                                 vertical=(기존.vertical or "top"),
                                 horizontal=(기존.horizontal or "left"))
    wb.save(결과_경로)


def 파일_자동찾기(폴더):
    def 최신(패턴):
        L = [f for f in glob.glob(os.path.join(폴더, 패턴))
             if not os.path.basename(f).startswith("~$")]
        return sorted(L, key=os.path.getmtime, reverse=True)
    pptx = 최신("*.pptx")
    pdf = 최신("*.pdf")
    xlsx = [f for f in 최신("*.xlsx") if "결과" not in os.path.basename(f)]
    return (xlsx[0] if xlsx else None,
            pptx[0] if pptx else None,
            pdf[0] if pdf else None)


# ==============================================================================
# 메인
# ==============================================================================

def 입력종류_판단(경로):
    """파일 확장자로 'ppt' / 'pdf' / None 을 돌려줍니다."""
    low = (경로 or "").lower()
    if low.endswith(".pptx"):
        return "ppt"
    if low.endswith(".pdf"):
        return "pdf"
    return None


def 라이브러리_확인(입력종류):
    """필요한 부품이 설치돼 있는지 확인하고, 없는 것의 이름 목록을 돌려줍니다."""
    필요 = ["openpyxl"] + (["pptx"] if 입력종류 == "ppt" else ["pdfplumber"])
    없음 = []
    for lib in 필요:
        try:
            __import__(lib)
        except Exception:
            없음.append("python-pptx" if lib == "pptx" else lib)
    return 없음


def 문서월_읽기(입력_경로, 입력종류):
    """입력 파일(PPT/PDF) 제목의 '26년 11월'에서 (연, 월)을 읽습니다."""
    if 입력종류 == "ppt":
        글자 = "\n".join(PPT_도형텍스트(입력_경로))
    else:
        글자 = PDF_글자(입력_경로)
    return 연월_찾기(글자)


def 사전점검(양식_경로, 입력_경로, 입력종류):
    """
    처리 전에 '양식의 주차 기간이 입력 파일의 달과 맞는지' 확인합니다.
    (지난달 양식에 이번 달 PPT를 넣으면 행사가 주차에 들어가지 못하고 빠지기 때문)
    돌려주는 값: 경고 문장 (문제 없으면 "")
    """
    import openpyxl
    try:
        _, 월 = 문서월_읽기(입력_경로, 입력종류)
        wb = openpyxl.load_workbook(양식_경로, data_only=True)
        ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
        return 양식월_확인(주차범위_읽기(ws, 월), 월)
    except Exception:
        return ""


def 혜택_처리(양식_경로, 입력_경로, 입력종류, 발급포함, 정기포함, 기준폴더=None, 로그=print,
          에이클래스포함=True, 주차설정=None):
    """
    핵심 처리: 입력 파일에서 혜택을 뽑아 엑셀 노란색 칸을 채우고,
    결과 엑셀 + 검토용 txt 를 만들어 저장합니다.
    주차설정: [{"시작","끝","발송일"(date)}, ...] 을 주면 양식의 기간·발송일도 그 날짜로 바꾸고,
              행사도 그 기간에 맞춰 배치합니다. None 이면 양식에 적힌 기간을 그대로 씁니다.
    돌려주는 값(dict): 결과경로, 검토경로, 연, 월, 월간제목들, 주차행사건수
    (CLI와 GUI가 함께 사용합니다. 로그()로 진행 상황을 알려줍니다.)
    """
    import openpyxl
    if not 기준폴더:
        기준폴더 = os.path.dirname(os.path.abspath(입력_경로))

    로그("[사용할 파일]")
    로그("  · 엑셀 양식 : " + os.path.basename(양식_경로))
    로그("  · 입력 파일 : {} ({})".format(os.path.basename(입력_경로), 입력종류.upper()))

    wb0 = openpyxl.load_workbook(양식_경로, data_only=True)
    ws0 = wb0[SHEET_NAME] if SHEET_NAME in wb0.sheetnames else wb0.active

    # 입력 파일에서 혜택 추출
    미배치, 메모 = [], []
    if 입력종류 == "ppt":
        도형목록 = PPT_도형목록(입력_경로)
        도형들 = [d["t"] for d in 도형목록]
        전체글자 = "\n".join(도형들)
        연, 월 = 연월_찾기(전체글자)
        주차구간 = 주차설정_구간(주차설정, 월) if 주차설정 else 주차범위_읽기(ws0, 월)
        월간항목 = PPT_월간혜택(도형들)
        제외 = [] if 에이클래스포함 else [에이클래스_행사명]
        주차행사, 행사로그, 미배치, 메모 = PPT_날짜행사(도형목록, 주차구간, 월, 제외)
        날짜후보 = None
    else:
        전체글자 = PDF_글자(입력_경로)
        연, 월 = 연월_찾기(전체글자)
        주차구간 = 주차설정_구간(주차설정, 월) if 주차설정 else 주차범위_읽기(ws0, 월)
        월간항목 = PDF_월간혜택(전체글자)
        주차행사 = [[] for _ in YELLOW_CELLS]
        행사로그 = []
        날짜후보 = PDF_날짜행사후보(전체글자)

    # 경고 모으기 (놓치면 안 되는 것들)
    경고 = []
    월경고 = "" if 주차설정 else 양식월_확인(주차구간, 월)
    if 월경고:
        경고.append(월경고)
    if 미배치:
        경고.append("주차에 넣지 못한 행사 {}건: ".format(len(미배치)) +
                    ", ".join("{}({})".format(n, d) for n, d, _ in 미배치) +
                    " → 양식의 주차 기간(E칸)을 확인해 주세요. (검토용 파일에 내용 정리)")

    # 발급/정기 포함 여부 반영
    def _포함(제목):
        if not 발급포함 and "발급" in 제목:
            return False
        if not 정기포함 and "정기" in 제목:
            return False
        return True
    월간항목 = [(t, c) for (t, c) in 월간항목 if _포함(t)]

    # '월간' 으로 적힌 기간은 그 달의 1일~말일로 표기 (예: 1월 → 1/1~1/31)
    if 월:
        월간항목 = [(t, 월간_날짜로(c, 문서연도(연), 월)) for (t, c) in 월간항목]

    월표시 = "{}월".format(월) if 월 else "이번달"
    연표시 = "20{}년".format(연) if 연 else ""
    로그("\n[문서 인식] {} {}".format(연표시, 월표시))
    if 주차설정:
        로그("[기간·발송일 업데이트] " + " / ".join(
            "{}주차 {}~{} (발송 {})".format(i + 1, 날짜글(s["시작"]), 날짜글(s["끝"]), 날짜요일글(s["발송일"]))
            for i, s in enumerate(주차설정)))
    else:
        로그("[양식 주차 기간] " + " / ".join(
            "{}주차 {}".format(i + 1, (str(ws0[c].value or "").strip().splitlines() or [""])[-1])
            for i, c in enumerate(PERIOD_CELLS)))
    로그("[월간 공통 혜택] 총 {}건".format(len(월간항목)))
    for 제목, _ in 월간항목:
        로그("   - " + 제목)
    if not 발급포함:
        로그("   (신한Plus 발급 혜택은 제외)")
    if not 정기포함:
        로그("   (신한Plus 정기 혜택은 제외)")
    if 입력종류 == "ppt" and not 에이클래스포함:
        로그("   ({} 행사는 제외)".format(에이클래스_행사명))
    if 입력종류 == "ppt":
        로그("[특정 날짜 행사] 총 {}건".format(len(행사로그)))
        for i, lst in enumerate(주차행사):
            이름들 = [re.match(r"ㆍ\[([^\]]+)\]", c).group(1) for c in lst if re.match(r"ㆍ\[([^\]]+)\]", c)]
            로그("   · {}주차: {}".format(i + 1, ", ".join(이름들) if 이름들 else "없음"))
        if 메모:
            로그("[참고 메모] 행사 상자 밖 안내 문구 {}건 → 검토용 파일에 정리".format(len(메모)))
    # 주차 칸 내용 만들기
    셀내용 = {}
    for i, cell in enumerate(YELLOW_CELLS):
        조각 = [c for _, c in 월간항목]
        if i < len(주차행사) and 주차행사[i]:
            조각.append("─ [이 주 특별 행사] ─")
            조각.extend(주차행사[i])
        셀내용[cell] = "\n\n".join(조각)

    # 엑셀 저장 (새 파일)
    양식이름 = os.path.splitext(os.path.basename(양식_경로))[0]
    꼬리 = "{}{}".format(연표시, 월표시).replace(" ", "") if 연 else 월표시
    결과_경로 = os.path.join(기준폴더, "{}_{}_결과.xlsx".format(양식이름, 꼬리))
    주차변경 = []

    def 기간발송일_바꾸기(ws):
        변경, 주차경고 = 양식_주차갱신(ws, 주차설정, 월 or 주차설정[0]["끝"].month, 문서연도(연))
        주차변경.extend(변경)
        경고.extend(주차경고)

    엑셀에_쓰기(양식_경로, 결과_경로, 셀내용, 기간발송일_바꾸기 if 주차설정 else None)
    for w in 경고:
        로그("\n⚠ 주의: " + w)
    로그("\n[완료] 새 엑셀 파일: " + os.path.basename(결과_경로))

    # 검토용 텍스트 파일
    검토_경로 = os.path.join(기준폴더, "{}_{}_검토용.txt".format(양식이름, 꼬리))
    주차기간표시 = []
    for i, cell in enumerate(PERIOD_CELLS):
        if 주차설정 and i < len(주차설정):
            주차기간표시.append("{}~{}, 발송 {}".format(날짜글(주차설정[i]["시작"]), 날짜글(주차설정[i]["끝"]),
                                                     날짜요일글(주차설정[i]["발송일"])))
            continue
        try:
            주차기간표시.append(sp(str(ws0[cell].value or "")))
        except Exception:
            주차기간표시.append("")
    with open(검토_경로, "w", encoding="utf-8") as f:
        f.write("=" * 70 + "\n")
        f.write(" {} {} 카드 사은혜택 - 검토용 정리  (프로그램 버전 {})\n".format(연표시, 월표시, 프로그램_버전))
        f.write("=" * 70 + "\n\n")
        if 경고:
            f.write("⚠ 꼭 확인하세요\n")
            for w in 경고:
                f.write("  - " + w + "\n")
            f.write("\n")
        f.write("아래 내용이 엑셀 결과 파일의 각 주차 노란색 칸에 들어갔습니다.\n")
        f.write("원본과 비교해 확인해 주세요.\n\n")
        for i, cell in enumerate(YELLOW_CELLS):
            기간 = ("  ({})".format(주차기간표시[i]) if i < len(주차기간표시) and 주차기간표시[i] else "")
            f.write("\n" + "─" * 70 + "\n")
            f.write("■ {}주차{}  [엑셀 {}]\n".format(i + 1, 기간, cell))
            f.write("─" * 70 + "\n")
            f.write((셀내용[cell] if 셀내용[cell] else "(내용 없음)") + "\n")
        if 입력종류 == "pdf" and 날짜후보:
            f.write("\n\n" + "=" * 70 + "\n")
            f.write("[참고] PDF에서 발견한 '날짜가 있는 줄'(특정 날짜 행사 후보)\n")
            f.write("       PPT 파일로 넣으면 이 행사들도 자동으로 주차에 배치됩니다.\n")
            f.write("=" * 70 + "\n")
            for 줄, 날짜들 in 날짜후보:
                f.write("· (날짜: {})\n   {}\n\n".format(", ".join(날짜들), 줄))
        if 주차변경:
            f.write("\n\n" + "=" * 70 + "\n")
            f.write("[기간·발송일 변경] 양식에서 바뀐 칸 (이전 → 이후)\n")
            f.write("=" * 70 + "\n")
            for 칸, 이전, 이후 in 주차변경:
                f.write("· {}: {}  →  {}\n".format(칸, sp(str(이전 or "")).replace("\n", " / "),
                                                  sp(str(이후)).replace("\n", " / ")))
        if 미배치:
            f.write("\n\n" + "=" * 70 + "\n")
            f.write("[주의] 날짜가 양식의 어느 주차에도 맞지 않아 엑셀에 넣지 못한 행사\n")
            f.write("       양식의 주차 기간(E칸)이 이번 달과 맞는지 확인한 뒤 다시 실행하세요.\n")
            f.write("=" * 70 + "\n")
            for _, _, 덩어리 in 미배치:
                f.write(덩어리 + "\n\n")
        if 메모:
            f.write("\n\n" + "=" * 70 + "\n")
            f.write("[참고 메모] PPT에서 행사 상자 밖에 따로 적혀 있던 안내 문구\n")
            f.write("       (표 제목/라벨일 수도 있어 칸에 자동으로 넣지 않았습니다. 필요하면 직접 추가)\n")
            f.write("=" * 70 + "\n")
            for 글, 근처 in 메모:
                f.write("· {}{}\n".format(글, "   (근처 행사: {})".format(근처) if 근처 else ""))
    로그("[완료] 검토용 파일: " + os.path.basename(검토_경로))

    return {
        "결과경로": 결과_경로,
        "검토경로": 검토_경로,
        "연": 연, "월": 월,
        "월간제목들": [t for t, _ in 월간항목],
        "주차행사건수": [len(x) for x in 주차행사],
        "주차변경": 주차변경,
        "경고": 경고,
        "미배치": [(n, d) for n, d, _ in 미배치],
        "메모": 메모,
    }


def main():
    print("=" * 60)
    print(" AK PLAZA 카드 사은혜택 자동 입력 프로그램  (버전 {})".format(프로그램_버전))
    print("=" * 60)

    기준폴더 = os.path.dirname(os.path.abspath(__file__))

    # 1) 파일 정하기 (직접 지정 > 자동 찾기)
    양식_경로 = 입력_경로 = None
    입력종류 = None
    for a in sys.argv[1:]:
        low = a.lower()
        if low.endswith(".xlsx"):
            양식_경로 = a
        elif low.endswith(".pptx"):
            입력_경로, 입력종류 = a, "ppt"
        elif low.endswith(".pdf"):
            입력_경로, 입력종류 = a, "pdf"

    자동_xlsx, 자동_pptx, 자동_pdf = 파일_자동찾기(기준폴더)
    if not 양식_경로:
        양식_경로 = 자동_xlsx
    if not 입력_경로:
        if 자동_pptx:
            입력_경로, 입력종류 = 자동_pptx, "ppt"   # PPT 우선
        elif 자동_pdf:
            입력_경로, 입력종류 = 자동_pdf, "pdf"

    if not 양식_경로 or not os.path.exists(양식_경로):
        print("\n[오류] 엑셀 양식 파일(.xlsx)을 찾지 못했습니다.")
        print("       이 프로그램과 같은 폴더에 엑셀 양식 파일을 넣어 주세요.")
        sys.exit(1)
    if not 입력_경로 or not os.path.exists(입력_경로):
        print("\n[오류] PPT(.pptx) 또는 PDF(.pdf) 파일을 찾지 못했습니다.")
        print("       이 프로그램과 같은 폴더에 이번 달 PPT(권장) 또는 PDF를 넣어 주세요.")
        sys.exit(1)

    # 2) 라이브러리 확인
    없음 = 라이브러리_확인(입력종류)
    if 없음:
        print("\n[오류] 다음 부품이 설치되어 있지 않습니다:", ", ".join(없음))
        print("       먼저 '최초설치.bat' 을 한 번 실행해 주세요.")
        sys.exit(1)

    # 2-2) 포함 여부 선택 (명령행 옵션 우선, 없으면 물어봅니다)
    args_low = [a.lower() for a in sys.argv[1:]]
    발급포함 = False if ("--no-발급" in args_low or "--no-issue" in args_low) else \
             (True if ("--발급" in args_low or "--issue" in args_low) else None)
    정기포함 = False if ("--no-정기" in args_low or "--no-regular" in args_low) else \
             (True if ("--정기" in args_low or "--regular" in args_low) else None)
    print("\n[선택] 아래 항목을 엑셀에 포함할까요?  (그냥 Enter=포함, n 입력=제외)")
    if 발급포함 is None:
        발급포함 = 예_아니오("  · 신한Plus 발급①/발급② 혜택 포함?", True)
    if 정기포함 is None:
        정기포함 = 예_아니오("  · 신한Plus 정기 혜택 포함?", True)
    에이클래스포함 = True
    if "--no-aclass" in args_low:
        에이클래스포함 = False
    elif 입력종류 == "ppt" and "--aclass" not in args_low:
        에이클래스포함 = 예_아니오("  · {} 행사 포함?".format(에이클래스_행사명), True)

    # 2-3) 양식의 기간·발송일 자동 업데이트 (금요일~다음 주 목요일, 발송일은 금요일)
    주차설정 = None
    if "--no-period" not in args_low:
        연, 월 = 문서월_읽기(입력_경로, 입력종류)
        if 월:
            주차설정 = 기본_주차설정(문서연도(연), 월)
            print("\n[기간·발송일] 양식의 기간·발송일을 아래 날짜로 바꿉니다. (금~목 한 주, 발송일은 금요일)")
            for i, 주 in enumerate(주차설정):
                print("   {}주차  {} ~ {}   발송일 {}".format(
                    i + 1, 날짜요일글(주["시작"]), 날짜요일글(주["끝"]), 날짜요일글(주["발송일"])))
            print("   (날짜를 직접 고르려면 '프로그램 실행.bat' 창에서 달력으로 바꿀 수 있습니다)")
            if not 예_아니오("  이대로 바꿀까요?", True):
                주차설정 = None

    # 2-4) 기간을 안 바꾸면, 양식과 입력 파일의 달이 맞는지 점검 (지난달 양식이면 행사가 빠질 수 있음)
    월경고 = "" if 주차설정 else 사전점검(양식_경로, 입력_경로, 입력종류)
    if 월경고:
        print("\n⚠ 주의: " + 월경고)
        if not 예_아니오("  그래도 계속할까요?", False):
            print("\n중단했습니다. 이번 달 양식으로 바꾼 뒤 다시 실행해 주세요.")
            sys.exit(1)

    # 3) 처리 실행
    결과 = 혜택_처리(양식_경로, 입력_경로, 입력종류, 발급포함, 정기포함, 기준폴더, 로그=print,
                  에이클래스포함=에이클래스포함, 주차설정=주차설정)

    print("\n" + "=" * 60)
    if 결과.get("경고"):
        print(" 끝났습니다. 단, 위의 ⚠ 주의 내용을 꼭 확인해 주세요!")
    else:
        print(" 끝났습니다! 결과 엑셀 파일을 열어 확인해 주세요.")
    print("=" * 60)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print("\n" + "!" * 60)
        print("[예상치 못한 오류가 발생했습니다]")
        print("  ", repr(e))
        print("  아래 내용을 캡처해 담당자에게 보여 주시면 도움이 됩니다.")
        print("!" * 60)
        import traceback
        traceback.print_exc()
        sys.exit(1)
