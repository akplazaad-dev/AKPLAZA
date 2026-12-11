# -*- coding: utf-8 -*-
"""
================================================================================
 AK PLAZA 카드 사은혜택 자동 입력 - 마우스로 쓰는 창(GUI) 버전
================================================================================
 - 윈도우 계산기처럼 창을 띄워 마우스로 클릭해서 사용합니다. (오프라인 동작)
 - PPT/PDF 파일과 엑셀 양식은 창 안으로 '드래그앤드롭'하거나
   '파일 찾아보기' 버튼으로 선택할 수 있습니다.
 - 실제 처리는 update_calendar.py 의 함수를 그대로 사용합니다.

 실행: '프로그램 실행.bat' 을 더블클릭하세요.
================================================================================
"""

import os
import sys
import datetime
import queue
import threading
import traceback

# 콘솔이 없어도(창 모드) 안전하도록 표준출력 인코딩 설정
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# 같은 폴더의 update_calendar.py 를 불러옵니다.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import update_calendar as core   # noqa: E402

import tkinter as tk              # noqa: E402
from tkinter import ttk, filedialog, messagebox  # noqa: E402

# 드래그앤드롭(선택). 없으면 '파일 찾아보기' 버튼만 사용합니다.
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    DND_사용가능 = True
except Exception:
    DND_사용가능 = False


# ------------------------------------------------------------------------------
# 색/글꼴
# ------------------------------------------------------------------------------
배경 = "#f4f6f8"
강조 = "#0b5cab"
연회색 = "#e9eef4"
글꼴 = ("맑은 고딕", 10)
글꼴_굵게 = ("맑은 고딕", 11, "bold")
글꼴_제목 = ("맑은 고딕", 15, "bold")


def 경로정리(raw):
    """드롭/선택된 문자열에서 실제 파일 경로 하나를 뽑아냅니다.
    (드래그앤드롭은 '{C:\\경로 있는 파일.pptx}' 처럼 중괄호로 올 수 있습니다.
     공백이 들어간 폴더 경로도 잘리지 않도록 처리합니다.)"""
    if not raw:
        return ""
    raw = raw.strip()
    if raw.startswith("{") and "}" in raw:          # 중괄호로 감싸진 경우
        return raw[1:raw.index("}")].strip()
    raw = raw.strip('"')
    if os.path.exists(raw):                          # 공백 포함이라도 실제 파일이면 그대로
        return raw
    return (raw.split()[0] if raw else raw).strip().strip('"')   # 여러 파일 중 첫 번째


class 달력창(tk.Toplevel):
    """
    달력에서 날짜를 고르는 작은 창.
      - 모드 "기간": 시작일을 누르면 끝나는 날이 자동으로 6일 뒤(금→목)로 잡히고,
                    날짜를 한 번 더 누르면 끝나는 날을 바꿀 수 있습니다.
      - 모드 "하루": 날짜 하나를 고릅니다. (발송일)
    [확인]을 누르면 확인콜백(시작, 끝) 을 부릅니다. (하루 모드는 끝=None)
    """
    def __init__(self, 부모, 제목, 모드, 시작, 끝=None, 확인콜백=None):
        super().__init__(부모)
        self.title(제목)
        self.configure(bg="white", padx=12, pady=10)
        self.resizable(False, False)
        self.모드, self.콜백 = 모드, 확인콜백
        self.시작, self.끝 = 시작, (끝 if 모드 == "기간" else None)
        self.다음클릭은끝 = False
        self.보는달 = 시작.replace(day=1)

        위 = tk.Frame(self, bg="white")
        위.pack(fill="x")
        tk.Button(위, text="◀", width=3, relief="flat", bg=연회색,
                  command=lambda: self._달이동(-1)).pack(side="left")
        self.달제목 = tk.Label(위, font=글꼴_굵게, bg="white")
        self.달제목.pack(side="left", expand=True)
        tk.Button(위, text="▶", width=3, relief="flat", bg=연회색,
                  command=lambda: self._달이동(1)).pack(side="right")

        self.칸 = tk.Frame(self, bg="white")
        self.칸.pack(pady=(8, 4))
        for i, (요일, 색) in enumerate(zip("일월화수목금토",
                                       ["#d33", "#333", "#333", "#333", "#333", 강조, "#2a6fd6"])):
            tk.Label(self.칸, text=요일, width=4, bg="white", fg=색,
                     font=("맑은 고딕", 9, "bold")).grid(row=0, column=i)
        self.날버튼 = []
        for r in range(6):
            for c in range(7):
                b = tk.Button(self.칸, width=3, relief="flat", font=("맑은 고딕", 9))
                b.grid(row=r + 1, column=c, padx=1, pady=1)
                self.날버튼.append(b)

        안내 = ("시작일을 누르세요. 끝나는 날은 자동으로 6일 뒤(목요일)로 잡히고,\n"
              "날짜를 한 번 더 누르면 끝나는 날을 바꿀 수 있습니다.") if 모드 == "기간" else "발송일을 누르세요."
        tk.Label(self, text=안내, bg="white", fg="#666", font=("맑은 고딕", 9),
                 justify="left").pack(anchor="w")
        self.선택표시 = tk.Label(self, bg="white", fg=강조, font=글꼴_굵게)
        self.선택표시.pack(anchor="w", pady=(4, 6))
        아래 = tk.Frame(self, bg="white")
        아래.pack(fill="x")
        tk.Button(아래, text="취소", width=8, bg=연회색, command=self.destroy).pack(side="right")
        tk.Button(아래, text="확인", width=8, bg=강조, fg="white",
                  command=self._확인).pack(side="right", padx=(0, 6))

        self._그리기()
        self.transient(부모)
        try:
            self.geometry("+{}+{}".format(부모.winfo_rootx() + 80, 부모.winfo_rooty() + 120))
            self.wait_visibility()
            self.grab_set()
        except Exception:
            pass

    def _달이동(self, n):
        y, m = self.보는달.year, self.보는달.month + n
        if m == 0:
            y, m = y - 1, 12
        elif m == 13:
            y, m = y + 1, 1
        self.보는달 = datetime.date(y, m, 1)
        self._그리기()

    def _그리기(self):
        self.달제목.config(text="{}년 {}월".format(self.보는달.year, self.보는달.month))
        첫칸 = self.보는달 - datetime.timedelta(days=(self.보는달.weekday() + 1) % 7)  # 일요일 시작
        for i, b in enumerate(self.날버튼):
            d = 첫칸 + datetime.timedelta(days=i)
            이달 = d.month == self.보는달.month
            글색 = "#bbb" if not 이달 else ("#d33" if d.weekday() == 6 else
                                          "#2a6fd6" if d.weekday() == 5 else "#222")
            배경색, 굵게 = "white", False
            if self.모드 == "기간" and self.시작 and self.끝 and self.시작 <= d <= self.끝:
                배경색 = "#dbe8f7"
            if d == self.시작 or (self.끝 and d == self.끝):
                배경색, 글색, 굵게 = 강조, "white", True
            b.config(text=str(d.day), bg=배경색, fg=글색, activebackground="#b9d3f0",
                     font=("맑은 고딕", 9, "bold" if 굵게 else "normal"),
                     command=lambda d=d: self._누름(d))
        if self.모드 == "기간":
            self.선택표시.config(text="선택: {} ~ {}".format(
                core.날짜요일글(self.시작), core.날짜요일글(self.끝) if self.끝 else "?"))
        else:
            self.선택표시.config(text="선택: " + core.날짜요일글(self.시작))

    def _누름(self, d):
        if self.모드 == "하루":
            self.시작 = d
        elif not self.다음클릭은끝:
            self.시작, self.끝 = d, d + datetime.timedelta(days=6)
            self.다음클릭은끝 = True
        else:
            self.시작, self.끝 = min(self.시작, d), max(self.시작, d)
            self.다음클릭은끝 = False
        self._그리기()

    def _확인(self):
        if self.모드 == "기간" and not self.끝:
            return
        if self.콜백:
            self.콜백(self.시작, self.끝)
        self.destroy()


class 앱:
    def __init__(self, root):
        self.root = root
        root.title("AK PLAZA 카드 사은혜택 자동 입력  (버전 {})".format(core.프로그램_버전))
        root.configure(bg=배경)
        try:
            높이 = min(740, root.winfo_screenheight() - 90)   # 노트북 화면에서도 잘리지 않게
            root.geometry("820x{}".format(높이))
            root.minsize(760, min(620, 높이))
        except Exception:
            pass

        self.양식_경로 = tk.StringVar()
        self.입력_경로 = tk.StringVar()
        self.발급포함 = tk.BooleanVar(value=True)
        self.정기포함 = tk.BooleanVar(value=True)
        self.에이클래스포함 = tk.BooleanVar(value=True)
        self.기간바꾸기 = tk.BooleanVar(value=True)    # 양식의 기간·발송일도 바꿀지
        self.주차설정 = []                             # [{"시작","끝","발송일"}] × 5
        self.발송직접 = [False] * 5                    # 발송일을 사용자가 달력으로 직접 골랐는지
        self.기준연월 = None                           # 주차 기본값을 계산한 (연도, 월)
        self.마지막결과폴더 = None
        self.작업큐 = queue.Queue()   # 워커 스레드 → 메인스레드 전달용

        self._헤더()
        self._파일칸("① 엑셀 양식 파일 (.xlsx)", self.양식_경로,
                   [("엑셀 파일", "*.xlsx")], "xlsx")
        self._파일칸("② 이번 달 캘린더 파일 (PPT 권장 / PDF 가능)", self.입력_경로,
                   [("PPT/PDF", "*.pptx *.pdf"), ("PPT", "*.pptx"), ("PDF", "*.pdf")], "input")
        가운데 = tk.Frame(self.root, bg=배경)
        가운데.pack(fill="x", padx=14, pady=(12, 0))
        self._옵션(가운데)
        self._주차칸(가운데)
        self._실행버튼()
        self._로그()

        self._자동채우기()
        self.root.after(150, self._큐처리)   # 메인스레드에서 주기적으로 큐 확인

    # ----- 화면 구성 -----
    def _헤더(self):
        f = tk.Frame(self.root, bg=강조)
        f.pack(fill="x")
        tk.Label(f, text="카드 사은혜택 자동 입력", font=글꼴_제목,
                 bg=강조, fg="white").pack(anchor="w", padx=16, pady=(12, 2))
        안내 = "파일을 아래 칸에 끌어다 놓거나(드래그앤드롭), '파일 찾아보기'로 선택하세요."
        if not DND_사용가능:
            안내 = "'파일 찾아보기' 버튼으로 파일을 선택하세요."
        tk.Label(f, text=안내, font=글꼴, bg=강조, fg="#dce8f5").pack(anchor="w", padx=16, pady=(0, 12))

    def _파일칸(self, 제목, 변수, 필터, 종류):
        box = tk.LabelFrame(self.root, text=" " + 제목 + " ", font=글꼴_굵게,
                            bg=배경, fg="#222", padx=10, pady=6)
        box.pack(fill="x", padx=14, pady=(10, 0))
        row = tk.Frame(box, bg=배경)
        row.pack(fill="x")
        # 끌어다 놓는 칸 (파일을 넣으면 '✔ 파일이름' 으로 바뀝니다)
        drop = tk.Label(row,
                        text=("여기로 파일을 끌어다 놓으세요" if DND_사용가능 else "오른쪽 버튼으로 파일을 선택하세요"),
                        bg="white", fg="#888", font=글꼴, relief="solid", bd=1, anchor="center")
        drop.pack(side="left", fill="x", expand=True, ipady=5)
        if DND_사용가능:
            drop.drop_target_register(DND_FILES)
            drop.dnd_bind("<<Drop>>", lambda e, v=변수, k=종류, d=drop: self._드롭(e, v, k, d))
        tk.Button(row, text="파일 찾아보기", font=글꼴, bg=연회색,
                  command=lambda v=변수, ft=필터, k=종류, d=drop: self._찾아보기(v, ft, k, d)
                  ).pack(side="left", padx=(8, 0))
        # 표시용 드롭 라벨 저장
        setattr(self, "drop_" + 종류, drop)

    def _옵션(self, 부모):
        box = tk.LabelFrame(부모, text=" ③ 포함할 항목 선택 ", font=글꼴_굵게,
                            bg=배경, fg="#222", padx=10, pady=6)
        box.pack(side="left", fill="y", anchor="n")
        tk.Checkbutton(box, text="신한Plus 발급①/발급② 혜택 포함", variable=self.발급포함,
                       bg=배경, font=글꼴, anchor="w").pack(fill="x")
        tk.Checkbutton(box, text="신한Plus 정기 혜택 포함", variable=self.정기포함,
                       bg=배경, font=글꼴, anchor="w").pack(fill="x")
        tk.Checkbutton(box, text="{} 행사 포함 (PPT)".format(core.에이클래스_행사명),
                       variable=self.에이클래스포함,
                       bg=배경, font=글꼴, anchor="w").pack(fill="x")

    def _주차칸(self, 부모):
        box = tk.LabelFrame(부모, text=" ④ 기간 · 발송일 (금~목 한 주, 발송일은 금요일) ",
                            font=글꼴_굵게, bg=배경, fg="#222", padx=10, pady=4)
        box.pack(side="left", fill="both", expand=True, padx=(10, 0))
        위 = tk.Frame(box, bg=배경)
        위.pack(fill="x")
        tk.Checkbutton(위, text="엑셀 양식의 기간·발송일도 바꾸기", variable=self.기간바꾸기,
                       bg=배경, font=글꼴, command=self._주차표시갱신).pack(side="left")
        self.기본값btn = tk.Button(위, text="기본값으로", font=("맑은 고딕", 9), bg=연회색,
                                command=lambda: self._주차기본값(강제=True))
        self.기본값btn.pack(side="right")
        self.주차안내 = tk.Label(box, text="PPT/PDF를 넣으면 그 달 기준으로 자동 계산됩니다.",
                              bg=배경, fg="#666", font=("맑은 고딕", 9))
        self.주차안내.pack(anchor="w")
        표 = tk.Frame(box, bg=배경)
        표.pack(fill="x", pady=(2, 2))
        tk.Label(표, text="기간 (누르면 달력)", bg=배경, fg="#666",
                 font=("맑은 고딕", 9)).grid(row=0, column=1, sticky="w")
        tk.Label(표, text="발송일 (누르면 달력)", bg=배경, fg="#666",
                 font=("맑은 고딕", 9)).grid(row=0, column=2, sticky="w", padx=(6, 0))
        self.기간btn, self.발송btn = [], []
        for i in range(5):
            tk.Label(표, text="{}주차".format(i + 1), bg=배경, font=글꼴).grid(row=i + 1, column=0, padx=(0, 6))
            b1 = tk.Button(표, text="-", width=20, font=("맑은 고딕", 9), bg="white", relief="groove",
                           command=lambda i=i: self._기간고르기(i))
            b1.grid(row=i + 1, column=1, sticky="w", pady=1)
            b2 = tk.Button(표, text="-", width=11, font=("맑은 고딕", 9), bg="white", relief="groove",
                           command=lambda i=i: self._발송고르기(i))
            b2.grid(row=i + 1, column=2, sticky="w", padx=(6, 0), pady=1)
            self.기간btn.append(b1)
            self.발송btn.append(b2)
        self._주차표시갱신()

    def _주차기본값(self, 강제=False):
        """입력 파일(PPT/PDF)의 '26년 11월'로 그 달의 기본 주차·발송일을 계산합니다."""
        입력 = self.입력_경로.get().strip()
        연도 = 월 = None
        if 입력 and os.path.exists(입력) and core.입력종류_판단(입력):
            try:
                연, 월 = core.문서월_읽기(입력, core.입력종류_판단(입력))
                연도 = core.문서연도(연) if 월 else None
            except Exception:
                월 = None
        출처 = "{} 기준".format(os.path.basename(입력)) if 월 else ""
        if not 월:                                    # 달을 못 읽으면 다음 달 기준
            오늘 = datetime.date.today()
            연도, 월 = (오늘.year + (오늘.month == 12), 오늘.month % 12 + 1)
            출처 = "파일에서 달을 못 읽어 다음 달 기준"
        if not 강제 and self.기준연월 == (연도, 월) and self.주차설정:
            return                                   # 같은 달이면 직접 고친 날짜를 유지
        self.기준연월 = (연도, 월)
        self.주차설정 = core.기본_주차설정(연도, 월)
        self.발송직접 = [False] * len(self.주차설정)
        self.주차안내.config(text="{}년 {}월 ({})".format(연도, 월, 출처))
        self._주차표시갱신()

    def _주차표시갱신(self):
        켬 = self.기간바꾸기.get()
        for i in range(len(self.기간btn)):
            if i < len(self.주차설정):
                주 = self.주차설정[i]
                self.기간btn[i].config(text="{} ~ {}".format(core.날짜요일글(주["시작"]), core.날짜요일글(주["끝"])))
                self.발송btn[i].config(text=core.날짜요일글(주["발송일"]))
            상태 = "normal" if (켬 and self.주차설정) else "disabled"
            self.기간btn[i].config(state=상태)
            self.발송btn[i].config(state=상태)
        self.기본값btn.config(state="normal" if 켬 else "disabled")

    def _기간고르기(self, i):
        주 = self.주차설정[i]

        def 적용(시작, 끝):
            주["시작"], 주["끝"] = 시작, 끝
            if not self.발송직접[i]:                 # 발송일을 따로 안 골랐으면 기간 안의 금요일로
                금 = [시작 + datetime.timedelta(days=k) for k in range((끝 - 시작).days + 1)
                     if (시작 + datetime.timedelta(days=k)).weekday() == 4]
                주["발송일"] = 금[0] if 금 else 시작
            self._주차표시갱신()
        달력창(self.root, "{}주차 기간 고르기".format(i + 1), "기간", 주["시작"], 주["끝"], 적용)

    def _발송고르기(self, i):
        주 = self.주차설정[i]

        def 적용(날, _):
            주["발송일"] = 날
            self.발송직접[i] = True
            self._주차표시갱신()
        달력창(self.root, "{}주차 발송일 고르기".format(i + 1), "하루", 주["발송일"], None, 적용)

    def _실행버튼(self):
        f = tk.Frame(self.root, bg=배경)
        f.pack(fill="x", padx=14, pady=12)
        self.실행btn = tk.Button(f, text="▶  엑셀 만들기", font=("맑은 고딕", 12, "bold"),
                                bg=강조, fg="white", activebackground="#094a8c",
                                activeforeground="white", relief="flat", height=1, pady=8,
                                command=self._실행클릭)
        self.실행btn.pack(side="left", fill="x", expand=True)
        self.열기btn = tk.Button(f, text="📂 결과 폴더 열기", font=글꼴, bg=연회색,
                                state="disabled", command=self._폴더열기)
        self.열기btn.pack(side="left", padx=(8, 0), fill="y")

    def _로그(self):
        box = tk.LabelFrame(self.root, text=" 진행 상황 ", font=글꼴_굵게,
                            bg=배경, fg="#222", padx=6, pady=6)
        box.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        self.로그창 = tk.Text(box, height=8, font=("맑은 고딕", 9), bg="#20262e",
                            fg="#e6edf3", relief="flat", wrap="word")
        self.로그창.pack(side="left", fill="both", expand=True)
        sb = tk.Scrollbar(box, command=self.로그창.yview)
        sb.pack(side="right", fill="y")
        self.로그창.config(yscrollcommand=sb.set, state="disabled")

    # ----- 동작 -----
    def _로그출력(self, 글):
        """워커 스레드에서 호출됨 → 큐에만 넣고, 실제 화면 갱신은 메인스레드가 함."""
        self.작업큐.put(("log", str(글)))

    def _화면에로그(self, 글):
        self.로그창.config(state="normal")
        self.로그창.insert("end", str(글) + "\n")
        self.로그창.see("end")
        self.로그창.config(state="disabled")

    def _큐처리(self):
        """메인스레드에서 주기적으로 큐를 비우며 화면을 갱신합니다(Tk는 메인스레드에서만 조작)."""
        try:
            while True:
                종류, 값 = self.작업큐.get_nowait()
                if 종류 == "log":
                    self._화면에로그(값)
                elif 종류 == "done":
                    결과, 폴더 = 값
                    self.마지막결과폴더 = 폴더
                    self.실행btn.config(state="normal", text="▶  엑셀 만들기")
                    self.열기btn.config(state="normal")
                    이름 = os.path.basename(결과.get("결과경로", ""))
                    경고 = 결과.get("경고") or []
                    if 경고:
                        messagebox.showwarning("완료 - 꼭 확인하세요",
                                               "엑셀 파일은 만들었지만, 확인이 필요한 내용이 있습니다.\n\n" +
                                               "\n\n".join("⚠ " + w for w in 경고) +
                                               "\n\n결과 파일: " + 이름)
                    else:
                        messagebox.showinfo("완료",
                                            "엑셀 파일을 만들었습니다!\n\n" + 이름 +
                                            "\n\n'결과 폴더 열기' 버튼으로 확인하세요.")
                elif 종류 == "error":
                    메시지, 자세히 = 값
                    self._화면에로그("\n[오류] " + 메시지)
                    self._화면에로그(자세히)
                    self.실행btn.config(state="normal", text="▶  엑셀 만들기")
                    messagebox.showerror("오류", "처리 중 문제가 발생했습니다.\n\n" + 메시지)
        except queue.Empty:
            pass
        self.root.after(150, self._큐처리)

    def _드롭(self, event, 변수, 종류, drop라벨):
        경로 = 경로정리(event.data)
        self._설정경로(변수, 경로, 종류, drop라벨)

    def _찾아보기(self, 변수, 필터, 종류, drop라벨):
        경로 = filedialog.askopenfilename(filetypes=필터 + [("모든 파일", "*.*")])
        if 경로:
            self._설정경로(변수, 경로, 종류, drop라벨)

    def _설정경로(self, 변수, 경로, 종류, drop라벨):
        경로 = 경로정리(경로)
        if not 경로 or not os.path.exists(경로):
            return
        if 종류 == "input" and core.입력종류_판단(경로) is None:
            messagebox.showwarning("파일 형식", "PPT(.pptx) 또는 PDF(.pdf) 파일만 넣어 주세요.")
            return
        if 종류 == "xlsx" and not 경로.lower().endswith(".xlsx"):
            messagebox.showwarning("파일 형식", "엑셀(.xlsx) 파일을 넣어 주세요.")
            return
        변수.set(경로)
        drop라벨.config(text="✔  " + os.path.basename(경로), fg="#0b7a3b")
        if 종류 == "input":
            self._주차기본값()                       # 새 PPT/PDF의 달 기준으로 기간·발송일 계산

    def _자동채우기(self):
        """프로그램 폴더에서 양식/입력 파일을 자동으로 찾아 미리 넣어 둡니다."""
        폴더 = os.path.dirname(os.path.abspath(__file__))
        try:
            x, p, d = core.파일_자동찾기(폴더)
        except Exception:
            x = p = d = None
        if x:
            self.양식_경로.set(x)
            self.drop_xlsx.config(text="✔  " + os.path.basename(x), fg="#0b7a3b")
        inp = p or d
        if inp:
            self.입력_경로.set(inp)
            self.drop_input.config(text="✔  " + os.path.basename(inp), fg="#0b7a3b")
        self._주차기본값()

    def _실행클릭(self):
        양식 = self.양식_경로.get().strip()
        입력 = self.입력_경로.get().strip()
        if not 양식 or not os.path.exists(양식):
            messagebox.showwarning("확인", "엑셀 양식 파일(.xlsx)을 먼저 넣어 주세요.")
            return
        if not 입력 or not os.path.exists(입력):
            messagebox.showwarning("확인", "이번 달 PPT(또는 PDF) 파일을 먼저 넣어 주세요.")
            return
        종류 = core.입력종류_판단(입력)
        없음 = core.라이브러리_확인(종류)
        if 없음:
            messagebox.showerror("부품 필요",
                                 "다음 부품이 설치되어 있지 않습니다:\n" + ", ".join(없음) +
                                 "\n\n먼저 '최초설치.bat' 을 한 번 실행해 주세요.")
            return
        # 양식(주차 기간)과 PPT/PDF의 달이 맞는지 점검 → 지난달 양식이면 행사가 빠질 수 있음
        # (기간·발송일을 새로 바꾸는 경우엔 지난달 양식이어도 문제없으므로 점검 생략)
        월경고 = "" if self.기간바꾸기.get() else core.사전점검(양식, 입력, 종류)
        if 월경고 and not messagebox.askyesno(
                "양식 확인",
                "⚠ " + 월경고 + "\n\n지금 선택된 양식: " + os.path.basename(양식) +
                "\n\n그래도 계속할까요?\n('아니요'를 누르고 ① 칸에 이번 달 양식을 넣는 것을 권장합니다.)",
                default="no"):
            return
        # 로그 비우기
        self.로그창.config(state="normal"); self.로그창.delete("1.0", "end")
        self.로그창.config(state="disabled")
        self.실행btn.config(state="disabled", text="처리 중...")
        self.열기btn.config(state="disabled")

        폴더 = os.path.dirname(os.path.abspath(입력))   # 결과는 입력 파일 폴더에 저장

        발급 = self.발급포함.get()
        정기 = self.정기포함.get()
        에이클래스 = self.에이클래스포함.get()
        주차설정 = [dict(x) for x in self.주차설정] if (self.기간바꾸기.get() and self.주차설정) else None

        def 작업():
            try:
                결과 = core.혜택_처리(양식, 입력, 종류, 발급, 정기, 폴더, 로그=self._로그출력,
                                   에이클래스포함=에이클래스, 주차설정=주차설정)
                self._로그출력("\n=== 완료! '결과 폴더 열기' 버튼으로 확인하세요. ===")
                self.작업큐.put(("done", (결과, 폴더)))
            except Exception as e:
                self.작업큐.put(("error", (str(e), traceback.format_exc())))
        threading.Thread(target=작업, daemon=True).start()

    def _폴더열기(self):
        폴더 = self.마지막결과폴더
        if not 폴더 or not os.path.isdir(폴더):
            return
        try:
            os.startfile(폴더)                       # 윈도우
        except AttributeError:
            import subprocess
            opener = "open" if sys.platform == "darwin" else "xdg-open"
            subprocess.Popen([opener, 폴더])


def main():
    root = TkinterDnD.Tk() if DND_사용가능 else tk.Tk()
    앱(root)
    root.mainloop()


if __name__ == "__main__":
    main()
