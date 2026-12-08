# 칼퇴비서 — 화면
#   python gui.py   (실행파일로 묶으면 칼퇴비서.exe)
#   필요한 것: pip install customtkinter tkinterdnd2
#   (예전 디자인은 gui_이전디자인.py 에 그대로 남아 있어요)
import copy
import os
import re
import subprocess
import sys
import threading
import tkinter as tk
import traceback
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

import customtkinter as ctk

try:                                    # 끌어다 놓기 (없어도 프로그램은 돌아가요)
    from tkinterdnd2 import DND_FILES, TkinterDnD
    끌어놓기 = True
except Exception:
    끌어놓기 = False

import handover
import movelog
import organize
import settings

글꼴 = "맑은 고딕"
아이콘글꼴 = "Segoe MDL2 Assets"      # 윈도우 10·11 에 들어 있는 아이콘 글꼴
배경 = "#f6f7f9"          # 본문 바탕
옆색 = "#eef0f4"          # 사이드바
카드색 = "#ffffff"
테두리 = "#e2e5ea"
강조 = "#2f6fde"
강조진 = "#2459b8"
강조연 = "#e8f0fd"
글색 = "#1f2933"
흐림 = "#6b7785"
아주흐림 = "#9aa5b1"
노랑 = "#fff4ce"
노랑글 = "#8a5a00"
누름 = "#e3e7ed"

def 자원(이름):
    """아이콘 같은 그림 파일 위치 (exe 로 묶었을 때는 exe 안에 풀린 곳)"""
    바탕 = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return 바탕 / "assets" / 이름


# 정리할 때 고르는 작업 → (단추 위 설명, 실행 단추 글, 확인 창 글)
작업뜻 = {
    "이동": ("원본을 새 폴더로 옮겨요 (원래 자리에는 안 남아요)", "이동해서", "원본을 옮겨요"),
    "복사": ("원본은 그대로 두고 새 폴더에 복사본을 만들어요", "복사해서", "원본은 그대로 두고 복사본을 만들어요"),
    "바로가기": ("원본을 새 폴더로 옮기고, 원래 자리에는 바로가기를 남겨요 (예전 자리에서도 바로 열 수 있어요)",
             "바로가기 남기고", "원본을 옮기고 원래 자리에는 바로가기를 남겨요"),
}

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


# ═══════════════════════ 도우미 ═══════════════════════
def 열기(p):
    """폴더·파일을 윈도우 기본 프로그램으로 열어요.
    os.startfile 이 '원격 프로시저를 호출하지 못했습니다(WinError 1726)' 같은 윈도우 셸 오류를 내면
    탐색기(explorer.exe)에 직접 맡겨서 열어요."""
    p = str(Path(p))
    try:
        os.startfile(p)
    except OSError:
        try:
            subprocess.Popen(["explorer", p])
        except OSError as e:
            messagebox.showwarning("칼퇴비서", f"열지 못했어요. 탐색기에서 직접 열어 주세요:\n{p}\n\n({e})")


def 폴더열기(p):
    p = Path(p)
    if p.exists():
        열기(p)
    else:
        messagebox.showinfo("칼퇴비서", f"폴더가 아직 없어요:\n{p}")


def 파일위치열기(p):
    p = Path(p)
    if p.exists():
        subprocess.Popen(["explorer", "/select,", str(p)])
    elif p.parent.exists():
        열기(p.parent)
    else:
        messagebox.showinfo("칼퇴비서", f"그 위치가 지금은 없어요:\n{p}")


def 짧게(경로, 길이=46):
    s = str(경로)
    return s if len(s) <= 길이 else "…" + s[-(길이 - 1):]


def 일하기(창, 일, 끝나면, 실패하면=None):
    """오래 걸리는 일을 뒤에서 돌리고, 끝나면 화면에서 이어서 처리해요.
    그 사이 다른 화면으로 옮겨 갔으면 결과는 조용히 버려요."""
    뿌리 = 창.winfo_toplevel()

    def 살아있으면(f):
        try:
            if 창.winfo_exists():
                f()
        except tk.TclError:
            pass

    def 돌리기():
        try:
            결과 = 일()
        except Exception as e:
            # except 가 끝나면 e 가 지워져요. 화면에서 나중에 보여 줄 오류와 자세한 내용을 따로 잡아 둬요.
            오류, 자세히 = e, traceback.format_exc()
            if 실패하면:
                뿌리.after(0, lambda: 살아있으면(lambda: 실패하면(오류)))
            else:
                뿌리.after(0, lambda: 오류보이기(오류, 자세히))
            return
        뿌리.after(0, lambda: 살아있으면(lambda: 끝나면(결과)))
    threading.Thread(target=돌리기, daemon=True).start()


def 오류보이기(e, 자세히=None):
    if isinstance(e, RuntimeError):
        messagebox.showwarning("칼퇴비서", str(e))
    else:
        자세히 = 자세히 or "".join(traceback.format_exception(e))
        messagebox.showerror("칼퇴비서 - 오류", f"{type(e).__name__}: {e}\n\n{자세히[-1500:]}")


def 파일수(p):
    try:
        return sum(1 for x in Path(p).iterdir() if x.is_file())
    except OSError:
        return None


# ─── 보기 좋은 부품들 ───
def 글씨(크기=13, 굵게=False):
    return ctk.CTkFont(family=글꼴, size=크기, weight="bold" if 굵게 else "normal")


def 글자(부모, 글="", 크기=13, 굵게=False, 색=None, **k):
    return ctk.CTkLabel(부모, text=글, font=글씨(크기, 굵게), text_color=색 or 글색, **k)


def 설명글(부모, 글, 폭=720, 크기=12):
    return 글자(부모, 글, 크기, 색=흐림, justify="left", wraplength=폭, anchor="w")


def 단추(부모, 글, 명령, 종류="보통", **k):
    모양 = {
        "강조": dict(fg_color=강조, hover_color=강조진, text_color="white", border_width=0),
        "보통": dict(fg_color=카드색, hover_color="#f0f2f5", text_color=글색, border_width=1, border_color=테두리),
        "조용": dict(fg_color="transparent", hover_color=누름, text_color=흐림, border_width=0),
    }[종류]
    k.setdefault("height", 34)
    k.setdefault("width", 80)
    return ctk.CTkButton(부모, text=글, command=명령, corner_radius=8,
                         font=글씨(13, 종류 == "강조"), **모양, **k)


def 아이콘제목(부모, 아이콘, 제목, 크기, 바탕):
    """아이콘 + 굵은 제목 한 줄. 아이콘은 윈도우 아이콘 글꼴로 그려요
    (이모지 글자는 처음 그릴 때 윈도우가 글꼴을 모두 뒤지느라 1~2초씩 걸려요)."""
    줄 = ctk.CTkFrame(부모, fg_color=바탕, corner_radius=0)
    ctk.CTkLabel(줄, text=아이콘, font=ctk.CTkFont(family=아이콘글꼴, size=크기 + 1), text_color=강조,
                 width=20, height=24).pack(side="left", padx=(0, 8))
    글자(줄, 제목, 크기, True, height=24).pack(side="left")
    return 줄


_폴더그림 = []


def 폴더그림():
    """단추 앞의 작은 폴더 그림. 글자 📁 를 쓰면 윈도우가 그 글자가 있는 글꼴을 모두 뒤지느라
    처음 그릴 때 1~2초가 걸려서(켜질 때 느려짐), 그림으로 그려 둬요."""
    if not _폴더그림:
        try:
            from PIL import Image, ImageDraw
            크기 = 4                                   # 크게 그려서 줄이면 테두리가 매끄러워요
            그림 = Image.new("RGBA", (16 * 크기, 16 * 크기), (0, 0, 0, 0))
            d = ImageDraw.Draw(그림)
            d.rounded_rectangle((1 * 크기, 3 * 크기, 7 * 크기, 6 * 크기), 크기, fill="#f2b84b")
            d.rounded_rectangle((1 * 크기, 5 * 크기, 15 * 크기, 14 * 크기), 크기 * 1.2, fill="#f6c95e")
            _폴더그림.append(ctk.CTkImage(그림, size=(16, 16)))
        except Exception:
            _폴더그림.append(None)
    return _폴더그림[0]


def 카드(부모, 색=카드색, **k):
    return ctk.CTkFrame(부모, fg_color=색, corner_radius=12, border_width=1, border_color=테두리, **k)


def 투명(부모):
    return ctk.CTkFrame(부모, fg_color="transparent", corner_radius=0)


def 체크(부모, 글, 변수, **k):
    return ctk.CTkCheckBox(부모, text=글, variable=변수, font=글씨(13), text_color=글색, fg_color=강조,
                           hover_color=강조진, border_color="#b8c0cb", checkbox_width=20, checkbox_height=20,
                           corner_radius=5, border_width=2, **k)


def 라디오(부모, 글, 변수, 값):
    return ctk.CTkRadioButton(부모, text=글, variable=변수, value=값, font=글씨(13), text_color=글색,
                              fg_color=강조, hover_color=강조진, border_color="#b8c0cb",
                              radiobutton_width=18, radiobutton_height=18)


def 입력칸(부모, 변수, **k):
    k.setdefault("height", 36)
    return ctk.CTkEntry(부모, textvariable=변수, font=글씨(13), fg_color=카드색, border_color=테두리,
                        border_width=1, corner_radius=8, text_color=글색, **k)


def 고르기칸(부모, 변수, 값들, 읽기만=False, **k):
    return ctk.CTkComboBox(부모, variable=변수, values=list(값들), font=글씨(13), dropdown_font=글씨(13),
                           fg_color=카드색, border_color=테두리, border_width=1, button_color=테두리,
                           button_hover_color="#cfd5dd", text_color=글색, corner_radius=8, height=36,
                           state="readonly" if 읽기만 else "normal", **k)


class 고르기단추(ctk.CTkFrame):
    """여러 개 중 하나를 고르는 단추 줄.
    고른 단추는 파란 바탕 + 흰 굵은 글씨 + ✓ 표시, 안 고른 단추는 회색 글씨라 무엇을 골랐는지 바로 보여요."""

    def __init__(self, 부모, 값들, 변수, 명령=None, 폭=88, 높이=34):
        super().__init__(부모, fg_color="#e3e7ed", corner_radius=10)
        self.변수, self.명령, self.단추들 = 변수, 명령, {}
        for 값 in 값들:
            b = ctk.CTkButton(self, text=값, width=폭, height=높이 - 6, corner_radius=8, border_width=0,
                              command=lambda v=값: self.고르기(v))
            b.pack(side="left", padx=3, pady=3)
            self.단추들[값] = b
        self.칠하기()

    def 고르기(self, 값):
        self.변수.set(값)
        self.칠하기()
        if self.명령:
            self.명령(값)

    def 칠하기(self):
        for 값, b in self.단추들.items():
            if 값 == self.변수.get():
                b.configure(text=f"✓ {값}", fg_color=강조, hover_color=강조진, text_color="white", font=글씨(13, True))
            else:
                b.configure(text=값, fg_color="transparent", hover_color="#d3d9e1", text_color="#5f6b7a",
                            font=글씨(13))


def 표만들기(부모, 열들, 폭들, 트리=False, 가운데=()):
    """흰 카드 안에 깔끔한 표를 만들어요. (카드, 표) 를 돌려줘요."""
    틀 = 카드(부모)
    안 = tk.Frame(틀, bg=카드색)
    안.pack(fill="both", expand=True, padx=8, pady=8)
    표 = ttk.Treeview(안, columns=열들[1:] if 트리 else 열들, show="tree headings" if 트리 else "headings",
                     selectmode="extended")
    for i, (열, 폭) in enumerate(zip(열들, 폭들)):
        id = "#0" if 트리 and i == 0 else 열
        표.heading(id, text=열, anchor="w" if 열 not in 가운데 else "center")
        표.column(id, width=폭, minwidth=24, anchor="center" if 열 in 가운데 else "w", stretch=열 not in 가운데)
    세로 = ctk.CTkScrollbar(안, command=표.yview, fg_color=카드색, button_color="#d3d8df",
                          button_hover_color="#b8c0cb", width=12)
    표.configure(yscrollcommand=세로.set)
    세로.pack(side="right", fill="y")
    표.pack(side="left", fill="both", expand=True)
    return 틀, 표


# ═══════════════════════ 화면(페이지) 바탕 ═══════════════════════
class 페이지(ctk.CTkFrame):
    메뉴 = None          # 사이드바에서 불이 들어올 메뉴 이름

    def __init__(self, 앱, 제목, 설명="", 위로=None):
        super().__init__(앱.본문, fg_color="transparent", corner_radius=0)
        self.앱 = 앱
        머리 = 투명(self)
        머리.pack(fill="x", padx=32, pady=(24, 14))
        self.머리오른 = ctk.CTkFrame(머리, fg_color="transparent", corner_radius=0, height=1)   # 비어 있어도 높이 차지 안 하게
        self.머리오른.pack(side="right", anchor="s")
        왼 = 투명(머리)
        왼.pack(side="left", fill="x", expand=True)
        if 위로:
            이름, 클래스 = 위로
            l = 글자(왼, f"‹  {이름}", 12, 색=강조, cursor="hand2", height=20)
            l.pack(anchor="w")
            l.bind("<Button-1>", lambda e: 앱.보여주기(클래스))
        글자(왼, 제목, 22, True, height=34).pack(anchor="w")
        if 설명:
            d = 설명글(왼, 설명, 600, 13)
            d.pack(anchor="w", fill="x")

            def 줄바꿈폭(e, d=d):           # 창 너비에 맞춰 설명이 잘리지 않고 다음 줄로 넘어가게
                배율 = ctk.ScalingTracker.get_widget_scaling(d)
                d.configure(wraplength=max(300, int(e.width / 배율) - 10))
            왼.bind("<Configure>", 줄바꿈폭, add="+")
        self.틀 = 투명(self)
        self.틀.pack(fill="both", expand=True, padx=32, pady=(0, 12))

    def 화면에서(self, f):
        """뒤에서 도는 일이 화면을 고칠 때 써요."""
        self.앱.after(0, lambda: self.winfo_exists() and f())


# ═══════════════════════ 정리하기 (첫 화면 · 끌어다 놓기) ═══════════════════════
class 정리하기페이지(페이지):
    메뉴 = "정리하기"

    def __init__(self, 앱):
        super().__init__(앱, "정리하기", "업무 파일을 규칙대로 이름 붙이고 폴더별로 정리해요. 실행 전에 꼭 미리보기로 보여드려요.")
        s = 앱.설정

        # ── 끌어다 놓는 칸 ──
        self.칸 = ctk.CTkFrame(self.틀, fg_color="#f3f7fe", corner_radius=16, border_width=2, border_color="#c9daf8",
                              height=230, cursor="hand2")
        self.칸.pack(fill="x")
        self.칸.pack_propagate(False)
        안 = 투명(self.칸)
        안.configure(fg_color="#f3f7fe")
        안.place(relx=0.5, rely=0.5, anchor="center")
        글자(안, "⇩", 34, 색=강조, height=44).pack()
        큰글 = 글자(안, "정리할 폴더를 여기에 끌어다 놓으세요", 17, True, height=30)
        큰글.pack()
        작은글 = 글자(안, "또는 눌러서 폴더 고르기  ·  설정은 그대로, 이번에만 정리해요", 12, 색=흐림, height=22)
        작은글.pack(pady=(2, 0))
        if not self.등록(self.칸):
            큰글.configure(text="여기를 눌러 정리할 폴더를 고르세요")
            작은글.configure(text="설정은 그대로, 이번에만 정리해요")

        # ── 자주 정리하는 곳 ──
        줄 = 투명(self.틀)
        줄.pack(fill="x", pady=(18, 0))
        글자(줄, "자주 정리하는 곳", 13, True).pack(side="left")
        단추(줄, "바꾸기", lambda: 앱.보여주기(폴더페이지), "조용", width=60, height=28).pack(side="left", padx=6)
        곳줄 = 투명(self.틀)
        곳줄.pack(fill="x", pady=(6, 0))
        if s["정리할폴더"]:
            for p in s["정리할폴더"]:
                n = 파일수(p)
                글 = f"{Path(p).name or p}" + (f"  ·  {n}" if n is not None else "  ·  (없음)")
                단추(곳줄, 글, lambda p=p: 앱.보여주기(미리보기페이지, [p]), image=폴더그림(),
                   compound="left").pack(side="left", padx=(0, 8))
            단추(곳줄, "▶  모두 미리보기", lambda: 앱.보여주기(미리보기페이지), "강조", width=140).pack(side="right")
        else:
            설명글(곳줄, "아직 정리할 곳이 없어요. '바꾸기'를 눌러 바탕 화면이나 다운로드를 넣어 보세요.").pack(anchor="w")

        # ── 숫자 요약 ──
        타일줄 = 투명(self.틀)
        타일줄.pack(fill="x", pady=(18, 0))
        for i in range(3):
            타일줄.columnconfigure(i, weight=1, uniform="t")
        총 = sum(n for n in (파일수(p) for p in s["정리할폴더"]) if n)
        기록 = list(movelog.실행요약())
        실행들 = [r for r in 기록 if not r[1].startswith("되돌림")]
        마지막 = 실행들[-1] if 실행들 else None
        되돌릴수 = sum(1 for r in 실행들 if not r[4])
        self.타일(타일줄, 0, "정리할 곳에 있는 파일", f"{총}개", "바로 안에 있는 파일 기준")
        self.타일(타일줄, 1, "지난 정리", (마지막[5][:16] if 마지막 else "아직 없음"),
                f"{마지막[1]} {마지막[2]}개" if 마지막 else "처음 정리를 해 보세요")
        self.타일(타일줄, 2, "되돌릴 수 있는 정리", f"{되돌릴수}번", "언제든 원래대로 돌릴 수 있어요")

        아래 = 투명(self.틀)
        아래.pack(fill="x", pady=(16, 0))
        설명글(아래, f"정리한 곳  {짧게(s['보낼폴더'], 80)}").pack(side="left")
        단추(아래, "열기", lambda: 폴더열기(s["보낼폴더"]), "조용", width=50, height=26).pack(side="left", padx=4)

    def 타일(self, 부모, 칸, 이름, 값, 덧글):
        t = ctk.CTkFrame(부모, fg_color="#eceff3", corner_radius=10)
        t.grid(row=0, column=칸, sticky="nsew", padx=(0 if 칸 == 0 else 6, 0 if 칸 == 2 else 6))
        글자(t, 이름, 12, 색=흐림, height=18).pack(anchor="w", padx=16, pady=(12, 0))
        글자(t, 값, 20, True, height=30).pack(anchor="w", padx=16)
        글자(t, 덧글, 11, 색=아주흐림, height=16).pack(anchor="w", padx=16, pady=(0, 12))

    def 등록(self, w):
        """칸과 그 안의 모든 부품이 클릭·끌어다 놓기를 받게 해요. → 끌어다 놓기 등록에 성공했는지"""
        w.bind("<Button-1>", lambda e: self.고르기(), add="+")
        됨 = False
        if 끌어놓기:
            try:
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self.놓였을때)
                w.dnd_bind("<<DropEnter>>", lambda e: (self.칸.configure(border_color=강조), e.action)[1])
                w.dnd_bind("<<DropPosition>>", lambda e: e.action)
                w.dnd_bind("<<DropLeave>>", lambda e: (self.칸.configure(border_color="#c9daf8"), e.action)[1])
                됨 = True
            except Exception as e:                # 조용히 넘기지 않고 남겨 둬요 (화면 글도 '눌러서 고르기'로 바뀌어요)
                print("끌어다 놓기 등록 실패:", w, e, file=sys.stderr)
        # customtkinter 칸(CTkFrame)은 바탕 그림판(_canvas)을 winfo_children() 에서 숨겨요.
        # 칸 넓이 대부분이 이 그림판이라, 이것까지 등록해야 칸 어디에 놓아도 받아요. (예전엔 가운데 글자 위에서만 됐어요)
        아이들 = list(w.winfo_children())
        숨은 = getattr(w, "_canvas", None)
        if isinstance(숨은, tk.Widget) and 숨은 not in 아이들:
            아이들.append(숨은)
        for c in 아이들:
            됨 = self.등록(c) or 됨
        return 됨

    def 고르기(self):
        p = filedialog.askdirectory(title="이번에 정리할 폴더 고르기")
        if p:
            self.앱.보여주기(미리보기페이지, [str(Path(p))])

    def 놓였을때(self, e):
        self.칸.configure(border_color="#c9daf8")
        경로들 = [Path(x) for x in self.tk.splitlist(e.data)]
        폴더들 = [str(p) for p in 경로들 if p.is_dir()]
        if not 폴더들:                       # 알림 창은 끌어 놓기가 끝난 뒤에 (안 그러면 탐색기가 창을 닫을 때까지 멈춰요)
            self.앱.after(10, lambda: messagebox.showinfo("칼퇴비서", "파일이 아니라 폴더를 끌어다 놓아 주세요."))
            return e.action
        self.앱.after(10, lambda: self.앱.보여주기(미리보기페이지, 폴더들))
        return e.action


# ═══════════════════════ 미리보기 (지금 → 정리 후) ═══════════════════════
class 미리보기페이지(페이지):
    메뉴 = "정리하기"

    def __init__(self, 앱, 정리할=None):
        """정리할: 이번에만 정리할 폴더 목록 (없으면 설정에 저장된 '정리할 곳')"""
        s = 앱.설정
        보일곳 = 정리할 or s["정리할폴더"]
        이름들 = ", ".join(Path(p).name or p for p in 보일곳) or "(없음)"
        super().__init__(앱, "미리보기", f"{이름들}{'  (이번에만)' if 정리할 else ''}   →   {짧게(s['보낼폴더'], 60)}",
                         위로=("정리하기", 정리하기페이지))
        self.정리할 = 정리할
        단추(self.머리오른, "다른 폴더", self.곳바꾸기, width=110, image=폴더그림(), compound="left").pack(side="right")
        self.하위 = tk.BooleanVar(value=s["하위폴더포함"])
        체크(self.머리오른, "하위 폴더까지", self.하위, command=self.하위바꾸기).pack(side="right", padx=14)

        # ── 숫자 타일 ──
        타일줄 = 투명(self.틀)
        타일줄.pack(fill="x")
        self.숫자 = {}
        for i, (키, 이름, 색) in enumerate((("정리", "정리할 파일", 글색), ("확인", "확인 필요", 노랑글),
                                           ("뺌", "뺀 파일", 흐림), ("그대로", "그대로 둠", 흐림))):
            타일줄.columnconfigure(i, weight=1, uniform="t")
            t = ctk.CTkFrame(타일줄, fg_color=노랑 if 키 == "확인" else "#eceff3", corner_radius=10)
            t.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 5, 0 if i == 3 else 5))
            글자(t, 이름, 12, 색=노랑글 if 키 == "확인" else 흐림, height=18).pack(anchor="w", padx=14, pady=(10, 0))
            self.숫자[키] = 글자(t, "–", 20, True, 색=색, height=30)
            self.숫자[키].pack(anchor="w", padx=14, pady=(0, 10))

        # ── 거르기 · 진행 ──
        줄 = 투명(self.틀)
        줄.pack(fill="x", pady=(14, 6))
        self.보기 = tk.StringVar(value="전체")
        고르기단추(줄, ["전체", "확인 필요", "그대로 둠"], self.보기, self.표다시, 폭=96, 높이=34).pack(side="left")
        self.진행글 = tk.StringVar(value="파일을 읽는 중…")
        글자(줄, textvariable=self.진행글, 크기=12, 색=흐림).pack(side="right")
        self.진행바 = ctk.CTkProgressBar(self.틀, height=4, progress_color=강조, fg_color="#e3e7ed", corner_radius=2)
        self.진행바.set(0)
        self.진행바.pack(fill="x", pady=(0, 8))

        # ── 아래 단추 (먼저 아래에 붙여 둬야 창이 작아도 가려지지 않아요) ──
        아래 = 투명(self.틀)
        아래.pack(side="bottom", fill="x", pady=(8, 0))
        단추(아래, "선택한 줄 넣기/빼기", self.넣고빼기, width=150).pack(side="left")
        self.실행버튼 = 단추(아래, "▶  정리하기", self.실행, "강조", width=170, height=38, state="disabled")
        self.실행버튼.pack(side="right")
        단추(아래, "뒤로", lambda: 앱.보여주기(정리하기페이지), width=70, height=38).pack(side="right", padx=8)
        self.작업 = tk.StringVar(value="이동")
        고르기단추(아래, list(작업뜻), self.작업, lambda v: self.작업바뀜(), 폭=86, 높이=40).pack(side="right", padx=8)
        self.작업설명 = 글자(self.틀, "", 12, 색=흐림, justify="right", anchor="e", height=20)  # 창이 좁아도 안 가려지게 단추 위 한 줄에
        self.작업설명.pack(side="bottom", fill="x", pady=(6, 0))

        # ── 고른 줄의 자세한 판단 근거 ──
        자세틀 = ctk.CTkFrame(self.틀, fg_color=강조연, corner_radius=10)
        자세틀.pack(side="bottom", fill="x", pady=(8, 0))
        self.자세히 = 글자(자세틀, "줄을 하나 누르면 여기에 왜 이렇게 정리하는지 자세히 보여요.", 12, 색=강조진,
                        justify="left", anchor="w", wraplength=1000)
        self.자세히.pack(fill="x", padx=14, pady=10)
        자세틀.bind("<Configure>", lambda e: self.자세히.configure(wraplength=max(400, e.width - 40)))
        설명글(self.틀, "줄을 두 번 누르거나 Space로 넣기/빼기   ·   노란 줄 = 자동으로 분류하지 않고 '확인필요' 폴더로 (직접 확인할 파일)   ·   "
                     "[최신본]/[이전본] = 같은 주제 파일 중 최신/이전 버전", 1000, 11).pack(side="bottom", anchor="w", pady=(4, 0))

        # ── 표 ──
        표틀, self.표 = 표만들기(self.틀, ("포함", "지금 이름", "→", "새 이름", "새 폴더", "판단 근거"),
                            (44, 200, 26, 250, 220, 420), 가운데=("포함", "→"))
        표틀.pack(fill="both", expand=True)
        self.표.tag_configure("확인", background=노랑)
        self.표.tag_configure("제외", foreground=아주흐림)
        self.표.tag_configure("뺌", foreground=아주흐림)
        self.표.bind("<Double-1>", lambda e: self.넣고빼기())
        self.표.bind("<space>", lambda e: self.넣고빼기())
        self.표.bind("<<TreeviewSelect>>", lambda e: self.자세히보이기())

        self.계획 = None
        self.작업바뀜()
        일하기(self, lambda: organize.계획세우기(정리할폴더=self.정리할, 진행=self.진행알림), self.채우기)

    def 다시열기(self, 정리할):
        self.앱.보여주기(미리보기페이지, 정리할)

    def 곳바꾸기(self):
        p = filedialog.askdirectory(title="정리할 폴더 고르기")
        if p:
            self.다시열기([str(Path(p))])

    def 하위바꾸기(self):
        if self.하위.get() and not messagebox.askyesno(
                "칼퇴비서", "하위 폴더 안의 파일까지 모두 새 규칙으로 옮겨요.\n"
                           "이미 정리해 둔 폴더를 고르면 그 구조가 바뀔 수 있어요. (정리한 곳 안은 건드리지 않아요)\n\n계속할까요?"):
            self.하위.set(False)
            return
        self.앱.설정["하위폴더포함"] = self.하위.get()
        self.앱.저장하기()
        self.after(10, lambda: self.다시열기(self.정리할))      # 체크 칸이 클릭 처리를 다 마친 뒤에 화면을 다시 만들어요

    def 진행알림(self, i, n, 이름):
        self.화면에서(lambda: (self.진행바.set(i / max(n, 1)), self.진행글.set(f"읽는 중 {i}/{n}  ·  {짧게(이름, 40)}")))

    표시글 = {"🆕": "[최신본]", "🕘": "[이전본]"}

    @classmethod
    def 행값(cls, h):
        앞 = " ".join(글 for 기호, 글 in cls.표시글.items() if 기호 in h["표시"])
        return ("✔" if h["포함"] else "✖", h["파일"].name, "→", h["새이름"], " › ".join(h["폴더부분"]),
                f"{앞} {h['이유']}".strip())

    def 작업바뀜(self):
        self.작업설명.configure(text=작업뜻[self.작업.get()][0])
        self.요약갱신()

    def 자세히보이기(self):
        s = self.표.selection()
        if not s or not self.계획:
            return
        iid = s[0]
        if iid.startswith("x"):
            f, 이유 = self.계획["제외"][int(iid[1:])]
            글 = f"{f.name}\n이번에는 건드리지 않아요  ←  {이유}"
        else:
            h = self.계획["항목"][int(iid)]
            글 = (f"{h['파일'].name}   →   {' › '.join(h['폴더부분'])} › {h['새이름']}\n"
                 + h.get("자세히", h["이유"]))
        self.자세히.configure(text=글)

    @staticmethod
    def 행태그(h):
        if not h["포함"]:
            return ("뺌",)
        return ("확인",) if h["확인필요"] else ()

    def 채우기(self, 계획):
        self.계획 = 계획
        self.진행바.set(1)
        self.진행글.set("다 읽었어요. 확인한 뒤 '정리하기'를 누르세요.")
        self.표다시()
        if 계획["경고"]:
            messagebox.showwarning("칼퇴비서", "\n".join(계획["경고"]))
        self.요약갱신()

    def 표다시(self, *a):
        if not self.계획:
            return
        self.표.delete(*self.표.get_children())
        보기 = self.보기.get()
        if 보기 != "그대로 둠":
            for i, h in enumerate(self.계획["항목"]):
                if 보기 == "확인 필요" and not h["확인필요"]:
                    continue
                self.표.insert("", "end", iid=str(i), values=self.행값(h), tags=self.행태그(h))
        if 보기 != "확인 필요":
            for i, (f, 이유) in enumerate(self.계획["제외"]):
                self.표.insert("", "end", iid=f"x{i}", tags=("제외",), values=("—", f.name, "", "(그대로 둠)", "", 이유))

    def 요약갱신(self):
        if not self.계획:
            return
        h = self.계획["항목"]
        넣음 = sum(1 for x in h if x["포함"])
        확인 = sum(1 for x in h if x["포함"] and x["확인필요"])
        self.숫자["정리"].configure(text=f"{넣음}")
        self.숫자["확인"].configure(text=f"{확인}")
        self.숫자["뺌"].configure(text=f"{len(h) - 넣음}")
        self.숫자["그대로"].configure(text=f"{len(self.계획['제외'])}")
        self.실행버튼.configure(text=f"▶  {넣음}개 {작업뜻[self.작업.get()][1]} 정리", state="normal" if 넣음 else "disabled")

    def 넣고빼기(self):
        if not self.계획:
            return
        for iid in self.표.selection():
            if iid.startswith("x"):
                continue
            h = self.계획["항목"][int(iid)]
            h["포함"] = not h["포함"]
            self.표.item(iid, values=self.행값(h), tags=self.행태그(h))
        self.요약갱신()

    def 실행(self):
        넣음 = sum(1 for x in self.계획["항목"] if x["포함"])
        작업 = self.작업.get()
        if not 넣음:
            return
        뜻 = 작업뜻[작업][2]
        if not messagebox.askyesno("칼퇴비서", f"{넣음}개 파일을 [{작업}] 방식으로 정리할까요?  ({뜻})\n\n정리한 곳: {self.계획['보낼폴더']}\n\n"
                                            "모든 과정이 기록지에 남고, '되돌리기'로 언제든 원래대로 돌릴 수 있어요."):
            return
        self.실행버튼.configure(state="disabled")
        self.진행바.set(0)
        self.앱.바쁨 = True

        def 일():
            번호, 성공, 실패 = organize.실행하기(self.계획, 작업, 진행=lambda i, n, 이름: self.화면에서(
                lambda: (self.진행바.set(i / max(n, 1)), self.진행글.set(f"{작업} 중 {i}/{n}  ·  {짧게(이름, 40)}"))))
            return 번호, 성공, 실패, movelog.확인하기(번호)

        def 끝(결과):
            self.앱.바쁨 = False
            번호, 성공, 실패, 확인 = 결과
            글 = f"{작업} 완료: {성공}개 성공, {len(실패)}개 실패\n"
            글 += "확인 결과: ✅ 모두 기록과 일치해요." if not 확인["문제"] else f"확인 결과: ⚠ 문제 {len(확인['문제'])}건"
            if 실패:
                글 += "\n\n실패한 파일:\n" + "\n".join(실패[:10])
            self.앱.상태알림(f"{작업} 완료 {성공}개 (실행번호 {번호})")
            if messagebox.askyesno("칼퇴비서", 글 + "\n\n정리된 폴더를 열까요?"):
                폴더열기(self.계획["보낼폴더"])
            self.앱.보여주기(정리하기페이지)

        def 실패(e):
            self.앱.바쁨 = False
            오류보이기(e)
            self.실행버튼.configure(state="normal")
        일하기(self, 일, 끝, 실패)


# ═══════════════════════ 되돌리기 ═══════════════════════
class 되돌리기페이지(페이지):
    메뉴 = "되돌리기"

    def __init__(self, 앱):
        super().__init__(앱, "되돌리기", "지난 정리를 골라 '확인하기'나 '되돌리기'를 누르세요. 되돌리면 파일이 원래 이름·원래 자리로 돌아가요.")
        단추(self.머리오른, "새로고침", self.채우기, width=80).pack(side="right")
        표틀, self.표 = 표만들기(self.틀, ("시각", "작업", "완료/전체", "상태"), (180, 220, 100, 240), 가운데=("완료/전체",))
        표틀.pack(fill="both", expand=True)
        self.표.configure(selectmode="browse")
        self.표.tag_configure("흐림", foreground=아주흐림)
        줄 = 투명(self.틀)
        줄.pack(fill="x", pady=10)
        단추(줄, "↺  되돌리기", self.되돌리기, "강조", width=110).pack(side="left")
        단추(줄, "확인하기", self.확인, width=90).pack(side="left", padx=8)
        결과틀 = 카드(self.틀)
        결과틀.pack(fill="both")
        self.결과 = ctk.CTkTextbox(결과틀, height=150, font=글씨(12), fg_color=카드색, text_color=글색, wrap="word")
        self.결과.pack(fill="both", expand=True, padx=8, pady=8)
        self.결과.insert("end", "고른 정리의 확인 결과가 여기에 보여요.")
        self.채우기()

    def 채우기(self):
        self.표.delete(*self.표.get_children())
        for 번호, 작업, 완료, 전체, 되돌림, 시각 in reversed(movelog.실행요약()):
            되돌림행 = 작업.startswith("되돌림")
            상태 = "되돌림 완료" if 되돌림 else ("(되돌린 기록)" if 되돌림행 else "적용 중 · 되돌릴 수 있어요")
            self.표.insert("", "end", iid=번호, values=(시각, 작업, f"{완료}/{전체}", 상태),
                          tags=("흐림",) if 되돌림 or 되돌림행 else ())

    def 고른것(self):
        s = self.표.selection()
        if not s:
            messagebox.showinfo("칼퇴비서", "목록에서 하나를 고르세요.")
            return None
        작업 = self.표.item(s[0], "values")[1]
        if 작업.startswith("되돌림"):
            messagebox.showinfo("칼퇴비서", "되돌린 기록은 고를 수 없어요. 원래 실행을 골라 주세요.")
            return None
        return s[0]

    def 보여주기(self, 확인, 앞글=""):
        글 = 앞글 + (f"[확인] {'되돌린 상태' if 확인['되돌림'] else 확인['작업'] + ' 상태'} · 항목 {확인['전체']}개\n")
        for k, n in sorted(확인["분류별"].items()):
            글 += f"   📁 {k}: {n}개\n"
        글 += "✅ 모든 항목이 기록과 일치해요 (위치와 내용 지문 모두 확인).\n" if not 확인["문제"] else \
            f"⚠ 문제 {len(확인['문제'])}건\n" + "\n".join(f"  - {x}" for x in 확인["문제"][:30])
        self.결과.delete("1.0", "end")
        self.결과.insert("end", 글)

    def 확인(self):
        번호 = self.고른것()
        if 번호:
            일하기(self, lambda: movelog.확인하기(번호), self.보여주기)

    def 되돌리기(self):
        번호 = self.고른것()
        if not 번호 or not messagebox.askyesno("칼퇴비서", "이 정리를 되돌릴까요?\n파일이 원래 이름·원래 자리로 돌아가요."):
            return
        self.앱.바쁨 = True

        def 끝(r):
            self.앱.바쁨 = False
            앞 = f"되돌림 {r['성공']}개, 건너뜀·실패 {len(r['건너뜀'])}개\n" + "".join(f"  - {x}\n" for x in r["건너뜀"][:20])
            self.보여주기(r["확인"], 앞 + "\n")
            self.채우기()
            self.앱.상태알림(f"되돌리기 완료 {r['성공']}개")

        def 실패(e):
            self.앱.바쁨 = False
            오류보이기(e)
        일하기(self, lambda: movelog.되돌리기(번호, 묻지않기=True), 끝, 실패)


# ═══════════════════════ 원래 위치 찾기 ═══════════════════════
class 찾기페이지(페이지):
    메뉴 = "위치 찾기"

    def __init__(self, 앱):
        super().__init__(앱, "원래 위치 찾기", "정리하기 전 파일 이름(일부만 써도 돼요)을 넣으면 지금 어디 있는지 찾아요. 줄을 두 번 누르면 그 위치가 열려요.")
        줄 = 투명(self.틀)
        줄.pack(fill="x", pady=(0, 12))
        self.검색 = tk.StringVar()
        칸 = 입력칸(줄, self.검색, height=40, placeholder_text="예: 사업계획 최종")
        칸.pack(side="left", fill="x", expand=True)
        칸.bind("<Return>", lambda e: self.찾기())
        칸.after(100, 칸.focus_set)
        단추(줄, "⌕  찾기", self.찾기, "강조", width=90, height=40).pack(side="left", padx=(8, 0))
        표틀, self.표 = 표만들기(self.틀, ("원래 이름", "지금 위치", "상태", "정리한 때"), (220, 430, 190, 130))
        표틀.pack(fill="both", expand=True)
        self.표.bind("<Double-1>", lambda e: [파일위치열기(self.표.item(i, "values")[1]) for i in self.표.selection()])

    def 찾기(self):
        self.표.delete(*self.표.get_children())
        결과 = movelog.위치찾기(self.검색.get())
        for x in 결과:
            self.표.insert("", "end", values=(x["원래 이름"], x["지금 위치"], x["상태"], x["시각"]))
        if not 결과:
            messagebox.showinfo("칼퇴비서", "기록에서 찾지 못했어요.")


# ═══════════════════════ 기록 · 폴더지도(인수인계) ═══════════════════════
class 기록페이지(페이지):
    메뉴 = "기록 · 폴더지도(인수인계)"

    def __init__(self, 앱):
        super().__init__(앱, "기록 · 폴더지도(인수인계)", "옮기고 바꾼 모든 내용은 엑셀 기록지에 남아요. 자리를 옮길 때는 폴더지도(인수인계)를 만들어 두세요.")
        for 아이콘, 제목, 설명, 단추들 in (
                ("", "기록지", "언제, 어떤 파일을, 어디서 어디로 옮기고 이름을 어떻게 바꿨는지 모두 엑셀 한 장에 남아요.",
                 (("기록지 열기", self.기록지열기, "강조"), ("기록 폴더 열기", self.기록폴더, "보통"))),
                ("", "폴더지도(인수인계)", "폴더 안의 모든 파일을 폴더·분류·최신본·최근 수정 여부와 함께 엑셀 한 장으로 만들어요.",
                 (("폴더지도 만들기", self.인수인계, "강조"),))):
            c = 카드(self.틀)
            c.pack(fill="x", pady=(0, 12))
            아이콘제목(c, 아이콘, 제목, 15, 카드색).pack(anchor="w", padx=20, pady=(16, 0))
            설명글(c, 설명, 820, 13).pack(anchor="w", padx=20)
            줄 = 투명(c)
            줄.configure(fg_color=카드색)
            줄.pack(fill="x", padx=20, pady=(10, 16))
            for 글, 명령, 종류 in 단추들:
                단추(줄, 글, 명령, 종류, width=110).pack(side="left", padx=(0, 8))
        설명글(self.틀, f"설정·기록 위치: {settings.데이터폴더}").pack(anchor="w", pady=(4, 0))

    def 기록지열기(self):
        movelog.엑셀기록지만들기()
        if movelog.기록지.exists():
            열기(movelog.기록지)
        else:
            messagebox.showinfo("칼퇴비서", "아직 기록이 없어요. 정리를 한 번 하면 생겨요.")

    def 기록폴더(self):
        settings.데이터폴더.mkdir(parents=True, exist_ok=True)
        폴더열기(settings.데이터폴더)

    def 인수인계(self):
        폴더 = filedialog.askdirectory(title="폴더지도를 만들 폴더 고르기", initialdir=self.앱.설정["보낼폴더"])
        if not 폴더:
            return
        저장 = filedialog.asksaveasfilename(title="폴더지도 저장 위치", defaultextension=".xlsx",
                                          initialfile=f"폴더지도(인수인계)_{datetime.now():%y%m%d}.xlsx",
                                          initialdir=str(settings.문서), filetypes=[("엑셀 파일", "*.xlsx")])
        if not 저장:
            return
        self.앱.상태.set("폴더지도(인수인계)를 만드는 중…")
        앱 = self.앱

        def 끝(n):
            앱.상태알림(f"폴더지도(인수인계)를 만들었어요 (파일 {n}개)")
            if messagebox.askyesno("칼퇴비서", f"파일 {n}개의 폴더지도(인수인계)를 만들었어요.\n{저장}\n\n지금 열까요?"):
                열기(저장)
        일하기(앱, lambda: handover.인수인계목록(폴더, 저장), 끝)


# ═══════════════════════ 설정하기 › 폴더 구분 ═══════════════════════
class 폴더페이지(페이지):
    메뉴 = "폴더 구분"

    def __init__(self, 앱):
        super().__init__(앱, "폴더 구분", "어디의 파일을 정리해서, 정리한 파일을 어디에 둘지 정해요.")
        s = 앱.설정
        c = 카드(self.틀)
        c.pack(fill="x")
        글자(c, "정리할 곳", 15, True).pack(anchor="w", padx=20, pady=(16, 0))
        설명글(c, "여러 개 넣을 수 있어요.").pack(anchor="w", padx=20)
        self.목록 = tk.Listbox(c, height=5, font=(글꼴, 11), relief="flat", bd=0, highlightthickness=1,
                             highlightbackground=테두리, highlightcolor=강조, selectbackground=강조연,
                             selectforeground=글색, fg=글색, activestyle="none")
        self.목록.pack(fill="x", padx=20, pady=(8, 8))
        for p in s["정리할폴더"]:
            self.목록.insert("end", p)
        줄 = 투명(c)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", padx=20)
        단추(줄, "+ 폴더 추가", self.추가, width=90).pack(side="left")
        단추(줄, "+ 바탕 화면", lambda: self.넣기(settings.바탕화면), width=90).pack(side="left", padx=6)
        단추(줄, "+ 다운로드", lambda: self.넣기(settings.다운로드), width=90).pack(side="left")
        단추(줄, "− 고른 폴더 빼기", self.빼기, "조용", width=110).pack(side="left", padx=6)
        self.하위 = tk.BooleanVar(value=s["하위폴더포함"])
        체크(c, "하위 폴더 안의 파일까지 정리하기", self.하위).pack(anchor="w", padx=20, pady=(14, 0))
        설명글(c, "끄면 폴더 '바로 안'의 파일만 정리해요 (바탕 화면에 권장). 켜면 이미 정리해 둔 하위 폴더의 파일도 새 규칙으로 옮겨져요. "
                 "정리한 곳 안과 ☆·진행중 폴더는 건드리지 않아요.", 800).pack(anchor="w", padx=48, pady=(0, 16))

        c = 카드(self.틀)
        c.pack(fill="x", pady=(12, 0))
        글자(c, "정리한 곳", 15, True).pack(anchor="w", padx=20, pady=(16, 0))
        설명글(c, "정리한 파일이 들어갈 폴더예요. '내 기존 폴더에 맞춰 넣기'를 쓰려면 평소 쓰던 업무 폴더로 정하세요.", 800).pack(anchor="w", padx=20)
        줄 = 투명(c)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", padx=20, pady=(8, 16))
        self.보낼 = tk.StringVar(value=s["보낼폴더"])
        입력칸(줄, self.보낼).pack(side="left", fill="x", expand=True)
        단추(줄, "찾아보기", self.보낼고르기, width=80, height=36).pack(side="left", padx=(8, 0))

        단추(self.틀, "저장", self.저장, "강조", width=100, height=38).pack(side="right", pady=14)

    def 넣기(self, p):
        if str(p) not in self.목록.get(0, "end"):
            self.목록.insert("end", str(p))

    def 추가(self):
        p = filedialog.askdirectory(title="정리할 폴더 고르기")
        if p:
            self.넣기(Path(p))

    def 빼기(self):
        for i in reversed(self.목록.curselection()):
            self.목록.delete(i)

    def 보낼고르기(self):
        p = filedialog.askdirectory(title="정리한 파일을 둘 폴더 고르기")
        if p:
            self.보낼.set(str(Path(p)))

    def 저장(self):
        self.앱.설정["정리할폴더"] = list(self.목록.get(0, "end"))
        self.앱.설정["보낼폴더"] = self.보낼.get().strip()
        self.앱.설정["하위폴더포함"] = self.하위.get()
        self.앱.저장하기("폴더 설정을 저장했어요")


# ═══════════════════════ 설정하기 › 파일 이름 규칙 ═══════════════════════
class 이름규칙페이지(페이지):
    메뉴 = "파일 이름 규칙"

    def __init__(self, 앱):
        super().__init__(앱, "파일 이름 규칙", "정리한 파일에 붙일 새 이름의 모양을 정해요.")
        s = 앱.설정
        self.형식 = tk.StringVar(value=s["이름형식"])
        self.자릿수 = tk.IntVar(value=s["날짜자릿수"])
        self.버전 = tk.StringVar(value=s["버전표기"])
        self.기존 = tk.BooleanVar(value=s["기존이름붙이기"])
        self.그대로 = tk.BooleanVar(value=s["날짜로시작하면그대로"])

        # 예시를 맨 위에
        보기 = ctk.CTkFrame(self.틀, fg_color=강조연, corner_radius=12)
        보기.pack(fill="x")
        글자(보기, "이렇게 바뀌어요", 12, 색=강조, height=18).pack(anchor="w", padx=20, pady=(14, 0))
        self.예시 = tk.StringVar()
        글자(보기, textvariable=self.예시, 크기=17, 굵게=True, 색=강조진, height=30).pack(anchor="w", padx=20)
        설명글(보기, "예시 파일: 11월 17일 작성 · 내용 '사업계획' · 2번째 버전 · 요청처 ○○의원실 · 기한 11.25 · 원래 이름 '사업계획 최종'",
             860, 11).pack(anchor="w", padx=20, pady=(0, 14))

        c = 카드(self.틀)
        c.pack(fill="x", pady=(12, 0))
        글자(c, "이름 형식", 15, True).pack(anchor="w", padx=20, pady=(16, 0))
        설명글(c, "골라도 되고 직접 써도 돼요. 쓸 수 있는 칸: {날짜} {내용} {버전} {요청처} {기한} — 내용이 없는 칸은 저절로 빠져요.", 820).pack(anchor="w", padx=20)
        고르기칸(c, self.형식, settings.이름형식목록, width=520).pack(anchor="w", padx=20, pady=(8, 0))

        줄 = 투명(c)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", padx=20, pady=(16, 0))
        글자(줄, "날짜", 13, True, width=70, anchor="w").pack(side="left")
        라디오(줄, "6자리 (261117)", self.자릿수, 6).pack(side="left")
        라디오(줄, "8자리 (20261117)", self.자릿수, 8).pack(side="left", padx=(10, 0))
        줄 = 투명(c)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", padx=20, pady=(10, 0))
        글자(줄, "버전 표기", 13, True, width=70, anchor="w").pack(side="left")
        고르기칸(줄, self.버전, settings.버전표기목록, 읽기만=True, width=100).pack(side="left")

        체크(c, "새 이름 뒤에 원래 이름 붙이기  (검색할 때 옛 이름으로도 찾을 수 있어요)", self.기존).pack(anchor="w", padx=20, pady=(16, 0))
        체크(c, "이미 날짜로 시작하는 이름(예: 260310_상임위 모니터링_1)은 바꾸지 않기", self.그대로).pack(anchor="w", padx=20, pady=(10, 18))

        for v in (self.형식, self.자릿수, self.버전, self.기존, self.그대로):
            v.trace_add("write", lambda *a: self.예시갱신())
        self.예시갱신()
        단추(self.틀, "저장", self.저장, "강조", width=100, height=38).pack(side="right", pady=14)

    def 값들(self):
        return {"이름형식": self.형식.get().strip() or "{날짜}_{내용}_{버전}", "날짜자릿수": self.자릿수.get(),
                "버전표기": self.버전.get(), "기존이름붙이기": self.기존.get(), "날짜로시작하면그대로": self.그대로.get()}

    def 예시갱신(self):
        원래 = organize.설정
        organize.설정 = {**copy.deepcopy(self.앱.설정), **self.값들()}
        try:
            self.예시.set(organize.이름만들기(datetime(2026, 11, 17), "사업계획", 2, "사업계획 최종",
                                          "○○의원실", "(~11.25)", ".hwp"))
        except Exception as e:
            self.예시.set(f"(형식을 확인해 주세요: {e})")
        finally:
            organize.설정 = 원래

    def 저장(self):
        self.앱.설정.update(self.값들())
        self.앱.저장하기("파일 이름 규칙을 저장했어요")


# ═══════════════════════ 설정하기 › 폴더 구조 옵션 ═══════════════════════
class 구조페이지(페이지):
    메뉴 = "폴더 구조 옵션"

    def __init__(self, 앱):
        super().__init__(앱, "폴더 구조 옵션", "정리한 파일을 어떤 폴더 모양으로 넣을지 정해요.")
        s = 앱.설정
        self.방식 = tk.StringVar(value=s["분류방식"])
        self.깊이 = tk.StringVar(value=f"{s['분류깊이']}단계")
        위치이름 = {v: k for k, v in settings.연도위치목록}
        self.연도위치 = tk.StringVar(value=위치이름.get(s["연도위치"], "2단계 뒤"))
        self.번호 = tk.BooleanVar(value=s["번호붙이기"])
        self.연도 = tk.StringVar(value=s["연도표기"])
        self.이전 = tk.BooleanVar(value=s["이전버전따로"])
        self.기존연도 = tk.BooleanVar(value=s["기존폴더_연도폴더"])

        보기 = ctk.CTkFrame(self.틀, fg_color=강조연, corner_radius=12)
        보기.pack(fill="x")
        글자(보기, "이렇게 들어가요", 12, 색=강조, height=18).pack(anchor="w", padx=20, pady=(14, 0))
        self.예시 = tk.StringVar()
        글자(보기, textvariable=self.예시, 크기=17, 굵게=True, 색=강조진, height=30).pack(anchor="w", padx=20, pady=(0, 14))

        c = 카드(self.틀)
        c.pack(fill="x", pady=(12, 0))
        글자(c, "분류 방식", 15, True).pack(anchor="w", padx=20, pady=(16, 6))
        라디오(c, "분류 폴더를 새로 만들어 넣기  ('폴더 구조 편집'의 폴더 모양대로)", self.방식, "기본분류").pack(anchor="w", padx=20)
        라디오(c, "내가 쓰던 기존 폴더에 맞춰 넣기", self.방식, "기존폴더").pack(anchor="w", padx=20, pady=(10, 0))
        설명글(c, "정리한 곳 안의 폴더 이름과 그 안 파일들을 읽고 가장 비슷한 곳에 넣어요.").pack(anchor="w", padx=48)
        줄 = 투명(c)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", padx=48, pady=(4, 16))
        단추(줄, "기존 폴더 읽어 보기", self.읽어보기, width=130, height=30).pack(side="left")
        체크(줄, "그 안에도 연도 폴더 만들기", self.기존연도).pack(side="left", padx=14)

        c = 카드(self.틀)
        c.pack(fill="x", pady=(12, 0))
        글자(c, "새로 만들어 넣을 때의 폴더 구조", 15, True).pack(anchor="w", padx=20, pady=(16, 0))
        폴더트리 = s.get("분류틀") != "예전"
        설명글(c, "분류는 최대 5단계까지 내려가요 (예: "
                 + ("04_법령 › 2026년 › 01_00법 개정안_의안번호 › 04_상임위" if 폴더트리 else
                    "국회 › 국정감사 › 서면질의 › 답변서 › 최종제출본")
                 + (". 연도 폴더는 단계로 세지 않아요). " if 폴더트리 else "). ") +
                 "맞는 단어가 없는 단계는 만들지 않아요. 단계별 분류와 단어는 '폴더 구조 편집'에서 바꿀 수 있어요.", 820).pack(anchor="w", padx=20)
        줄 = 투명(c)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", padx=20, pady=(10, 0))
        글자(줄, "분류 단계", 13, True).pack(side="left", padx=(0, 8))
        고르기칸(줄, self.깊이, [f"{n}단계" for n in range(1, settings.최대깊이 + 1)], 읽기만=True, width=100).pack(side="left")
        글자(줄, "연도 폴더", 13, True).pack(side="left", padx=(20, 8))
        고르기칸(줄, self.연도위치, [k for k, _ in settings.연도위치목록], 읽기만=True, width=190).pack(side="left")
        글자(줄, "연도 표기", 13, True).pack(side="left", padx=(20, 8))
        고르기칸(줄, self.연도, settings.연도표기목록, 읽기만=True, width=100).pack(side="left")
        체크(c, "폴더 이름 앞에 단계 번호 붙이기  (06_국회 › 04_국정감사 › 01_요구자료 처럼 · 이름에 번호가 없는 폴더에만 붙여요)"
             if 폴더트리 else "폴더 이름 앞에 단계 번호 붙이기  (1.국회 › 1.1.국정감사 › 1.1.1.서면질의 …)",
             self.번호).pack(anchor="w", padx=20, pady=(14, 0))
        체크(c, "이전 버전(v번호가 더 작은 파일)은 '이전버전' 폴더에 따로 넣기 — 최종본만 눈에 띄게", self.이전).pack(anchor="w", padx=20, pady=(10, 0))
        줄 = 투명(c)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", padx=20, pady=(12, 18))
        단추(줄, "빈 폴더 미리 만들기", self.빈폴더만들기, width=150, height=30).pack(side="left")
        설명글(줄, "폴더 구조 편집의 폴더(올해 연도 폴더 포함)를 정리한 곳에 빈 폴더로 만들어 둬요. 있는 폴더는 건드리지 않아요.", 600).pack(side="left", padx=12)

        for v in (self.방식, self.깊이, self.연도위치, self.번호, self.연도, self.이전, self.기존연도):
            v.trace_add("write", lambda *a: self.예시갱신())
        self.예시갱신()
        단추(self.틀, "저장", self.저장, "강조", width=100, height=38).pack(side="right", pady=14)

    def 값들(self):
        """화면의 선택 → 설정 값.  고르기칸은 값을 바꾸는 순간 잠깐 빈칸이 되므로, 빈칸·이상한 값이면 저장된 값을 써요."""
        s = self.앱.설정
        깊이 = self.깊이.get()
        연도표기 = self.연도.get()
        return {"분류방식": self.방식.get() or s["분류방식"],
                "분류깊이": int(깊이[0]) if 깊이[:1].isdigit() else s["분류깊이"],
                "연도위치": dict(settings.연도위치목록).get(self.연도위치.get(), s["연도위치"]),
                "번호붙이기": self.번호.get(),
                "연도표기": 연도표기 if 연도표기 in settings.연도표기목록 else s["연도표기"],
                "이전버전따로": self.이전.get(), "기존폴더_연도폴더": self.기존연도.get()}

    def 예시갱신(self):
        """'폴더 구조 편집'의 첫 갈래(국회)를 따라 내려가며 실제로 만들어질 폴더 이름을 보여 줘요."""
        v = self.값들()
        연 = v["연도표기"]
        if v["분류방식"] == "기존폴더":
            부분 = ["(가장 비슷한 기존 폴더)"] + ([연] if v["기존폴더_연도폴더"] else [])
        else:
            s = dict(self.앱.설정, **v)
            c = settings.분류찾기(s, "국회") or next((c for c in s["분류"] if c["하위"] and not c.get("특수")), None)
            부분 = []
            if c:
                번호 = [organize.대분류번호(c["id"], s)]
                부분.append(organize.분류폴더이름(c["id"], s))
                노드, 단계, 연도들 = c, 1, []
                while 단계 < v["분류깊이"]:
                    하위 = [h for h in 노드["하위"] if not h.get("연도없음")]
                    연도 = (next((h for h in 하위 if organize.연도노드인가(h) and h["연도폴더"] == 0), None)
                            or next((h for h in 하위 if organize.연도노드인가(h)), None))
                    if 연도 is not None:              # 연도 폴더 (단계로 세지 않아요)
                        if v["연도위치"] >= 0:
                            y = 2026 + 연도["연도폴더"]          # 예시는 2026년 문서 기준
                            부분.append({"2026년": f"{y}년", "26년": f"{y % 100:02d}년"}.get(연, str(y)))
                        연도들.append(연도)
                        노드 = 연도
                        continue
                    다음 = next((h for h in 하위 if h["하위"]), None) or (하위[0] if 하위 else None)
                    if 다음 is None:
                        break
                    번호.append(str(노드["하위"].index(다음) + 1))
                    부분.append(organize.표시이름(".".join(번호), 다음["폴더이름"], s))
                    노드, 단계 = 다음, 단계 + 1
                if not 연도들 and v["연도위치"] >= 0 and c.get("연도", True) is not False:
                    부분.insert(min(v["연도위치"], len(부분)), 연)
                부분 = list(c.get("상위", [])) + 부분
            부분 = 부분 or ["국회"]
        self.예시.set("정리한 곳  ›  " + "  ›  ".join(부분) + ("  ›  이전버전" if v["이전버전따로"] else "") + "  ›  파일")

    def 읽어보기(self):
        학습 = organize.폴더학습(Path(self.앱.설정["보낼폴더"]))
        이름들 = ["\\".join(h["rel"]) for h in 학습["후보"]]
        if not 이름들:
            messagebox.showinfo("칼퇴비서", f"정리한 곳에 하위 폴더가 없어요:\n{self.앱.설정['보낼폴더']}")
        else:
            messagebox.showinfo("칼퇴비서", f"폴더 {len(이름들)}개를 읽었어요:\n\n" + "\n".join(이름들[:40]) +
                                ("\n…" if len(이름들) > 40 else ""))

    def 저장(self):
        self.앱.설정.update(self.값들())
        self.앱.저장하기("폴더 구조 옵션을 저장했어요")

    def 빈폴더만들기(self):
        self.저장()
        organize.설정다시읽기()
        목록 = organize.빈폴더트리()
        루트 = self.앱.설정["보낼폴더"]
        보기 = "\n".join("\\".join(x) for x in 목록[:25]) + ("\n…" if len(목록) > 25 else "")
        if not messagebox.askyesno("칼퇴비서", f"정리한 곳에 빈 폴더 {len(목록)}개를 만들까요? (이미 있는 폴더는 그대로예요)\n{루트}\n\n{보기}"):
            return
        try:
            새, 있던 = organize.빈폴더트리만들기(루트)
        except OSError as e:
            messagebox.showwarning("칼퇴비서", f"폴더를 만들지 못했어요:\n{e}")
            return
        messagebox.showinfo("칼퇴비서", f"빈 폴더 {새}개를 만들었어요." + (f" ({있던}개는 이미 있었어요)" if 있던 else ""))
        열기(Path(루트))


# ═══════════════════════ 설정하기 › 폴더 구조 편집 (계속 적용) ═══════════════════════
class 분류편집페이지(페이지):
    메뉴 = "폴더 구조 편집"
    찾는곳 = {1: "내용 전체에서 단어가 나온 횟수를 세어 가장 많은 분류로 가요.",
              2: "제목(파일 이름·첫 3줄)에서 먼저 찾고, 없으면 본문 전체에서 찾아요.",
              3: "제목(파일 이름·첫 3줄)에서만 찾아요."}

    def __init__(self, 앱):
        self.정렬 = not 앱.설정.get("번호붙이기")      # 폴더트리처럼 이름에 번호가 있으면 이름 순서대로 보여 줘요
        super().__init__(앱, "폴더 구조 편집",
                         "분류는 5단계까지 둘 수 있어요. 폴더는 이름 앞 번호 순서대로, 정리한 곳에 생기는 모양 그대로 보여요. "
                         "같은 단계에서 어느 분류부터 맞춰 볼지는 '먼저 / 나중에 맞춰 보기'로 정해요." if self.정렬 else
                         "분류는 5단계까지 둘 수 있어요. 같은 단계에서는 위에 있는 분류부터 맞춰 보고, 번호도 이 순서대로 붙어요.")
        if 앱.설정.get("분류틀") == "예전":           # 예전 분류를 쓰는 분: 폴더트리_v4 와 다르다는 걸 바로 알 수 있게
            알림 = ctk.CTkFrame(self.틀, fg_color=강조연, corner_radius=12)
            알림.pack(fill="x", pady=(0, 10))
            단추(알림, "폴더트리_v4로 바꾸기", self.폴더트리로, "강조", width=170).pack(side="right", padx=16)
            설명글(알림, "지금은 버전3까지 쓰던 '예전 분류'(국회 · 예산·결산 · 업무보고 …)를 쓰고 있어서 폴더트리_v4와 모양이 달라요. "
                       "폴더트리_v4(01_업무허브 · 02_사업1 · 04_법령 · 05_재정 · 06_국회 … 10_보관)로 바꾸려면 오른쪽 단추를 누르세요. "
                       "지금 설정은 백업해 둬요.", 600).pack(side="left", padx=16, pady=10)
        본 = 투명(self.틀)
        본.pack(fill="both", expand=True)
        오른 = 카드(본, width=340)
        오른.pack(side="right", fill="y", padx=(12, 0))
        오른.pack_propagate(False)
        표틀, self.표 = 표만들기(본, ("폴더 이름  (번호는 순서대로 저절로 붙어요)", "이 단어가 있으면 이 폴더로"), (320, 360), 트리=True)
        표틀.pack(side="left", fill="both", expand=True)
        self.표.configure(selectmode="browse")
        self.표.bind("<<TreeviewSelect>>", lambda e: self.골랐을때())

        # 창이 낮아도 아래 단추까지 닿게 오른쪽 칸은 굴려 볼 수 있어요
        안 = ctk.CTkScrollableFrame(오른, fg_color=카드색, scrollbar_button_color=테두리, corner_radius=0)
        안.pack(fill="both", expand=True, padx=(18, 4), pady=12)
        self.위치글 = 글자(안, "왼쪽에서 분류를 고르세요.", 12, 색=강조, justify="left", anchor="w", wraplength=280)
        self.위치글.pack(fill="x")
        글자(안, "폴더 이름", 13, True, height=22).pack(anchor="w", pady=(8, 0))
        self.이름 = tk.StringVar()
        입력칸(안, self.이름).pack(fill="x", pady=(4, 0))
        글자(안, "분류 단어 (쉼표로 구분)", 13, True, height=22).pack(anchor="w", pady=(10, 0))
        self.단어 = ctk.CTkTextbox(안, height=76, font=글씨(13), fg_color=카드색, border_color=테두리, border_width=1,
                                 corner_radius=8, text_color=글색, wrap="word")
        self.단어.pack(fill="x", pady=(4, 0))
        self.디스크도 = tk.BooleanVar(value=True)
        체크(안, "정리한 곳의 같은 폴더 이름도 함께 바꾸기\n(기록되고 되돌릴 수 있어요)", self.디스크도).pack(anchor="w", pady=(8, 0))
        단추(안, "✔  적용", self.적용, "강조", height=36).pack(fill="x", pady=(10, 0))
        ctk.CTkFrame(안, height=1, fg_color=테두리).pack(fill="x", pady=12)
        줄 = 투명(안)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", pady=2)
        단추(줄, "↑  먼저 맞춰 보기" if self.정렬 else "↑  위로", lambda: self.옮기기(-1), width=145).pack(side="left")
        단추(줄, "↓  나중에 맞춰 보기" if self.정렬 else "↓  아래로", lambda: self.옮기기(1), width=145).pack(side="right")
        단추(안, "+ 대분류 추가", self.대분류추가).pack(fill="x", pady=2)
        단추(안, "+ 하위 분류 추가 (고른 분류 안에)", self.하위추가).pack(fill="x", pady=2)
        단추(안, "− 고른 분류 지우기", self.지우기).pack(fill="x", pady=2)
        단추(안, "기본 분류로 되돌리기 (폴더트리 / 예전)", self.기본값, "조용").pack(fill="x", pady=(8, 0))
        self.채우기()

    # ── 표 채우기 ──
    def 모든항목(self, 부모=""):
        for i in self.표.get_children(부모):
            yield i
            yield from self.모든항목(i)

    def 채우기(self, 고를=None):
        """정리한 곳에 생기는 폴더 모양 그대로 보여 줘요. 상위 폴더가 같은 분류(70_부서공통 › 01_업무보고 …)는
        그 폴더 안에 묶고, 특별 분류(양식·기타·보관기간 지난 자료)도 만들어지는 폴더 안에 넣어요."""
        열린 = {i for i in self.모든항목() if self.표.item(i, "open")}
        self.표.delete(*self.표.get_children())
        s = self.앱.설정
        self.경로iid = {}                    # (폴더 이름, …) → 표의 줄
        self.얹힘 = {}                       # 표의 줄 → 그 폴더로 들어가는 다른 분류 id 들 (예: 01_사업계획 ← '계획')
        특별 = [c for c in s["분류"] if c["id"] not in settings.확인필요종류 and c.get("특수")]
        보통 = [c for c in s["분류"] if c["id"] not in settings.확인필요종류 and not c.get("특수")]
        if self.정렬:
            보통.sort(key=lambda c: organize.상위폴더(c["id"], s) + [c["폴더이름"]])
        for c in 보통 + 특별:
            위 = organize.상위폴더(c["id"], s)
            if self.얹기(tuple(위 + [c["폴더이름"]]), c):
                continue
            부모 = self.부모찾기(위, 열린)
            iid = f"c|{c['id']}"
            이름 = organize.분류폴더이름(c["id"], s)
            단어 = "(특별 분류)" if c.get("특수") else ", ".join(c["단어"])
            self.표.insert(부모, self.자리(부모, 이름), iid=iid, text=이름, values=(단어,), open=iid in 열린)
            self.경로iid.setdefault(tuple(위 + [c["폴더이름"]]), iid)
            self.하위넣기(iid, c["id"], c, [], organize.대분류번호(c["id"], s), 열린, tuple(위 + [c["폴더이름"]]))
        확인 = s["확인필요폴더이름"]
        self.표.insert("", self.자리("", 확인), iid="r|", text=확인, values=("(분류하지 않고 확인이 필요한 파일)",), open=True)
        for id in settings.확인필요종류:
            c = settings.분류찾기(s, id)
            위 = organize.상위폴더(id, s)
            if 위 and self.얹기(tuple(위 + [c["폴더이름"]]), c):
                continue
            부모 = self.부모찾기(위, 열린) if 위 else "r|"
            self.표.insert(부모, self.자리(부모, c["폴더이름"]), iid=f"c|{id}", text=c["폴더이름"],
                          values=("(특별 분류 · 자동으로 분류하지 않는 파일)",))
        for iid, ids in self.얹힘.items():       # 합친 줄에는 어떤 내용의 파일이 함께 오는지 보여 줘요
            덧 = "  ＋ " + ", ".join(f"'{x}' 파일" for x in ids)
            self.표.item(iid, values=(self.표.item(iid, "values")[0] + 덧,))
        if 고를 and self.표.exists(고를):
            self.표.see(고를)
            self.표.selection_set(고를)

    def 얹기(self, 키, c):
        """이 분류의 폴더가 이미 표에 있는 폴더(다른 분류 안의 폴더)와 같으면 그 줄에 합쳐요. 합쳤으면 True."""
        iid = self.경로iid.get(키)
        if not iid or c["하위"]:
            return False
        self.얹힘.setdefault(iid, []).append(c["id"])
        return True

    def 얹힌분류(self, iid):
        """그 줄로 들어가는 다른 분류들 (특별 분류는 단어가 없어서 빼요)"""
        return [settings.분류찾기(self.앱.설정, x) for x in self.얹힘.get(iid, [])]

    def 자리(self, 부모, 이름):
        """이름 순서대로 끼워 넣을 자리 (폴더트리) / 맨 뒤 (예전 분류)"""
        if not self.정렬:
            return "end"
        for k, i in enumerate(self.표.get_children(부모)):
            if self.표.item(i, "text") > 이름:
                return k
        return "end"

    def 부모찾기(self, 위, 열린):
        """상위 폴더 경로에 맞는 줄. 그 폴더가 분류가 아니면 묶음 줄(g|…)을 만들어요."""
        부모 = ""
        for k in range(len(위)):
            키 = tuple(위[:k + 1])
            if 키 not in self.경로iid:
                iid = "g|" + "/".join(키)
                self.표.insert(부모, self.자리(부모, 위[k]), iid=iid, text=위[k],
                              values=("(여러 분류를 묶는 폴더)",), open=iid in 열린)
                self.경로iid[키] = iid
            부모 = self.경로iid[키]
        return 부모

    @staticmethod
    def 연도표시(노드):
        """연도 폴더 줄에 보일 이름: '2026년 (올해)'"""
        차 = 노드["연도폴더"]
        return f"{organize.연도글(datetime.now(), 차)} ({settings._연도이름.get(차, f'{차:+d}년')})"

    def 하위넣기(self, 부모iid, id, 노드, 인덱스, 번호, 열린, 경로=()):
        for i, h in enumerate(노드["하위"]):
            idx = 인덱스 + [i]
            iid = "n|" + id + "|" + "|".join(map(str, idx))
            if organize.연도노드인가(h):        # 연도 폴더: 문서 날짜로 이름이 정해지고, 단계·번호로 세지 않아요
                이름 = self.연도표시(h)
                self.표.insert(부모iid, self.자리(부모iid, 이름), iid=iid, text=이름,
                              values=("(연도 폴더 · 이름은 문서 날짜로 정해져요)",), open=iid in 열린)
                self.하위넣기(iid, id, h, idx, 번호, 열린, 경로)
                continue
            n = f"{번호}.{i + 1}"
            이름 = organize.표시이름(n, h["폴더이름"], self.앱.설정)
            self.표.insert(부모iid, self.자리(부모iid, 이름), iid=iid, text=이름,
                          values=(", ".join(h["단어"]),), open=iid in 열린)
            self.경로iid.setdefault(경로 + (h["폴더이름"],), iid)
            self.하위넣기(iid, id, h, idx, n, 열린, 경로 + (h["폴더이름"],))

    def 폴더경로(self, id, 인덱스):
        """분류 id·하위 순번 → 번호 없는 폴더 이름들 (상위 폴더부터)"""
        c = settings.분류찾기(self.앱.설정, id)
        경로 = organize.상위폴더(id, self.앱.설정) + [c["폴더이름"]]
        for i in 인덱스:
            c = c["하위"][i]
            if not organize.연도노드인가(c):          # 연도 폴더는 상위 폴더 이름에 넣지 않아요
                경로.append(c["폴더이름"])
        return 경로

    def 단계수(self, id, 인덱스):
        """연도 폴더를 빼고 센 단계 (대분류 = 1)"""
        c, 단계 = settings.분류찾기(self.앱.설정, id), 1
        for i in 인덱스:
            c = c["하위"][i]
            단계 += 0 if organize.연도노드인가(c) else 1
        return 단계

    def 짝노드들(self, id, 인덱스):
        """연도 폴더 안의 폴더면, 같은 부모의 다른 연도 폴더(올해 ↔ 내년)에서 같은 자리의 폴더들.
        폴더트리_v4 처럼 해마다 같은 폴더를 두므로, 이름·단어·하위 분류를 함께 고쳐요."""
        c, 연도칸 = settings.분류찾기(self.앱.설정, id), None
        for k, i in enumerate(인덱스):
            if organize.연도노드인가(c["하위"][i]):
                연도칸 = k
            c = c["하위"][i]
        if 연도칸 is None or 연도칸 == len(인덱스) - 1:
            return []
        부모 = self.노드(id, 인덱스[:연도칸])
        이름길 = []
        c = 부모["하위"][인덱스[연도칸]]
        for i in 인덱스[연도칸 + 1:]:
            c = c["하위"][i]
            이름길.append(c["폴더이름"])
        결과 = []
        for k, 연도 in enumerate(부모["하위"]):
            if k == 인덱스[연도칸] or not organize.연도노드인가(연도):
                continue
            x = 연도
            for 이름 in 이름길:
                x = next((h for h in x["하위"] if h["폴더이름"] == 이름), None)
                if x is None:
                    break
            if x is not None:
                결과.append(x)
        return 결과

    def 상위바꾸기(self, 옛, 새):
        """폴더 경로 옛 → 새 로 이름이 바뀌면, 그 안에 만들어지는 분류(상위 폴더)와
        바로 그 폴더로 들어가는 분류(예: 01_사업계획 ← '계획')도 따라 바꿔요."""
        for c in self.앱.설정["분류"]:
            위 = c.get("상위") or []
            if not 위:
                continue
            전체 = 위 + [c["폴더이름"]]
            if len(전체) >= len(옛) and 전체[:len(옛)] == list(옛):
                새전체 = list(새) + 전체[len(옛):]
                c["상위"], c["폴더이름"] = 새전체[:-1], 새전체[-1]

    def 짝부모(self, id, 인덱스, 짝):
        """짝 노드가 들어 있는 노드"""
        def 찾기(n):
            for h in n.get("하위", []):
                if h is 짝:
                    return n
                r = 찾기(h)
                if r is not None:
                    return r
            return None
        return 찾기(settings.분류찾기(self.앱.설정, id))

    # ── 고른 것 ──
    def 대상(self):
        """→ (종류, 대분류 id, 하위 순번들)  종류: 'c' 대분류 | 'n' 하위 분류 | 'r' 확인필요 폴더 | 'g' 묶음 폴더(id 자리에 경로)"""
        s = self.표.selection()
        if not s:
            return None, None, []
        종류, *나머지 = s[0].split("|")
        if 종류 == "r":
            return "r", None, []
        if 종류 == "g":
            return "g", 나머지[0].split("/"), []
        return 종류, 나머지[0], [int(x) for x in 나머지[1:]]

    def 노드(self, id, 인덱스):
        c = settings.분류찾기(self.앱.설정, id)
        for i in 인덱스:
            c = c["하위"][i]
        return c

    @staticmethod
    def 아이디(id, 인덱스):
        return f"c|{id}" if not 인덱스 else "n|" + id + "|" + "|".join(map(str, 인덱스))

    def 골랐을때(self):
        종류, id, 인덱스 = self.대상()
        self.단어.configure(state="normal")
        self.단어.delete("1.0", "end")
        if 종류 is None:
            return
        if 종류 == "r":
            self.이름.set(self.앱.설정["확인필요폴더이름"])
            self.단어.configure(state="disabled")
            self.위치글.configure(text="자동으로 분류하지 않는 파일이 모이는 폴더예요.")
            return
        if 종류 == "g":
            self.이름.set(id[-1])
            self.단어.configure(state="disabled")
            self.위치글.configure(text="여러 분류를 묶는 폴더예요. 단어는 안에 있는 분류마다 정해요. "
                                     "이름을 바꾸면 안의 분류도 함께 따라가요.")
            return
        노드 = self.노드(id, 인덱스)
        if organize.연도노드인가(노드):
            self.이름.set(self.연도표시(노드))
            self.단어.configure(state="disabled")
            self.위치글.configure(text="연도 폴더예요. 이름은 문서 날짜로 정해져요 (올해 · 지난해 · 내년). "
                                     "'2026년 · 26년 · 2026' 모양은 '폴더 구조 옵션'에서 바꿔요. "
                                     "안에 하위 분류를 넣거나 순서를 바꿀 수 있어요.")
            return
        self.이름.set(노드["폴더이름"])
        self.단어.insert("1.0", ", ".join(노드["단어"]))
        얹힌 = self.얹힌분류(self.아이디(id, 인덱스))
        보통얹힌 = [c for c in 얹힌 if not c.get("특수")]
        for c in 보통얹힌:
            self.단어.insert("end", f"\n[{c['id']}] " + ", ".join(c["단어"]))
        덧글 = ""
        if 얹힌:
            덧글 = ("\n\n이 폴더에는 " + ", ".join(f"'{c['id']}'" for c in 얹힌) + " 파일도 와요."
                  + (" [이름] 줄은 그 분류를 정하는 단어예요. 내용에 이 단어가 가장 많으면 그 분류로 봐요." if 보통얹힌 else ""))
        if 노드.get("특수"):
            self.단어.configure(state="disabled")
            self.위치글.configure(text="특별 분류예요. 이름만 바꿀 수 있어요." + 덧글)
            return
        단계 = self.단계수(id, 인덱스)
        순서 = ""
        if self.정렬 and 인덱스:
            형제 = self.노드(id, 인덱스[:-1])["하위"]
            순서 = f" 같은 단계 {len(형제)}개 중 {인덱스[-1] + 1}번째로 맞춰 봐요."
        if self.짝노드들(id, 인덱스):
            순서 += " 다른 연도 폴더의 같은 폴더도 함께 바뀌어요."
        self.위치글.configure(text=f"{단계}단계 분류 · {self.찾는곳[min(단계, 3)]}{순서}{덧글}")

    # ── 바꾸기 ──
    def 적용(self):
        종류, id, 인덱스 = self.대상()
        if not 종류:
            return
        새 = self.이름.get().strip()
        if not 새 or any(ch in 새 for ch in '\\/:*?"<>|'):
            messagebox.showwarning("칼퇴비서", '폴더 이름이 비었거나 쓸 수 없는 글자(\\ / : * ? " < > |)가 있어요.')
            return
        단어, 얹힌단어 = [], {}
        for 줄 in self.단어.get("1.0", "end").splitlines():
            m = re.match(r"^\s*\[(.+?)\]\s*(.*)$", 줄)
            if m:                                 # [계획] 계획, 방안  → 이 폴더로 들어가는 '계획' 분류의 단어
                얹힌단어[m.group(1).strip()] = [w.strip() for w in m.group(2).split(",") if w.strip()]
            else:
                단어 += [w.strip() for w in 줄.split(",") if w.strip()]
        s = self.앱.설정
        얹힌 = {c["id"]: c for c in self.얹힌분류(self.표.selection()[0]) if not c.get("특수")}
        organize.설정다시읽기()                      # 바꾸기 전 설정으로 디스크 폴더를 찾기
        바꿀것 = []
        if 종류 == "r":
            옛 = s["확인필요폴더이름"]
            if 새 != 옛:
                루트 = Path(s["보낼폴더"])
                if self.디스크도.get() and (루트 / 옛).is_dir():
                    바꿀것.append((루트 / 옛, 루트 / 새))
                s["확인필요폴더이름"] = 새
            고를 = "r|"
        elif 종류 == "g":
            옛경로, 새경로 = id, id[:-1] + [새]
            if 새 != id[-1]:
                루트 = Path(s["보낼폴더"])
                if self.디스크도.get() and 루트.joinpath(*옛경로).is_dir():
                    바꿀것.append((루트.joinpath(*옛경로), 루트.joinpath(*새경로)))
                self.상위바꾸기(옛경로, 새경로)
            고를 = "g|" + "/".join(새경로)
        else:
            노드 = self.노드(id, 인덱스)
            if organize.연도노드인가(노드):
                messagebox.showinfo("칼퇴비서", "연도 폴더 이름은 문서 날짜로 정해져서 바꿀 수 없어요.\n"
                                              "'2026년 · 26년 · 2026' 모양은 '폴더 구조 옵션'에서 바꿔요.")
                return
            옛 = 노드["폴더이름"]
            짝 = self.짝노드들(id, 인덱스)
            if 새 != 옛:
                옛경로 = self.폴더경로(id, 인덱스)
                self.상위바꾸기(옛경로, 옛경로[:-1] + [새])
            if 새 != 옛 and self.디스크도.get():
                if id in settings.확인필요종류:
                    바꿀것 += [(p, p.with_name(새)) for p in organize.확인필요폴더찾기(옛, id)]
                else:
                    번호, c = [organize.대분류번호(id)], settings.분류찾기(s, id)
                    for i in 인덱스:                      # 번호는 연도 폴더를 빼고 매겨요 (빈 폴더 만들기와 같게)
                        c = c["하위"][i]
                        if not organize.연도노드인가(c):
                            번호.append(str(i + 1))
                    새표시 = organize.표시이름(".".join(번호), 새)
                    바꿀것 += [(p, p.with_name(새표시)) for p in organize.디스크폴더찾기(organize.분류표시경로(id, 인덱스))]
            for x in [노드] + 짝:                  # 다른 연도 폴더의 같은 폴더도 함께
                if x["폴더이름"] == 옛:
                    x["폴더이름"] = 새
                if not x.get("특수"):
                    x["단어"] = list(단어)
            for k, v in 얹힌단어.items():
                if k in 얹힌:
                    얹힌[k]["단어"] = v
            고를 = self.아이디(id, 인덱스)
        글 = ""
        if 바꿀것:
            try:
                번호, 성공, 건너뜀 = movelog.폴더이름바꾸기(바꿀것, s["보낼폴더"])
                글 = f"\n\n정리한 곳의 폴더 {성공}개 이름도 바꿨어요." + ("".join(f"\n  - {x}" for x in 건너뜀))
            except RuntimeError as e:
                messagebox.showwarning("칼퇴비서", str(e))
                self.앱.설정 = settings.불러오기()
                return
        self.앱.저장하기("분류를 바꿨어요")
        self.채우기(고를)
        if 글:
            messagebox.showinfo("칼퇴비서", "적용했어요." + 글)

    def 옮기기(self, 방향):
        종류, id, 인덱스 = self.대상()
        s = self.앱.설정
        if 종류 == "c":
            목록 = s["분류"]
            i = 목록.index(settings.분류찾기(s, id))
            j = i + 방향
            if not (0 <= j < len(목록)) or 목록[i].get("특수") or 목록[j].get("특수"):
                return
            고를 = 인덱스
        elif 종류 == "n":
            목록 = self.노드(id, 인덱스[:-1])["하위"]
            i = 인덱스[-1]
            j = i + 방향
            if not (0 <= j < len(목록)):
                return
            고를 = 인덱스[:-1] + [j]
        else:
            messagebox.showinfo("칼퇴비서", "순서를 바꿀 분류를 고르세요. (특별 분류는 옮길 수 없어요)")
            return
        목록[i], 목록[j] = 목록[j], 목록[i]
        if self.정렬:
            self.앱.저장하기("맞춰 보는 순서를 바꿨어요 (폴더 이름과 보이는 순서는 그대로예요)")
        else:
            self.앱.저장하기("분류 순서를 바꿨어요 — 번호도 순서대로 바뀌어요 (이미 만들어 둔 폴더 이름은 그대로예요)")
        self.채우기(self.아이디(id, 고를))

    def 대분류추가(self):
        이름 = simpledialog.askstring("칼퇴비서", "새 대분류 폴더 이름:", parent=self)
        if not 이름 or not 이름.strip():
            return
        이름 = 이름.strip()
        if any(ch in 이름 for ch in '\\/:*?"<>|'):
            messagebox.showwarning("칼퇴비서", '쓸 수 없는 글자(\\ / : * ? " < > |)가 있어요.')
            return
        s = self.앱.설정
        id = 이름
        while settings.분류찾기(s, id):
            id += "_"
        위치 = next((i for i, c in enumerate(s["분류"]) if c.get("특수")), len(s["분류"]))
        s["분류"].insert(위치, {"id": id, "폴더이름": 이름, "단어": [이름], "특수": False, "하위": []})
        self.앱.저장하기("대분류를 추가했어요")
        self.채우기(f"c|{id}")

    def 하위추가(self):
        종류, id, 인덱스 = self.대상()
        if 종류 not in ("c", "n") or self.노드(id, []).get("특수"):
            messagebox.showinfo("칼퇴비서", "하위 분류를 넣을 분류를 먼저 고르세요. (특별 분류 안에는 넣을 수 없어요)")
            return
        단계 = self.단계수(id, 인덱스)
        if 단계 >= settings.최대깊이:
            messagebox.showinfo("칼퇴비서", f"분류는 {settings.최대깊이}단계까지만 만들 수 있어요.")
            return
        노드 = self.노드(id, 인덱스)
        보일이름 = self.연도표시(노드) if organize.연도노드인가(노드) else 노드["폴더이름"]
        이름 = simpledialog.askstring("칼퇴비서", f"'{보일이름}' 안에 만들 {단계 + 1}단계 분류 이름:", parent=self)
        if not 이름 or not 이름.strip():
            return
        이름 = 이름.strip()
        if any(ch in 이름 for ch in '\\/:*?"<>|'):
            messagebox.showwarning("칼퇴비서", '쓸 수 없는 글자(\\ / : * ? " < > |)가 있어요.')
            return
        for x in [노드] + self.짝노드들(id, 인덱스):     # 다른 연도 폴더의 같은 폴더에도
            x["하위"].append({"폴더이름": 이름, "단어": [이름], "하위": []})
        self.앱.저장하기("하위 분류를 추가했어요")
        if self.표.exists(self.아이디(id, 인덱스)):
            self.표.item(self.아이디(id, 인덱스), open=True)
        self.채우기(self.아이디(id, 인덱스 + [len(노드["하위"]) - 1]))

    def 지우기(self):
        종류, id, 인덱스 = self.대상()
        s = self.앱.설정
        if 종류 == "c" and not self.노드(id, []).get("특수"):
            c = self.노드(id, [])
            if not messagebox.askyesno("칼퇴비서", f"'{c['폴더이름']}' 분류와 그 안의 하위 분류를 지울까요? (이미 정리된 파일은 그대로예요)"):
                return
            s["분류"].remove(c)
        elif 종류 == "n":
            노드 = self.노드(id, 인덱스)
            if 노드["하위"] and not messagebox.askyesno(
                    "칼퇴비서", f"'{노드['폴더이름']}' 안의 하위 분류도 함께 지워져요. 지울까요? (이미 정리된 파일은 그대로예요)"):
                return
            for x in self.짝노드들(id, 인덱스):          # 다른 연도 폴더의 같은 폴더도 함께
                위 = self.짝부모(id, 인덱스, x)
                if 위 is not None:
                    위["하위"].remove(x)
            self.노드(id, 인덱스[:-1])["하위"].pop(인덱스[-1])
        elif 종류 == "g":
            messagebox.showinfo("칼퇴비서", "여러 분류를 묶는 폴더예요. 안에 있는 분류를 하나씩 지우세요.")
            return
        else:
            messagebox.showinfo("칼퇴비서", "특별 분류(양식·기타·확인필요)는 지울 수 없어요. 이름만 바꿀 수 있어요.")
            return
        self.앱.저장하기("분류를 지웠어요")
        self.채우기()

    def 폴더트리로(self):
        글 = ("분류를 폴더트리_v4로 바꿀까요?\n\n지금 분류(폴더 이름·단어·직접 만든 분류)가 폴더트리_v4 기본 분류로 바뀌어요. "
              "바꾸기 전 설정은 백업 파일로 남겨 둬요.\n(정리한 곳에 이미 있는 폴더는 바뀌지 않아요)")
        if self.앱.설정.get("분류방식") == "기존폴더":
            글 += ("\n\n※ 지금 '폴더 구조 옵션'의 분류 방식이 '내가 쓰던 기존 폴더에 맞춰 넣기'예요. 이 방식은 정리할 때 "
                  "이 트리 대신 정리한 곳의 기존 폴더를 따라가요. 폴더트리_v4 모양으로 정리하려면 "
                  "'분류 폴더를 새로 만들어 넣기'로 바꿔 주세요.")
        if messagebox.askyesno("칼퇴비서", 글):
            self.틀바꾸기("폴더트리")

    def 틀바꾸기(self, 틀):
        """분류를 통째로 폴더트리 / 예전 기본 분류로. 바꾸기 전 설정은 백업해 둬요."""
        try:
            백업 = settings.백업하기()
        except OSError as e:
            messagebox.showwarning("칼퇴비서", f"설정을 백업하지 못해서 바꾸지 않았어요:\n{e}")
            return
        settings.분류틀적용(self.앱.설정, 틀)
        self.앱.저장하기(f"{'폴더트리_v4' if 틀 == '폴더트리' else '예전'} 분류로 바꿨어요"
                       + (f" (전 설정 백업: {백업.name})" if 백업 else ""))
        self.앱.보여주기(분류편집페이지)          # 보여 주는 방식(번호 순서 / 맞춰 보는 순서)도 새 분류에 맞게

    def 기본값(self):
        답 = messagebox.askyesnocancel(
            "칼퇴비서", "어떤 기본 분류로 되돌릴까요? 지금 분류 폴더 이름과 단어, 단계가 모두 바뀌어요.\n\n"
                       "[예]  폴더트리_v4 — 01_업무허브 · 02_사업1 · 04_법령 · 05_재정 · 06_국회 …\n"
                       "[아니요]  예전 분류 — 국회 · 예산·결산 · 업무보고 … (버전3까지)\n\n"
                       "연도 폴더 위치·번호 붙이기·분류 단계·확인필요 폴더 이름도 그 분류에 맞게 바뀌어요.\n"
                       "(바꾸기 전 설정은 백업 파일로 남겨 둬요. 정리한 곳에 이미 있는 폴더는 바뀌지 않아요)")
        if 답 is None:
            return
        self.틀바꾸기("폴더트리" if 답 else "예전")


# ═══════════════════════ 설정하기 › 안전 장치 옵션 (켜고 끄기 목록) ═══════════════════════
class 안전장치페이지(페이지):
    메뉴 = "안전 장치 옵션"

    def __init__(self, 앱):
        super().__init__(앱, "안전 장치 옵션", "조건에 맞는 파일은 분류하지 않고 따로 빼 두거나 건드리지 않아요. 바꾸면 바로 저장돼요.")
        s = 앱.설정
        c = 카드(self.틀)
        c.pack(fill="x")

        def 갈곳(id):          # 정리할 때와 같은 규칙: 상위 폴더가 있으면 그 안, 없으면 확인필요 폴더 안 (폴더트리: 10_보관\02_…)
            분류 = settings.분류찾기(s, id) or {"폴더이름": id}
            return "\\".join((organize.상위폴더(id, s) or [s["확인필요폴더이름"]]) + [분류["폴더이름"]])
        self.줄(c, "", "개인정보 확인", "개인정보확인",
               f"주민번호·휴대전화 번호가 있는 파일은 분류하지 않고 '{갈곳('개인정보')}'로 보내요. 이름에도 내용이 들어가지 않아요.", 첫줄=True)
        self.줄(c, "", "보관기간 확인", "보관기간확인",
               f"문서 날짜가 정한 기간보다 오래된 파일은 분류하지 않고 '{갈곳('보관기간경과')}'로 보내요.",
               숫자=("보관기간년", 1, 30, "년 지난 파일"))
        self.줄(c, "", "진행 중 파일 제외", "진행중제외",
               "최근에 고친 파일, 이름에 ☆·(~·진행중·작업중이 있는 파일, 지금 열려 있는 파일은 건드리지 않아요.",
               숫자=("진행중일수", 0, 60, "일 이내 수정"))

    def 줄(self, 부모, 아이콘, 제목, 키, 설명, 숫자=None, 첫줄=False):
        if not 첫줄:
            ctk.CTkFrame(부모, height=1, fg_color=테두리).pack(fill="x", padx=20)
        줄 = 투명(부모)
        줄.configure(fg_color=카드색)
        줄.pack(fill="x", padx=20, pady=14)
        v = tk.BooleanVar(value=self.앱.설정[키])
        sw = ctk.CTkSwitch(줄, text="", variable=v, width=60, switch_width=46, switch_height=24, progress_color=강조,
                           fg_color="#cfd5dd", button_color="#f8fafc", button_hover_color="#ffffff", border_width=3)

        def 테두리맞추기():          # 손잡이 둘레를 트랙 색으로 감싸야 깔끔해 보여요
            sw.configure(border_color=강조 if v.get() else "#b8c0cb")
        sw.configure(command=lambda: (테두리맞추기(), self.켜끄기(키, 제목, v.get())))
        테두리맞추기()
        sw.pack(side="right", padx=(16, 0))
        왼 = 투명(줄)
        왼.configure(fg_color=카드색)
        왼.pack(side="left", fill="x", expand=True)
        아이콘제목(왼, 아이콘, 제목, 14, 카드색).pack(anchor="w")
        설명글(왼, 설명, 700).pack(anchor="w")
        if 숫자:
            키2, 최소, 최대, 뒤글 = 숫자
            n줄 = 투명(왼)
            n줄.configure(fg_color=카드색)
            n줄.pack(anchor="w", pady=(6, 0))
            글자(n줄, "기준", 12, 색=흐림).pack(side="left", padx=(0, 8))
            sv = tk.StringVar(value=str(self.앱.설정[키2]))
            칸 = 입력칸(n줄, sv, width=56, height=30, justify="center")
            칸.pack(side="left")
            글자(n줄, 뒤글, 12, 색=흐림).pack(side="left", padx=(6, 0))

            def 저장(*a):
                try:
                    n = max(최소, min(최대, int(sv.get())))
                except ValueError:
                    sv.set(str(self.앱.설정[키2]))
                    return
                sv.set(str(n))
                if n != self.앱.설정[키2]:
                    self.앱.설정[키2] = n
                    self.앱.저장하기(f"{뒤글.strip()} 설정을 {n}(으)로 바꿨어요")
            칸.bind("<FocusOut>", 저장)
            칸.bind("<Return>", 저장)

    def 켜끄기(self, 키, 제목, 값):
        self.앱.설정[키] = bool(값)
        self.앱.저장하기(f"{제목}을(를) {'켰어요' if 값 else '껐어요'}")


# ═══════════════════════ 메인 창 (사이드바 + 본문) ═══════════════════════


class 메뉴항목(ctk.CTkFrame):
    """사이드바 한 줄: 아이콘 + 이름. 누르면 그 화면으로 가요."""

    def __init__(self, 부모, 아이콘, 이름, 명령):
        super().__init__(부모, fg_color="transparent", corner_radius=8, height=40, cursor="hand2")
        self.pack_propagate(False)
        self.켜짐 = False
        self.명령 = 명령
        self.아이콘 = ctk.CTkLabel(self, text=아이콘, font=ctk.CTkFont(family=아이콘글꼴, size=15), text_color=흐림, width=22)
        self.아이콘.pack(side="left", padx=(12, 10))
        self.이름 = ctk.CTkLabel(self, text=이름, font=글씨(13), text_color=글색, anchor="w")
        self.이름.pack(side="left", fill="x", expand=True)
        for w in (self, self.아이콘, self.이름, *self.아이콘.winfo_children(), *self.이름.winfo_children()):
            w.bind("<Button-1>", lambda e: self.명령(), add="+")
            w.bind("<Enter>", lambda e: self.켜짐 or self.configure(fg_color=누름), add="+")
            w.bind("<Leave>", lambda e: self.켜짐 or self.configure(fg_color="transparent"), add="+")

    def 켜기(self, 켜짐):
        self.켜짐 = 켜짐
        self.configure(fg_color=강조연 if 켜짐 else "transparent")
        self.아이콘.configure(text_color=강조 if 켜짐 else 흐림)
        self.이름.configure(text_color=강조 if 켜짐 else 글색, font=글씨(13, 켜짐))


_바탕 = (ctk.CTk, TkinterDnD.DnDWrapper) if 끌어놓기 else (ctk.CTk,)


class 앱(*_바탕):
    메뉴들 = None      # 아래에서 채워요

    def __init__(self):
        super().__init__()
        if 끌어놓기:
            try:
                self.TkdndVersion = TkinterDnD._require(self)
            except Exception:
                globals()["끌어놓기"] = False
        self.title("칼퇴비서 — 업무 파일 정리")
        self.geometry("1040x690")
        self.minsize(1000, 600)        # 이보다 좁으면 미리보기 아래 단추가 가려져요
        try:
            self.iconbitmap(default=str(자원("icon.ico")))     # 창 왼쪽 위·작업 표시줄 아이콘
        except Exception:
            pass
        self.configure(fg_color=배경)
        self.설정 = settings.불러오기()
        self.바쁨 = False
        self.지금 = None
        self.report_callback_exception = lambda *a: 오류보이기(a[1])

        # 표(Treeview) 모양
        스타일 = ttk.Style(self)
        스타일.theme_use("clam")
        try:
            배율 = self._get_window_scaling()
        except Exception:
            배율 = 1.0
        스타일.configure("Treeview", background=카드색, fieldbackground=카드색, foreground=글색, borderwidth=0,
                       rowheight=int(30 * 배율), font=(글꼴, 10))
        스타일.configure("Treeview.Heading", background=카드색, foreground=흐림, relief="flat", borderwidth=0,
                       font=(글꼴, 9, "bold"), padding=(6, 6))
        스타일.map("Treeview", background=[("selected", 강조연)], foreground=[("selected", 글색)])
        스타일.map("Treeview.Heading", background=[("active", 옆색)])
        스타일.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])

        # ── 사이드바 ──
        옆 = ctk.CTkFrame(self, fg_color=옆색, corner_radius=0, width=226)
        옆.pack(side="left", fill="y")
        옆.pack_propagate(False)
        머리 = 투명(옆)
        머리.configure(fg_color=옆색)
        머리.pack(fill="x", padx=18, pady=(22, 18))
        try:
            from PIL import Image
            self.로고 = ctk.CTkImage(Image.open(자원("icon.png")), size=(44, 44))
            ctk.CTkLabel(머리, text="", image=self.로고, width=44, height=44).pack(side="left", padx=(0, 10))
        except Exception:
            pass
        이름칸 = 투명(머리)
        이름칸.configure(fg_color=옆색)
        이름칸.pack(side="left", fill="x")
        글자(이름칸, "칼퇴비서", 20, True, height=30).pack(anchor="w")
        글자(이름칸, "업무 파일 자동 정리", 11, 색=흐림, height=16).pack(anchor="w")
        self.메뉴단추 = {}
        for 묶음, 항목들 in self.메뉴들:
            if 묶음:                          # 묶음 이름 (설정하기) — 아래 메뉴들이 이 묶음에 속한다는 걸 보이게 크고 굵게
                글자(옆, 묶음, 15, True, 색=글색, height=24).pack(anchor="w", padx=22, pady=(20, 4))
            for 아이콘, 이름, 클래스 in 항목들:
                b = 메뉴항목(옆, 아이콘, 이름, lambda k=클래스: self.보여주기(k))
                b.pack(fill="x", padx=(24 if 묶음 else 12, 12), pady=1)    # 묶음 안의 메뉴는 조금 들여 써요
                self.메뉴단추[이름] = b

        # ── 본문 + 아래 상태줄 ──
        오른 = 투명(self)
        오른.configure(fg_color=배경)
        오른.pack(side="left", fill="both", expand=True)
        self.상태 = tk.StringVar(value=f"설정·기록 위치: {settings.데이터폴더}")
        글자(오른, textvariable=self.상태, 크기=11, 색=흐림, anchor="w", height=28).pack(side="bottom", fill="x", padx=32, pady=(0, 6))
        self.본문 = 투명(오른)
        self.본문.configure(fg_color=배경)
        self.본문.pack(fill="both", expand=True)
        self.보여주기(정리하기페이지)

    def 보여주기(self, 클래스, *인자):
        if self.바쁨:
            messagebox.showinfo("칼퇴비서", "지금 파일을 옮기는 중이에요. 끝난 뒤에 다른 화면으로 갈 수 있어요.")
            return
        if self.지금 is not None:
            self.지금.destroy()
        self.지금 = 클래스(self, *인자)
        self.지금.pack(fill="both", expand=True)
        for 이름, b in self.메뉴단추.items():
            b.켜기(이름 == 클래스.메뉴)

    def 상태알림(self, 글):
        self.상태.set(f"✔ {글}   ({datetime.now():%H:%M:%S})")

    def 저장하기(self, 알림="설정을 저장했어요"):
        settings.저장(self.설정)
        organize.설정다시읽기()          # 정리 엔진이 들고 있는 설정도 새로 (연도 표기 등이 화면에 바로 맞게)
        self.상태알림(알림)


앱.메뉴들 = [
    (None, [("", "정리하기", 정리하기페이지), ("", "되돌리기", 되돌리기페이지),
            ("", "위치 찾기", 찾기페이지), ("", "기록 · 폴더지도(인수인계)", 기록페이지)]),
    ("설정하기", [("", "폴더 구분", 폴더페이지), ("", "폴더 구조 옵션", 구조페이지),
              ("", "폴더 구조 편집", 분류편집페이지), ("", "파일 이름 규칙", 이름규칙페이지),
              ("", "안전 장치 옵션", 안전장치페이지)]),
]


# tkinter 는 클래스 이름으로 부품 경로(.!정리하기페이지…)를 지어요. 끌어다 놓기(tkdnd)는 경로에 한글이 있으면
# 'bad ASCII character' 오류로 등록에 실패해서 🚫 표시만 나와요. 그래서 화면 부품 클래스의 경로 이름만 영문으로 바꿔요.
for _i, _c in enumerate([c for c in list(globals().values())
                         if isinstance(c, type) and issubclass(c, tk.Misc) and not c.__name__.isascii()]):
    _c.__name__ = f"kaltoe{_i}"


def 시작():
    앱().mainloop()


if __name__ == "__main__":
    시작()
