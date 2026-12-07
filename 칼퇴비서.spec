# -*- mode: python ; coding: utf-8 -*-
# 칼퇴비서 exe 만들기 설정 (PyInstaller).  exe만들기.bat / exe만들기_폴더.bat 가 이 파일을 써요.
#   KALTOE_BUILD=onedir  (기본) 폴더 하나에 풀어 둔 모양 — 켜질 때 1초 안팎으로 빨라요
#   KALTOE_BUILD=onefile          exe 파일 하나 — 켤 때마다 임시 폴더에 풀어야 해서 몇 초 더 걸려요
# 켜는 속도를 위해 쓰지 않는 것을 뺐어요: numpy(다른 프로그램이 깔려 있으면 딸려 들어와요),
# 그림 형식(AVIF·WebP), 인터넷 연결(ssl), Tcl 의 시간대·날짜 글 파일, 윈도우 64비트가 아닌 끌어다 놓기 파일.
# cryptography 는 남겨요: 복사·인쇄 잠금(AES)이 걸린 PDF 를 읽는 데 필요해요.
import os
from PyInstaller.utils.hooks import collect_all

모양 = os.environ.get("KALTOE_BUILD", "onedir")
코드 = SPECPATH

datas = [(os.path.join(코드, "assets"), "assets")]
binaries = []
hiddenimports = ["pypdf"]
for 묶음 in ("customtkinter", "tkinterdnd2"):
    d, b, h = collect_all(묶음)
    datas += d
    binaries += b
    hiddenimports += h

a = Analysis(
    [os.path.join(코드, "gui.py")],
    pathex=[코드],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["numpy", "Crypto", "PIL._avif", "PIL.AvifImagePlugin", "PIL._webp",
              "PIL.WebPImagePlugin", "PIL.ImageQt", "ssl", "_ssl", "unittest", "pydoc", "setuptools",
              "pkg_resources"],
    noarchive=False,
    optimize=0,
)


def 필요한가(이름):
    이름 = 이름.replace("\\", "/")
    if 이름.startswith(("_tcl_data/tzdata/", "_tcl_data/msgs/")):
        return False                     # Tcl 의 시간대·날짜 글 (칼퇴비서는 쓰지 않아요)
    if 이름.startswith("tkinterdnd2/tkdnd/") and not 이름.startswith("tkinterdnd2/tkdnd/win-x64/"):
        return False                     # 다른 운영체제·32비트용 끌어다 놓기 파일
    return True


a.datas = [x for x in a.datas if 필요한가(x[0])]
a.binaries = [x for x in a.binaries if 필요한가(x[0])]
pyz = PYZ(a.pure)
아이콘 = [os.path.join(코드, "assets", "icon.ico")]

if 모양 == "onefile":
    exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name="칼퇴비서", console=False, upx=False, icon=아이콘)
else:
    exe = EXE(pyz, a.scripts, [], exclude_binaries=True, name="칼퇴비서", console=False, upx=False, icon=아이콘)
    coll = COLLECT(exe, a.binaries, a.datas, upx=False, name="칼퇴비서")
