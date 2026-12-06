# 칼퇴비서 — 윈도우 바로가기(.lnk) 만들기·읽기
#   추가 설치 없이 윈도우에 들어 있는 기능(IShellLink)을 ctypes 로 불러 써요.
import ctypes
from ctypes import POINTER, byref, c_void_p, c_wchar_p, wintypes
from pathlib import Path


class _GUID(ctypes.Structure):
    _fields_ = [("a", ctypes.c_uint32), ("b", ctypes.c_uint16), ("c", ctypes.c_uint16), ("d", ctypes.c_ubyte * 8)]

    def __init__(self, 글):
        super().__init__()
        ctypes.oledll.ole32.CLSIDFromString(c_wchar_p(글), byref(self))


_CLSID_ShellLink = "{00021401-0000-0000-C000-000000000046}"
_IID_IShellLinkW = "{000214F9-0000-0000-C000-000000000046}"
_IID_IPersistFile = "{0000010B-0000-0000-C000-000000000046}"
_CLSCTX_INPROC_SERVER = 1
_STGM_READ = 0

# 함수표(vtable) 순서: IUnknown 0~2 / IShellLinkW GetPath=3, SetDescription=7, SetWorkingDirectory=9, SetPath=20
#                      IPersistFile Load=5, Save=6
_HRESULT = ctypes.HRESULT


def _부르기(객체, 번호, 인자형들, *인자):
    표 = ctypes.cast(객체, POINTER(POINTER(c_void_p))).contents
    함수 = ctypes.WINFUNCTYPE(_HRESULT, c_void_p, *인자형들)(표[번호])
    return 함수(객체, *인자)


def _놓기(객체):
    if 객체:
        표 = ctypes.cast(객체, POINTER(POINTER(c_void_p))).contents
        ctypes.WINFUNCTYPE(ctypes.c_ulong, c_void_p)(표[2])(객체)


class _COM:
    """with _COM() as (링크, 파일): ...  ─ 이 스레드에서 COM을 켜고 IShellLinkW·IPersistFile 을 만들어요."""

    def __enter__(self):
        self.켬 = ctypes.windll.ole32.CoInitializeEx(None, 2) in (0, 1)   # 2 = 아파트 방식, 1 = 이미 켜져 있음
        self.링크, self.파일 = c_void_p(), c_void_p()
        ctypes.oledll.ole32.CoCreateInstance(byref(_GUID(_CLSID_ShellLink)), None, _CLSCTX_INPROC_SERVER,
                                             byref(_GUID(_IID_IShellLinkW)), byref(self.링크))
        _부르기(self.링크, 0, (c_void_p, POINTER(c_void_p)), byref(_GUID(_IID_IPersistFile)), byref(self.파일))
        return self.링크, self.파일

    def __exit__(self, *a):
        _놓기(self.파일)
        _놓기(self.링크)
        if self.켬:
            ctypes.windll.ole32.CoUninitialize()


def 만들기(바로가기, 대상, 설명=""):
    """바로가기(.lnk 경로) 를 만들어 대상 파일을 가리키게 해요. 실패하면 OSError."""
    바로가기, 대상 = Path(바로가기), Path(대상)
    try:
        with _COM() as (링크, 파일):
            _부르기(링크, 20, (c_wchar_p,), str(대상))
            _부르기(링크, 9, (c_wchar_p,), str(대상.parent))
            if 설명:
                _부르기(링크, 7, (c_wchar_p,), 설명[:250])
            _부르기(파일, 6, (c_wchar_p, wintypes.BOOL), str(바로가기), True)
    except OSError as e:
        raise OSError(f"바로가기를 만들지 못함 ({e})") from None
    if not 바로가기.exists():
        raise OSError("바로가기를 만들지 못함")
    return 바로가기


def 대상읽기(바로가기):
    """바로가기가 가리키는 경로 (못 읽으면 None)"""
    try:
        with _COM() as (링크, 파일):
            _부르기(파일, 5, (c_wchar_p, wintypes.DWORD), str(바로가기), _STGM_READ)
            버퍼 = ctypes.create_unicode_buffer(32768)
            _부르기(링크, 3, (c_wchar_p, ctypes.c_int, c_void_p, wintypes.DWORD), 버퍼, 32768, None, 0)
            return 버퍼.value or None
    except OSError:
        return None


def 이름(원래):
    """원래 파일 자리에 둘 바로가기 이름: '보고서.hwp' → '보고서.hwp.lnk' (탐색기에는 '보고서.hwp' 로 보여요)"""
    원래 = Path(원래)
    return 원래.with_name(원래.name + ".lnk")
