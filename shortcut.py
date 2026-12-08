# 칼퇴비서 — 윈도우 바로가기(.lnk) 만들기·읽기
#   추가 설치 없이 윈도우에 들어 있는 기능(IShellLink)을 ctypes 로 불러 써요.
import ctypes
import os
import struct
import threading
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


_스레드 = threading.local()


class _COM:
    """with _COM() as (링크, 파일): ...  ─ 이 스레드의 IShellLinkW·IPersistFile 을 빌려 써요.
    COM을 켜고 끄는 일이 바로가기 하나에 0.1초씩 걸려서, 스레드마다 한 번 켜 둔 것을 다시 써요 (4배쯤 빠름)."""

    def __enter__(self):
        있음 = getattr(_스레드, "객체", None)
        if 있음 is None:
            ctypes.windll.ole32.CoInitializeEx(None, 2)                 # 2 = 아파트 방식 (이미 켜져 있어도 괜찮음)
            링크, 파일 = c_void_p(), c_void_p()
            try:
                ctypes.oledll.ole32.CoCreateInstance(byref(_GUID(_CLSID_ShellLink)), None, _CLSCTX_INPROC_SERVER,
                                                     byref(_GUID(_IID_IShellLinkW)), byref(링크))
                _부르기(링크, 0, (c_void_p, POINTER(c_void_p)), byref(_GUID(_IID_IPersistFile)), byref(파일))
            except OSError:
                _놓기(파일)
                _놓기(링크)
                raise
            있음 = _스레드.객체 = (링크, 파일)
        return 있음

    def __exit__(self, 종류, *a):
        if 종류 is not None:                     # 도중에 실패했으면 상태가 이상할 수 있으니 버리고 다음에 새로 만들어요
            링크, 파일 = _스레드.__dict__.pop("객체", (None, None))
            _놓기(파일)
            _놓기(링크)


def 만들기(바로가기, 대상, 설명=""):
    """바로가기(.lnk 경로) 를 만들어 대상 파일을 가리키게 해요. 실패하면 OSError."""
    바로가기, 대상 = Path(바로가기), Path(대상)
    try:
        with _COM() as (링크, 파일):
            _부르기(링크, 20, (c_wchar_p,), str(대상))
            _부르기(링크, 9, (c_wchar_p,), str(대상.parent))
            _부르기(링크, 7, (c_wchar_p,), (설명 or "")[:250])     # 다시 쓰는 객체라 빈 설명도 꼭 넣어요
            _부르기(파일, 6, (c_wchar_p, wintypes.BOOL), str(바로가기), True)
    except OSError as e:
        raise OSError(f"바로가기를 만들지 못함 ({e})") from None
    if not 바로가기.exists():
        raise OSError("바로가기를 만들지 못함")
    return 바로가기


def _파일에서읽기(바로가기):
    """.lnk 파일을 직접 읽어 대상 경로를 알아내요 (MS-SHLLINK 형식). 확실하지 않으면 None.
    윈도우 기능(Load)은 대상 파일이 이미 옮겨졌으면 하나에 0.06초쯤 걸려서, 되돌리기가 아주 느려져요.
    바로가기 안에는 대상이 두 번 들어 있어요: ① 절대 경로(ANSI, 드문 글자는 ?로 깨짐) ② 바로가기 기준 상대 경로(유니코드).
    둘이 똑같은 곳을 가리킬 때만 믿고, 아니면 None → 윈도우 기능으로 읽어요."""
    b = Path(바로가기).read_bytes()
    if len(b) < 0x4C or b[:4] != b"L\0\0\0":
        return None
    표시 = struct.unpack_from("<I", b, 0x14)[0]
    if not (표시 & 0x2 and 표시 & 0x8 and 표시 & 0x80):  # 링크정보·상대경로·유니코드가 다 있어야
        return None
    p = 0x4C
    if 표시 & 0x1:                                      # 셸 ID 목록은 건너뛰어요
        p += 2 + struct.unpack_from("<H", b, p)[0]
    정보크기, _, 정보표시, _, 기본경로 = struct.unpack_from("<5I", b, p)
    if not (정보표시 & 0x1) or 정보표시 & 0x2:          # 내 컴퓨터 드라이브의 경로만 (네트워크는 윈도우 기능으로)
        return None
    끝 = b.index(b"\0", p + 기본경로)
    절대 = b[p + 기본경로:끝].decode("mbcs", "replace")
    p += 정보크기
    if 표시 & 0x4:                                      # 설명은 건너뛰어요
        p += 2 + 2 * struct.unpack_from("<H", b, p)[0]
    n = struct.unpack_from("<H", b, p)[0]
    상대 = b[p + 2:p + 2 + 2 * n].decode("utf-16-le")
    대상 = os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(바로가기)), 상대))
    return 대상 if os.path.normcase(대상) == os.path.normcase(os.path.normpath(절대)) else None


def 대상읽기(바로가기):
    """바로가기가 가리키는 경로 (못 읽으면 None)"""
    try:
        빠른 = _파일에서읽기(바로가기)
        if 빠른:
            return 빠른
    except (OSError, ValueError, struct.error, UnicodeDecodeError):
        pass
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
