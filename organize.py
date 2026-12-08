# 칼퇴비서 — 업무 파일 정리 엔진
#
#  화면으로 쓰기 :  python gui.py   (또는 칼퇴비서.exe)
#  명령줄로 쓰기 :
#   python organize.py               → 미리보기만 (아무것도 안 바뀜)
#   python organize.py --move        → 정리(이동)      --copy  → 복사로 정리      --shortcut → 옮기고 바로가기 남기기
#        └ 옵션: --yes ('예' 묻지 않기)   --to 폴더 (정리한 곳)   --from 폴더 (정리할 곳)
#   python organize.py --verify      → 마지막 실행이 기록대로 됐는지 확인
#   python organize.py --undo        → 마지막 실행 되돌리기  (--run 실행번호 로 골라서도 가능)
#   python organize.py --log         → 지금까지의 실행 목록
#   python organize.py --find 이름   → 옮겨진 파일이 지금 어디 있는지 찾기
#
# 설정은 모두 settings.py / 설정.json 에 있어요. 원본을 지우는 기능은 없어요.
# 내용을 읽을 수 있는 형식: .txt .docx .xlsx .pptx .hwp .hwpx .pdf  (PDF는 pypdf 필요, 스캔 PDF는 이름으로만 분류)
import os
import re
import shutil
import struct
import sys
import zipfile
import zlib
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from html import unescape
from math import log
from pathlib import Path

import settings

설정 = settings.불러오기()
기준 = settings.코드폴더.parent
원본폴더 = 기준 / "testfolder"            # 연습 파일 폴더 (채점기가 써요)


def 설정다시읽기():
    global 설정
    설정 = settings.불러오기()          # 읽어 둔 파일 내용은 지우지 않아요 (파일이 바뀌면 저절로 다시 읽어요)
    return 설정


def 분류이름(id):
    """분류 id → 화면에 쓰는 이름 (번호 없이: '06_국회' → '국회')"""
    c = settings.분류찾기(설정, id)
    return 번호떼기(c["폴더이름"]) if c else id


def 상위폴더(id, s=None):
    """대분류 폴더 위에 놓이는 폴더들 (폴더트리: ['09_부서공통'] 등)"""
    c = settings.분류찾기(s or 설정, id)
    return [x for x in (c or {}).get("상위", []) if x]


def 자리찾기(id, s=None):
    """상위 폴더 + 폴더 이름이 다른 분류 안의 폴더와 같으면 → (그 분류, [지나는 하위 분류들]).
    예: '계획'(02_사업1 › 01_사업계획) → (사업1 분류, [01_사업계획 노드]).  없으면 None."""
    s = s or 설정
    c = settings.분류찾기(s, id)
    if not c or not c.get("상위"):
        return None
    전체 = 상위폴더(id, s) + [c["폴더이름"]]
    for h in s["분류"]:
        if h is c or h.get("특수") or h["id"] in settings.확인필요종류:
            continue
        앞 = 상위폴더(h["id"], s) + [h["폴더이름"]]
        if len(앞) >= len(전체) or 전체[:len(앞)] != 앞:
            continue
        노드, 지남 = h, []
        for 이름 in 전체[len(앞):]:
            찾은 = next(((x, y) for _, x, y in 펼친하위(노드) if x["폴더이름"] == 이름), None)
            if 찾은 is None:
                노드 = None
                break
            노드, 연도노드 = 찾은
            지남 += ([연도노드] if 연도노드 is not None else []) + [노드]
        if 노드 is not None:
            return h, 지남
    return None


# ─── 분류 번호 (1.국회 › 1.1.국정감사 › 1.1.1.서면질의 …) ───
def 번호떼기(이름):
    """사용자가 직접 붙여 둔 '5. ' '1.2.' '40_' 같은 앞 번호를 떼요 (자동 번호와 겹치지 않게)."""
    return re.sub(r"^\s*\d+(?:\.\d+)*(?:[._)]|\s)\s*", "", 이름) or 이름


def 표시이름(번호, 이름, s=None):
    """폴더에 실제로 쓰는 이름.  '단계 번호 붙이기'를 켜면
    폴더트리: 이름에 번호가 없는 폴더에만 같은 단계 순서대로 '01_' 모양을 붙여요 (06_국회 › 04_국정감사 › 01_요구자료).
    예전 분류: 1.국회 › 1.1.국정감사 › 1.1.1.서면질의 처럼 붙여요."""
    s = s or 설정
    if not (s.get("번호붙이기") and 번호):
        return 이름
    if s.get("분류틀") == "예전":
        return f"{번호}.{번호떼기(이름)}"
    if re.match(r"^\s*\d+[_.)]", 이름):
        return 이름
    return f"{int(str(번호).split('.')[-1]):02d}_{이름}"


# ─── 연도 폴더 (폴더트리_v3 처럼 분류 안에 '2026년' 같은 단계로 있는 폴더) ───
#   하위 분류 중 "연도폴더": 0 / -1 / +1 이 있는 노드는 이름이 문서 연도(+ 그 수)로 정해지는 연도 폴더예요.
#   예) 05_재정 › [지난해] › 01_결산,  [올해] › 01_배정 및 재배정,  [내년] › 01_수요조사
연도자리 = "\x00연도"


def 연도노드인가(n):
    return isinstance(n, dict) and isinstance(n.get("연도폴더"), int) and not isinstance(n.get("연도폴더"), bool)


def 노드폴더(n):
    """경로에 넣을 이름: 연도 폴더는 나중에 문서 날짜로 바꿀 자리표시('\x00연도+1')"""
    return f"{연도자리}{n['연도폴더']:+d}" if 연도노드인가(n) else n["폴더이름"]


def 연도폴더있음(노드):
    return any(연도노드인가(h) for h in 노드.get("하위", []))


def 펼친하위(노드):
    """하위 분류를 맞춰 볼 순서대로: 연도 폴더는 그 안의 하위 분류를 그 자리에 펼쳐요.
    → [(순번, 하위 노드, 거쳐 온 연도 노드 또는 None)]"""
    결과 = []
    for i, h in enumerate(노드.get("하위", [])):
        if 연도노드인가(h):
            결과 += [(j, x, h) for j, x in enumerate(h["하위"])]
        else:
            결과.append((i, h, None))
    return 결과


def 대분류번호(id, s=None):
    """'확인필요' 로 가는 분류를 뺀 순서대로 1, 2, 3 …"""
    s = s or 설정
    n = 0
    for c in s["분류"]:
        if c["id"] in settings.확인필요종류:
            continue
        n += 1
        if c["id"] == id:
            return str(n)
    return ""


def 분류폴더이름(id, s=None):
    """대분류 폴더 이름 (번호 포함)"""
    s = s or 설정
    c = settings.분류찾기(s, id)
    if not c:
        return id
    if id in settings.확인필요종류:
        return c["폴더이름"]
    return 표시이름(대분류번호(id, s), c["폴더이름"], s)


def 분류표시경로(id, 인덱스들, s=None):
    """대분류 id 와 하위 순번들 [0, 2, …] → 폴더 이름들 ['1.국회', '1.1.국정감사', …]  (상위 폴더가 있으면 그것부터)"""
    s = s or 설정
    c = settings.분류찾기(s, id)
    번호 = [대분류번호(id, s)]
    결과 = 상위폴더(id, s) + [분류폴더이름(id, s)]
    노드 = c
    for i in 인덱스들:
        노드 = 노드["하위"][i]
        if 연도노드인가(노드):
            continue
        번호.append(str(i + 1))
        결과.append(표시이름(".".join(번호), 노드["폴더이름"], s))
    return 결과


def 키워드규칙():
    return [(c["id"], c["단어"]) for c in 설정["분류"] if not c.get("특수") and c["단어"]]


# ═══════════════════════ 1. 분류 규칙 ═══════════════════════
개인정보패턴 = [
    re.compile(r"\d{6}-[1-4]\d{6}"),             # 주민등록번호
    re.compile(r"01[016789]-?\d{3,4}-?\d{4}"),   # 휴대전화 번호
]
실행파일확장자 = {".exe", ".msi", ".zip", ".7z", ".bat", ".cmd"}
그림확장자 = {".png", ".jpg", ".jpeg", ".gif", ".bmp"}
제목가중치 = 3          # 첫 줄(제목)에 나온 단어는 3배로 쳐요
애매기준 = 0.7          # 2등 점수가 1등의 70% 이상이면 ⚠ 표시
이름추가단어 = {"국회": ["국감", "답변"], "회의·위원회": ["회의록"], "홍보·보도": ["보도자료"]}
양식이름단어 = ["양식", "서식"]
# 함께 나오는 단어 규칙: 1등 분류가 '이면'인데 제목(파일 이름·첫 줄)에 '단어' 중 하나가 있으면 '로' 분류로 바꿔요.
#   여러 분류에 걸치는 말(질의·상임위·국회·계획 …) 때문에 생기는 헷갈림을 바로잡아요.
함께규칙 = [
    ("국회", ["예산안", "예산심의", "예결위", "결산", "증액", "감액", "추경"], "예산·결산"),   # 예산 국회심의 → 05_재정
    ("국회", ["개정안", "법률안", "법안", "발의", "시행령", "시행규칙"], "법령"),            # 법안 상임위 심사 → 04_법령
    ("민원·정보공개", ["유권해석", "법령해석", "법령 해석"], "법령"),
    ("계획", ["주간업무", "월간업무", "주간보고", "월간보고", "주간점검"], "업무보고"),      # 주간업무계획 → 09_부서공통
    ("업무보고", ["상임위 업무보고", "국회 업무보고"], "국회"),
]
빈칸패턴 = [re.compile(p) for p in [r"_{3,}", r"년\s+월\s+일", r"\((서명|인)\)", r":\s*$", r"^[□○]\s*$"]]

# 정리하면 안 되는 파일
건너뛸확장자 = {".lnk", ".url", ".tmp", ".crdownload", ".part", ".partial", ".ini"}
건너뛸이름 = {"desktop.ini", "thumbs.db"}


# ═══════════════════════ 2. 파일 내용 읽기 ═══════════════════════
def 태그글자(xml, 태그):
    return unescape("".join(re.findall(rf"<{태그}(?:\s[^>]*)?>(.*?)</{태그}>", xml, re.S)))


def 번호순(이름):
    m = re.search(r"(\d+)\.xml$", 이름)
    return int(m.group(1)) if m else 0


def 텍스트파일읽기(path):
    data = path.read_bytes()
    for 인코딩 in ("utf-8-sig", "cp949"):
        try:
            return data.decode(인코딩)
        except UnicodeDecodeError:
            pass
    return data.decode("utf-8", "ignore")


def 워드읽기(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    return "\n".join(태그글자(p, "w:t") for p in xml.split("</w:p>"))


def 엑셀읽기(path):
    with zipfile.ZipFile(path) as z:
        이름들 = z.namelist()
        공유 = []
        if "xl/sharedStrings.xml" in 이름들:
            x = z.read("xl/sharedStrings.xml").decode("utf-8")
            공유 = [태그글자(si, "t") for si in re.findall(r"<si\b[^>]*>(.*?)</si>", x, re.S)]
        줄들 = []
        for 시트 in sorted((n for n in 이름들 if re.match(r"xl/worksheets/sheet\d+\.xml$", n)), key=번호순):
            x = z.read(시트).decode("utf-8")
            for 행 in re.findall(r"<row\b[^>]*>(.*?)</row>", x, re.S):
                값들 = []
                for 속성, 속 in re.findall(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", 행, re.S):
                    if not 속:
                        continue
                    v = re.search(r"<v>(.*?)</v>", 속)
                    if 't="s"' in 속성:
                        값 = 공유[int(v.group(1))] if v else ""
                    elif 't="inlineStr"' in 속성:
                        값 = 태그글자(속, "t")
                    else:
                        값 = unescape(v.group(1)) if v else ""
                    if 값:
                        값들.append(값)
                줄들.append(" ".join(값들))
    return "\n".join(줄들)


def 파워포인트읽기(path):
    with zipfile.ZipFile(path) as z:
        슬라이드 = sorted((n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)), key=번호순)
        xml = "".join(z.read(n).decode("utf-8") for n in 슬라이드)
    return "\n".join(태그글자(p, "a:t") for p in xml.split("</a:p>"))


def 한글x읽기(path):
    with zipfile.ZipFile(path) as z:
        구역들 = sorted((n for n in z.namelist() if re.match(r"Contents/section\d+\.xml$", n)), key=번호순)
        xml = "".join(z.read(n).decode("utf-8") for n in 구역들)
    return "\n".join(태그글자(p, "hp:t") for p in xml.split("</hp:p>"))


def OLE열기(data):
    """.hwp 같은 옛 오피스 형식(OLE 복합 문서)에서 '경로 → 내용' 을 꺼내요."""
    if data[:8] != b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1":
        raise ValueError("OLE 형식이 아님")
    섹터 = 1 << struct.unpack_from("<H", data, 0x1E)[0]
    작은섹터 = 1 << struct.unpack_from("<H", data, 0x20)[0]
    (fat수, 목록시작, _, 기준크기, 작은fat시작, 작은fat수, difat시작, difat수) = struct.unpack_from("<IIIIIIII", data, 0x2C)
    끝 = 0xFFFFFFFA

    def 섹터읽기(i):
        return data[(i + 1) * 섹터:(i + 2) * 섹터]

    difat = list(struct.unpack_from("<109I", data, 0x4C))
    s = difat시작
    for _ in range(difat수):
        값 = struct.unpack(f"<{섹터 // 4}I", 섹터읽기(s))
        difat += 값[:-1]
        s = 값[-1]
    fat = []
    for i in [x for x in difat if x < 끝][:fat수]:
        fat += struct.unpack(f"<{섹터 // 4}I", 섹터읽기(i))

    def 사슬(시작, 표):
        본것 = set()
        while 시작 < 끝 and 시작 not in 본것 and 시작 < len(표):
            본것.add(시작)
            yield 시작
            시작 = 표[시작]

    def 큰읽기(시작):
        return b"".join(섹터읽기(i) for i in 사슬(시작, fat))

    목록 = 큰읽기(목록시작)
    항목들 = []
    for off in range(0, len(목록) - 127, 128):
        e = 목록[off:off + 128]
        길이 = struct.unpack_from("<H", e, 0x40)[0]
        왼, 오, 자식 = struct.unpack_from("<III", e, 0x44)
        크기 = struct.unpack_from("<I" if 섹터 == 512 else "<Q", e, 0x78)[0]
        항목들.append({"이름": e[:max(길이 - 2, 0)].decode("utf-16-le", "ignore"), "종류": e[0x42],
                       "왼": 왼, "오": 오, "자식": 자식, "시작": struct.unpack_from("<I", e, 0x74)[0], "크기": 크기})

    작은저장소 = 큰읽기(항목들[0]["시작"])
    작은fat = list(struct.unpack(f"<{(작은fat수 * 섹터) // 4}I", 큰읽기(작은fat시작)[:작은fat수 * 섹터])) if 작은fat수 else []

    def 내용(e):
        if e["크기"] < 기준크기:
            조각 = b"".join(작은저장소[i * 작은섹터:(i + 1) * 작은섹터] for i in 사슬(e["시작"], 작은fat))
        else:
            조각 = 큰읽기(e["시작"])
        return 조각[:e["크기"]]

    결과 = {}

    def 형제들(i, 본것):
        if i >= len(항목들) or i in 본것:
            return
        본것.add(i)
        yield i
        yield from 형제들(항목들[i]["왼"], 본것)
        yield from 형제들(항목들[i]["오"], 본것)

    def 둘러보기(부모, 앞경로):
        for i in 형제들(항목들[부모]["자식"], set()):
            e = 항목들[i]
            경로 = 앞경로 + e["이름"]
            if e["종류"] == 1:
                둘러보기(i, 경로 + "/")
            elif e["종류"] == 2:
                결과[경로] = e

    둘러보기(0, "")
    return 결과, 내용


한글긴조절문자 = {1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23}
_조절문자 = re.compile(rb"[\x00-\x1f]\x00")


def 한글문단글자(payload):
    """한글 문단의 글자(UTF-16)를 꺼내요. 조절 문자 사이의 글자는 한 번에 풀어서 빨라요."""
    payload = payload[:len(payload) // 2 * 2]
    글, pos, 끝 = [], 0, len(payload)
    while pos < 끝:
        m = _조절문자.search(payload, pos)
        while m and m.start() % 2:                      # 글자 경계(짝수 자리)에 있는 것만 조절 문자
            m = _조절문자.search(payload, m.start() + 1)
        다음 = m.start() if m else 끝
        if 다음 > pos:
            글.append(payload[pos:다음].decode("utf-16-le", "ignore"))
        if not m:
            break
        c = payload[다음]
        if c in 한글긴조절문자:
            if c == 9:
                글.append("\t")
            pos = 다음 + 16
        else:
            pos = 다음 + 2
    return "".join(글)


def 한글읽기(path):
    스트림들, 내용 = OLE열기(path.read_bytes())
    머리 = 내용(스트림들["FileHeader"])
    if not 머리.startswith(b"HWP Document File"):
        raise ValueError("한글 파일이 아님")
    속성 = struct.unpack_from("<I", 머리, 36)[0]
    if 속성 & 2:
        raise ValueError("암호가 걸린 파일")
    압축 = 속성 & 1
    구역들 = sorted((k for k in 스트림들 if re.match(r"BodyText/Section\d+$", k)), key=lambda k: int(k[16:]))
    줄들 = []
    for k in 구역들:
        buf = 내용(스트림들[k])
        if 압축:
            buf = zlib.decompress(buf, -15)
        pos = 0
        while pos + 4 <= len(buf):
            h = struct.unpack_from("<I", buf, pos)[0]
            pos += 4
            태그, 크기 = h & 0x3FF, (h >> 20) & 0xFFF
            if 크기 == 0xFFF:
                크기 = struct.unpack_from("<I", buf, pos)[0]
                pos += 4
            if 태그 == 67:
                줄들.append(한글문단글자(buf[pos:pos + 크기]))
            pos += 크기
    return "\n".join(줄들)


class 읽기불가(Exception):
    """못 읽은 까닭을 그대로 보여 줄 때 써요."""


PDF최대쪽 = 30          # 분류에는 앞부분이면 충분해요 (아주 긴 PDF도 빨리 끝나게)


def PDF읽기(path):
    """PDF 속 글자를 꺼내요 (pypdf 사용). 스캔한 그림 PDF는 글자가 없어 이름으로 분류해요."""
    import logging
    from pypdf import PdfReader
    from pypdf.errors import FileNotDecryptedError, PdfReadError
    logging.getLogger("pypdf").setLevel(logging.CRITICAL)  # 조금 어긋난 PDF마다 나오는 알림 글은 숨겨요 (읽기는 계속돼요)
    try:
        읽개 = PdfReader(str(path), strict=False)
        if 읽개.is_encrypted and not 읽개.decrypt(""):      # 열기 암호 없이 잠금만 걸린 PDF는 그냥 읽혀요
            raise ValueError("암호")
        글들 = []
        for 쪽 in 읽개.pages[:PDF최대쪽]:
            try:
                글들.append(쪽.extract_text() or "")
            except Exception:
                continue                                    # 한 쪽이 깨져도 나머지는 읽어요
        글 = "\n".join(글들)
        if 읽개.pages and not 글.strip():
            raise 읽기불가("글자가 없는 스캔(그림) PDF라 내용을 못 읽음")
        return 글
    except FileNotDecryptedError:
        raise ValueError("암호")
    except PdfReadError as e:
        raise ValueError(str(e))


읽기도구 = {".txt": 텍스트파일읽기, ".docx": 워드읽기, ".xlsx": 엑셀읽기, ".pptx": 파워포인트읽기,
            ".hwp": 한글읽기, ".hwpx": 한글x읽기, ".pdf": PDF읽기}


_상태캐시 = None       # 계획을 세우는 동안만 켜요: 같은 파일의 stat를 여러 번 묻지 않게


def 파일상태(path):
    """path.stat()과 같아요. 계획을 세우는 중이면 한 번 물어본 값을 다시 써요."""
    캐시 = _상태캐시
    if 캐시 is None:
        return path.stat()
    st = 캐시.get(path)
    if st is None:
        st = 캐시[path] = path.stat()
    return st


def 클라우드전용(path):
    """OneDrive 등에서 '온라인 전용'인 파일 (내용을 읽으면 내려받기가 시작돼요)"""
    속성 = getattr(파일상태(path), "st_file_attributes", 0)
    return bool(속성 & (0x400000 | 0x40000 | 0x1000))


def 형식글(path):
    return 형식이름.get(path.suffix.lower()) or (path.suffix.lstrip(".").upper() or "확장자 없는")


def 못읽은이유(path, e):
    """읽다가 난 오류 → 누구나 알아듣는 말"""
    글 = str(e)
    if isinstance(e, 읽기불가):
        return 글
    if isinstance(e, ImportError):
        return f"{형식글(path)} 읽기 도구(pypdf)가 설치되지 않아 내용을 못 읽음"
    if "암호" in 글:
        return "암호가 걸려 있어 내용을 못 읽음"
    if isinstance(e, PermissionError):
        return "다른 프로그램이 쓰고 있어 내용을 못 읽음"
    if isinstance(e, (zipfile.BadZipFile, ValueError, KeyError, struct.error, zlib.error, UnicodeDecodeError)):
        return f"{형식글(path)} 파일이 깨졌거나 진짜 {형식글(path)} 형식이 아니라 내용을 못 읽음"
    return f"파일을 열 수 없어 내용을 못 읽음 ({type(e).__name__})"


_내용캐시 = {}          # {경로: ((수정시각, 크기, 클라우드설정), (글, 문제))}  같은 파일은 다시 읽지 않아요


def 내용읽기(path):
    """(글, None) 또는 (None, 못 읽은 이유)   한 번 읽은 파일은 바뀌지 않았으면 기억해 둔 내용을 써요."""
    try:
        st = 파일상태(path)
    except OSError as e:
        return None, 못읽은이유(path, e)
    열쇠 = (st.st_mtime_ns, st.st_size, bool(설정["클라우드파일내용읽기"]))
    있음 = _내용캐시.get(path)
    if 있음 and 있음[0] == 열쇠:
        return 있음[1]
    결과 = _내용읽기(path, st)
    if len(_내용캐시) > 20000:
        _내용캐시.clear()
    _내용캐시[path] = (열쇠, 결과)
    return 결과


def _내용읽기(path, st):
    도구 = 읽기도구.get(path.suffix.lower())
    if 도구 is None:
        return None, f"{형식글(path)} 파일은 내용을 못 읽음"
    try:
        if st.st_size == 0:
            return "", None
        if 클라우드전용(path) and not 설정["클라우드파일내용읽기"]:
            return None, "온라인 전용 파일이라 내용을 안 읽음"
        return 도구(path), None
    except Exception as e:
        return None, 못읽은이유(path, e)


# ═══════════════════════ 3. 분류 판단 ═══════════════════════
def 점수매기기(글, 규칙, 제목=""):
    return {폴더: sum(글.count(w) for w in 단어들) + (제목가중치 - 1) * sum(제목.count(w) for w in 단어들)
            for 폴더, 단어들 in 규칙}


def 순위매기기(점수):
    순위 = sorted(점수, key=lambda k: -점수[k])
    return 순위 if 순위 and 점수[순위[0]] > 0 else []


def 제외단어빼기(글):
    for w in 설정["제외단어"]:
        if w:
            글 = 글.replace(w, " ")
    return 글


def 함께규칙적용(분류, 제목):
    """→ (바뀐 분류, 맞은 단어) / 규칙에 안 걸리면 (분류, None)"""
    있는 = {c["id"] for c in 설정["분류"]}
    for 이면, 단어들, 로 in 함께규칙:
        if 분류 == 이면 and 로 in 있는:
            w = next((w for w in 단어들 if w in 제목), None)
            if w:
                return 로, w
    return 분류, None


def 이름으로분류(이름, 단어도=False):
    """파일 이름만 보고 분류 → id (단어도=True 면 (id, 맞은 단어))"""
    if any(w in 이름 for w in 양식이름단어):
        return ("양식", next(w for w in 양식이름단어 if w in 이름)) if 단어도 else "양식"
    규칙 = [(id, 단어들 + 이름추가단어.get(id, [])) for id, 단어들 in 키워드규칙()]
    깨끗 = 제외단어빼기(이름)
    순위 = 순위매기기(점수매기기(깨끗, 규칙))
    if not 순위:
        return (None, None) if 단어도 else None
    분류, 규칙단어 = 함께규칙적용(순위[0], 깨끗)
    if not 단어도:
        return 분류
    if 규칙단어:
        return 분류, 규칙단어
    단어들 = dict(규칙)[분류]
    return 분류, next((w for w in 단어들 if w in 깨끗), "")


def 나온단어(글, 단어들, 개수=3):
    """"'예산' 5번, '결산' 4번" 처럼 많이 나온 단어"""
    c = sorted(((w, 글.count(w)) for w in 단어들 if w), key=lambda x: -x[1])
    return ", ".join(f"'{w}' {n}번" for w, n in c[:개수] if n > 0)


def 양식인가(이름, 줄들, 글):
    빈칸 = sum(1 for l in 줄들 if any(p.search(l) for p in 빈칸패턴))
    실제글자 = len(re.sub(r"[\s_:□○()\-|※·.,0-9~]", "", 글))
    점수 = (2 if any(w in 이름 for w in 양식이름단어) else 0) + min(빈칸, 3) + (1 if 실제글자 < 300 else 0)
    return 점수 >= 4


def 사업폴더찾기(제목, 분류):
    """폴더트리의 사업 폴더: 제목(파일 이름·첫 줄)에 사업 이름이 있고, 내용이 사업 안에서 하는 일(계획·회의·홍보 …)이면
    → (사업 분류 id, 찾은 단어)"""
    for c in 설정["분류"]:
        if c.get("흡수") and 분류 in c["흡수"] and c["id"] != 분류:
            w = next((w for w in c["단어"] if w and w in 제목), None)
            if w:
                return c["id"], w
    return None


def 분류판단(파일):
    """→ {'분류', '이유'(짧게, 쉬운 말), '표시', '점수'(분류별 점수 또는 None)}
    표시: ⚠ 애매함, 🔀 이름과 내용이 다름"""
    확장자 = 파일.suffix.lower()
    결과 = {"표시": "", "점수": None}
    if 확장자 in 실행파일확장자:
        return {**결과, "분류": "실행파일", "이유": f"실행·압축 파일({확장자})이라 열지 않고 따로 둠"}
    if 확장자 in 그림확장자:
        return {**결과, "분류": "기타", "이유": "그림 파일이라 '기타'로"}

    글, 문제 = 내용읽기(파일)
    if 글 is None:
        힌트, 단어 = 이름으로분류(파일.stem, 단어도=True)
        if 힌트:
            return {**결과, "분류": 힌트, "이유": f"{문제} → 파일 이름 속 단어 '{단어}'(으)로 판단"}
        return {**결과, "분류": "기타", "이유": f"{문제}, 이름에도 단서가 없어 '기타'로"}
    if not 글.strip():
        return {**결과, "분류": "기타", "이유": "내용이 비어 있는 파일이라 '기타'로"}

    if 설정["개인정보확인"] and any(p.search(글) for p in 개인정보패턴):
        return {**결과, "분류": "개인정보", "이유": "주민번호나 휴대전화 번호가 보여서 분류하지 않고 따로 둠"}

    줄들 = [l.strip() for l in 글.splitlines() if l.strip()]
    if 양식인가(파일.stem, 줄들, 글):
        return {**결과, "분류": "양식", "이유": "빈칸(___, 년 월 일, (서명))이 많은 서식이라 '양식'으로"}

    본문 = 제외단어빼기(글)
    규칙 = 키워드규칙()
    점수 = 점수매기기(본문, 규칙, 제목=제외단어빼기(줄들[0]))
    순위 = 순위매기기(점수)
    if not 순위:
        return {**결과, "분류": "기타", "이유": "어느 분류의 단어도 나오지 않아 '기타'로"}
    분류 = 순위[0]
    단어들 = dict(규칙)[분류]
    이유 = f"'{분류이름(분류)}' 단어가 가장 많이 나옴 ({나온단어(본문, 단어들)})"
    표시 = ""
    if len(순위) > 1 and 점수[순위[1]] > 0 and 점수[순위[1]] >= 점수[분류] * 애매기준:
        표시 += "⚠"
        이유 += f" · '{분류이름(순위[1])}' 단어도 비슷하게 많아 애매함"
    바뀐, 규칙단어 = 함께규칙적용(분류, 제외단어빼기(파일.stem + " " + 줄들[0]))
    if 규칙단어:
        이유 = f"'{분류이름(분류)}' 단어가 가장 많지만 제목에 '{규칙단어}'이(가) 있어 '{분류이름(바뀐)}'(으)로"
        분류 = 바뀐
    내용쪽 = 분류
    사업 = 사업폴더찾기(파일.stem + " " + 줄들[0], 분류)
    if 사업:
        이유 = f"제목에 사업 이름 '{사업[1]}'이(가) 있어 '{분류이름(사업[0])}' 폴더로 (내용은 '{분류이름(분류)}')"
        분류 = 사업[0]
    이름쪽 = 이름으로분류(파일.stem)
    if 이름쪽 and 이름쪽 not in (분류, 내용쪽):
        표시 += "🔀"
        이유 += f" · 파일 이름만 보면 '{분류이름(이름쪽)}'"
    return {"분류": 분류, "이유": 이유, "표시": 표시, "점수": {k: 점수[k] for k in 순위 if 점수[k] > 0}}


def 분류하기(파일):
    """(분류 id, 이유, 표시)"""
    r = 분류판단(파일)
    return r["분류"], r["이유"], r["표시"]


# ═══════════════════════ 4. 날짜·버전 읽기 ═══════════════════════
def _날짜(y, m, d):
    try:
        return datetime(int(y), int(m), int(d))
    except ValueError:
        return None


def 이름속날짜(이름):
    """이름 속 날짜: 20260310 / 2026.03.10 / 260310 (6자리는 앞이나 구분자 옆에 있을 때만)"""
    for m in re.finditer(r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)", 이름):
        d = _날짜(*m.groups())
        if d:
            return d, m
    for m in re.finditer(r"(?<!\d)(20\d{2})[.\-](\d{1,2})[.\-](\d{1,2})(?!\d)", 이름):
        d = _날짜(*m.groups())
        if d:
            return d, m
    for m in re.finditer(r"(?:^|(?<=[\s_(\[\-]))(\d{2})(\d{2})(\d{2})(?=$|[\s_)\]\-.])", 이름):
        y = int(m.group(1))
        if 10 <= y <= 39:
            d = _날짜(2000 + y, m.group(2), m.group(3))
            if d:
                return d, m
    return None, None


def 날짜로시작(이름):
    d, m = 이름속날짜(이름)
    return bool(d) and re.sub(r"[\s(\[]", "", 이름[:m.start()]) == ""


날짜패턴 = re.compile(r"^(20\d{2})[-.]?(\d{2})[-.]?(\d{2})[\s_\-]*")
버전패턴 = re.compile(r"[\s_\-(]*(?<![A-Za-z])[vV](?:er)?\.?\s*(\d{1,3})\)?")


def 버전분석(이름):
    """(묶음 열쇠, 주제, 버전 번호, 작성일 또는 None) / 버전 표기가 없으면 None"""
    작성일, 나머지 = None, 이름
    d, m = 이름속날짜(이름)
    if d and re.sub(r"[\s(\[]", "", 이름[:m.start()]) == "":
        작성일, 나머지 = d, re.sub(r"^[\s_)\]\-.]+", "", 이름[m.end():])
    찾음 = list(버전패턴.finditer(나머지))
    if 찾음:
        v = 찾음[-1]
        주제 = (나머지[:v.start()] + 나머지[v.end():]).strip(" _-()")
        번호 = int(v.group(1))
    elif 작성일 and re.search(r"[_\s\-](\d{1,2})$", 나머지):     # '260310 상임위 모니터링_1' 처럼 날짜로 시작할 때만
        끝 = re.search(r"[_\s\-](\d{1,2})$", 나머지)
        주제, 번호 = 나머지[:끝.start()].strip(" _-()"), int(끝.group(1))
    else:
        return None
    열쇠 = re.sub(r"[\s_\-()]", "", 주제)
    return (열쇠, 주제, 번호, 작성일) if 열쇠 else None


def 범위로(숫자들):
    조각, 시작 = [], None
    for i, n in enumerate(숫자들):
        if 시작 is None:
            시작 = n
        if i == len(숫자들) - 1 or 숫자들[i + 1] != n + 1:
            조각.append(f"v{시작}" if 시작 == n else f"v{시작}~v{n}")
            시작 = None
    return ", ".join(조각)


def 버전묶기(파일들):
    """이름에 버전 번호가 있는 같은 주제 파일 묶기 → ({파일: '최신'/'이전'}, [(주제, [(파일, 버전, 작성일)], 최신, [확인])])"""
    묶음 = {}
    for f in 파일들:
        a = 버전분석(f.stem)
        if a:
            묶음.setdefault(a[0], []).append((f, a))
    표시, 목록 = {}, []
    for 들 in 묶음.values():
        if len(들) < 2:
            continue
        저장일 = lambda x: 파일상태(x[0]).st_mtime
        들.sort(key=lambda x: (x[1][2], 저장일(x)))
        최신 = 들[-1]
        최고 = 최신[1][2]
        확인 = []
        같은버전 = [x for x in 들 if x[1][2] == 최고]
        if len(같은버전) > 1:
            확인.append(f"v{최고} 이 {len(같은버전)}개 있어요 (가장 늦게 저장한 것을 최신으로 봤어요)")
        늦은것 = max(들, key=저장일)
        if 늦은것[1][2] != 최고:
            확인.append(f"v{늦은것[1][2]} 이 v{최고} 보다 늦게 저장됐어요 → 고친 내용이 v{최고} 에 반영됐는지 확인")
        빠진 = sorted(set(range(1, 최고 + 1)) - {x[1][2] for x in 들})
        if 빠진:
            확인.append(f"없는 버전: {범위로(빠진)}")
        for x in 들:
            표시[x[0]] = "최신" if x is 최신 else "이전"
        목록.append((최신[1][1], [(x[0], x[1][2], x[1][3]) for x in 들], 최신[0], 확인))
    return 표시, 목록


# ═══════════════════════ 5. 내용으로 버전 후보 찾기 ═══════════════════════
내용버전기준 = 0.60
짧은글기준 = 80
버전비교제외 = {"양식", "실행파일"}
기간패턴 = re.compile(r"\d{1,2}\s*월|\(\s*\d{1,2}\s*\.\s*\d{1,2}\s*\.?\s*\)")
단계단어 = [(1, ["초안", "(안)"]), (2, ["수정", "검토", "보완"]), (3, ["최종", "확정", "제출"])]


def 두글자조각(글):
    글 = "".join(글.split())
    return frozenset(글[i:i + 2] for i in range(len(글) - 1))


def 유사도(a, b):
    if not (a or b):
        return 0.0
    if len(a) > len(b):
        a, b = b, a
    겹침 = len(a & b)                       # 합집합을 따로 만들지 않고 크기만 셈 (빠름)
    return 겹침 / (len(a) + len(b) - 겹침)


def 단계(이름):
    점수 = None
    for n, 단어들 in 단계단어:
        if any(w in 이름 for w in 단어들):
            점수 = n
    return 점수


def 내용버전찾기(파일들, 분류결과=None):
    """[{'순서': [(파일, 중복대상 또는 None)], '최신': 파일, '확인': [...], '유사도': 평균}]"""
    후보 = []
    for f in 파일들:
        분류 = (분류결과 or {}).get(f) or 분류하기(f)
        if 분류[0] in 버전비교제외:
            continue
        글, _ = 내용읽기(f)
        if not 글 or not 글.strip():
            continue
        줄들 = [l.strip() for l in 글.splitlines() if l.strip()]
        정규 = "".join(글.split())
        버전 = 버전분석(f.stem)
        후보.append({"f": f, "조각": 두글자조각(글), "정규": 정규, "길이": len(정규),
                     "기간": {re.sub(r"\s", "", m.group(0)) for m in 기간패턴.finditer(줄들[0])},
                     "저장": 파일상태(f).st_mtime, "단계": 단계(f.stem), "v": 버전[2] if 버전 else None})

    부모 = list(range(len(후보)))

    def 뿌리(i):
        while 부모[i] != i:
            부모[i] = 부모[부모[i]]
            i = 부모[i]
        return i

    후보.sort(key=lambda x: x["길이"])           # 길이 순으로 놓으면 너무 길이가 다른 짝은 바로 건너뛸 수 있어요
    for i in range(len(후보)):
        a = 후보[i]
        for j in range(i + 1, len(후보)):
            b = 후보[j]
            if a["길이"] < 0.5 * b["길이"]:            # 뒤로 갈수록 더 길기만 하니 여기서 끝
                break
            if a["기간"] and b["기간"] and a["기간"] != b["기간"]:
                continue
            if a["정규"] == b["정규"]:
                부모[뿌리(i)] = 뿌리(j)
                continue
            if a["길이"] < 짧은글기준:
                continue
            if 뿌리(i) == 뿌리(j):                    # 이미 한 묶음이면 다시 비교할 필요 없음
                continue
            작, 큰 = sorted((len(a["조각"]), len(b["조각"])))
            if 작 < 내용버전기준 * 큰:                   # 겹쳐도 기준에 못 미치는 짝
                continue
            if 유사도(a["조각"], b["조각"]) >= 내용버전기준:
                부모[뿌리(i)] = 뿌리(j)

    묶음 = {}
    for i, x in enumerate(후보):
        묶음.setdefault(뿌리(i), []).append(x)

    결과 = []
    for 들 in 묶음.values():
        if len(들) < 2:
            continue
        같은글 = {}
        for x in 들:
            같은글.setdefault(x["정규"], []).append(x)
        대표들, 중복 = [], {}
        for 무리 in 같은글.values():
            무리.sort(key=lambda x: x["저장"])
            대표들.append(무리[-1])
            for x in 무리[:-1]:
                중복[x["f"]] = 무리[-1]["f"]
        줄 = sorted(대표들, key=lambda x: x["저장"])
        늦은 = 줄[-1]
        먼저최종 = [x for x in 줄[:-1] if x["단계"] == 3]
        if 먼저최종 and (늦은["단계"] or 0) < 3 and len(줄) > 2:
            가장닮은 = max(줄[:-1], key=lambda x: 유사도(x["조각"], 늦은["조각"]))
            if 가장닮은 not in 먼저최종:
                줄.remove(늦은)
                줄.insert(줄.index(가장닮은), 늦은)
        최신 = 줄[-1]
        확인 = []
        늦은 = max(대표들, key=lambda x: x["저장"])
        if 늦은 is not 최신:
            확인.append(f"'{늦은['f'].name}' 이 가장 늦게 저장됐지만 내용상 {줄.index(늦은) + 1}번째 버전이에요"
                      f" → 나중에 고친 내용이 최신본에 반영됐는지 확인")
        for x in 줄[:-1]:
            if x["단계"] == 3:
                확인.append(f"이름에 '최종'·'확정'이 있는 '{x['f'].name}' 뒤에도 고친 파일이 있어요")
        for f, 원본 in 중복.items():
            확인.append(f"'{f.name}' 은 '{원본.name}' 과 내용이 똑같아요 (중복)")
        if len(줄) == 1:
            확인.append("모두 내용이 똑같은 중복 파일이에요")
        순서 = []
        for x in 줄:
            순서 += [(d, x["f"]) for d, 원본 in 중복.items() if 원본 == x["f"]]
            순서.append((x["f"], None))
        평균 = (sum(유사도(줄[i]["조각"], 줄[i + 1]["조각"]) for i in range(len(줄) - 1)) / (len(줄) - 1)
              if len(줄) > 1 else 1.0)
        결과.append({"순서": 순서, "최신": 최신["f"], "확인": 확인, "유사도": 평균})
    결과.sort(key=lambda g: -len(g["순서"]))
    return 결과


def 버전번호정하기(파일들, 버전목록, 내용후보):
    """{파일: (번호, 어디서)}  ① 이름의 버전 묶음 → ② 내용 후보의 순서 → ③ 이름의 버전 → ④ 1"""
    결과 = {}
    for _, 들, _, _ in 버전목록:
        for f, n, _ in 들:
            결과[f] = (n, "이름")
    for g in 내용후보:
        대표번호, 번호 = {}, 0
        for f, 원본 in g["순서"]:
            if 원본 is None:
                번호 += 1
                대표번호[f] = 번호
        for f, 원본 in g["순서"]:
            결과.setdefault(f, (대표번호[원본 or f], "내용 후보"))
    for f in 파일들:
        if f not in 결과:
            a = 버전분석(f.stem)
            결과[f] = (a[2], "이름") if a else (1, "기본")
    return 결과


# ═══════════════════════ 6. 새 이름 만들기 ═══════════════════════
형식이름 = {".hwp": "한글", ".hwpx": "한글", ".docx": "워드", ".doc": "워드", ".xlsx": "엑셀", ".xls": "엑셀",
            ".pptx": "파워포인트", ".ppt": "파워포인트", ".txt": "텍스트", ".pdf": "PDF",
            ".png": "그림", ".jpg": "그림", ".jpeg": "그림", ".gif": "그림", ".bmp": "그림"}
주제최대 = 20
기존이름최대 = 40
일반제목 = {"보도자료", "보도참고자료", "해명자료", "메모", "회의록", "질의요지", "답변",
            "국회서면질의답변서", "국정감사서면질의답변서"}
메타줄 = re.compile(r"^(배포|보도시점|질의의원|질의일자|담당|문의|일시|장소|참석|\(단위|작성|마지막갱신)")


def 이름에못쓰는글자빼기(글):
    return re.sub(r'[\\/:*?"<>|\s]', "", 글)


def 문서속성작성일(path):
    """워드·엑셀·파워포인트 안에 저장된 '만든 날짜'"""
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("docProps/core.xml").decode("utf-8")
        m = re.search(r"<dcterms:created[^>]*>([^<]+)<", xml)
        if m:
            값 = m.group(1).strip()
            d = datetime.strptime(값[:19], "%Y-%m-%dT%H:%M:%S")
            return d + timedelta(hours=9) if 값.endswith("Z") else d
    except (KeyError, zipfile.BadZipFile, OSError, ValueError):
        pass
    return None


def 날짜정하기(파일):
    """(날짜, 출처)  ① 이름 속 날짜 → ② 문서 속성의 만든 날짜 → ③ 수정한 날짜"""
    d, _ = 이름속날짜(파일.stem)
    if d:
        return d, "이름"
    if 파일.suffix.lower() in (".docx", ".xlsx", ".pptx"):
        d = 문서속성작성일(파일)
        if d:
            return d, "문서 속성"
    return datetime.fromtimestamp(파일상태(파일).st_mtime), "수정한 날짜"


def 주제다듬기(글):
    for p in 개인정보패턴:
        글 = p.sub("", 글)
    글 = 이름에못쓰는글자빼기(글).strip("._-")[:주제최대]
    if 글.count("(") > 글.count(")"):
        글 = 글[:글.rfind("(")]
    return 글.strip("._-")


def 주제뽑기(파일, 글, 분류):
    _, m = 이름속날짜(파일.stem)
    이름만 = (파일.stem[:m.start()] + 파일.stem[m.end():]) if m else 파일.stem
    이름주제 = 주제다듬기(이름만) or "제목없음"
    if 분류 == "개인정보":
        return "개인정보포함"
    for i, 줄 in enumerate([l.strip() for l in (글 or "").splitlines() if l.strip()][:10]):
        깨끗 = re.sub(r"^[\s□○●◦①②③④⑤⑥⑦⑧⑨\-–※·]+", "", 줄).strip()
        압축 = 이름에못쓰는글자빼기(깨끗)
        if len(압축) < (2 if i == 0 else 4) or 메타줄.match(압축) or "|" in 줄:
            continue
        if 분류 != "양식" and 압축 in 일반제목:
            continue
        깨끗 = re.split(r"(?<!\d)\.\s|,(?!\d{3})|[…?]|\s-\s", 깨끗)[0]
        주제 = 주제다듬기(깨끗)
        if len(주제) >= 2:
            return 주제
    return 이름주제


def 요청처찾기(글):
    if not 글:
        return ""
    for 패턴 in [r"(?:요청|제출)\s?(?:기관|처|부서)\s?[:：]\s?([^\s,/·]{2,15})",
                 r"([가-힣]{1,6})\s?의원실"]:
        m = re.search(패턴, 글)
        if m:
            값 = m.group(1)
            return 이름에못쓰는글자빼기(값 if "의원실" not in 패턴 else 값 + "의원실")[:15]
    return ""


def 기한찾기(글):
    if not 글:
        return ""
    for 패턴 in [r"(?:제출\s?기한|기한|마감)\s?[:：]?\s?(?:20\d{2}[.\-]\s?)?(\d{1,2})[.\-]\s?(\d{1,2})",
                 r"(?<![\d.])(\d{1,2})\.\s?(\d{1,2})\.?\s?(?:\([월화수목금토일]\))?\s?까지",
                 r"~\s?(\d{1,2})\.\s?(\d{1,2})"]:
        m = re.search(패턴, 글)
        if m and 1 <= int(m.group(1)) <= 12 and 1 <= int(m.group(2)) <= 31:
            return f"(~{int(m.group(1))}.{int(m.group(2))})"
    return ""


def 이름만들기(날짜, 내용, 버전, 기존이름="", 요청처="", 기한="", 확장자=""):
    """설정의 이름 형식에 값을 넣어 새 이름을 만들어요. 빈 칸은 구분자와 함께 빠져요."""
    날짜글 = 날짜.strftime("%y%m%d" if 설정["날짜자릿수"] == 6 else "%Y%m%d")
    표기 = 설정["버전표기"]
    버전글 = f"v{버전}" if 표기 == "v1" else (f"V{버전}" if 표기 == "V1" else str(버전))
    형식 = 설정["이름형식"]
    구분자 = "-" if "}-{" in 형식 else "_"
    값 = {"{날짜}": 날짜글, "{내용}": 내용, "{버전}": 버전글, "{요청처}": 요청처, "{기한}": 기한}
    이름 = 형식
    for k, v in 값.items():
        이름 = 이름.replace(k, v)
    이름 = re.sub(r"([_\-])[_\-]+", r"\1", 이름).strip("_-")
    if 설정["기존이름붙이기"] and 기존이름:
        이름 += 구분자 + 기존이름[:기존이름최대].strip()
    return 이름[:150] + 확장자


# ═══════════════════════ 7. 폴더 정하기 ═══════════════════════
def 연도글(날짜, 차=0):
    """차: 문서 연도보다 몇 해 앞·뒤 폴더로 (결산 -1, 예산 편성 +1)"""
    y = 날짜.year + 차
    표기 = 설정["연도표기"]
    return f"{y}년" if 표기 == "2026년" else (f"{y % 100:02d}년" if 표기 == "26년" else str(y))


def 분류경로(분류, 파일, 글):
    """대분류부터 아래로 내려가며 맞는 하위 분류를 찾아요 (설정의 '분류깊이' 까지).
    → [(폴더 이름, 원래 이름, 왜, 분류 노드)]   첫 칸이 대분류.
    2단계는 제목(파일 이름·첫 3줄)에서 먼저 찾고 없으면 본문 전체에서, 3단계부터는 제목에서만 찾아요."""
    c = settings.분류찾기(설정, 분류)
    깊이한도 = 설정["분류깊이"]
    결과 = [(분류폴더이름(분류), 분류이름(분류), "", c)]
    if not c or 깊이한도 < 2:
        return 결과
    if 분류 == "양식":
        순위 = 순위매기기(점수매기기(파일.stem + "\n" + (글 or ""), 키워드규칙(), 제목=파일.stem))
        이름 = 분류이름(순위[0]) if 순위 else "기타"
        return 결과 + [(이름, 이름, "어떤 업무의 양식인지", None)]
    노드 = c
    if not c["하위"]:
        자리 = 자리찾기(분류)                 # 다른 분류 안의 폴더로 들어가면, 더 아래는 그 폴더의 하위 분류로 찾아요
        if 자리 and 자리[1][-1]["하위"]:
            노드 = 자리[1][-1]
        elif not c.get("형식폴더", True):
            return 결과
        else:
            이름 = 형식이름.get(파일.suffix.lower(), "기타형식")
            return 결과 + [(이름, 이름, "파일 형식", None)]
    줄들 = [l.strip() for l in (글 or "").splitlines() if l.strip()]
    제목범위 = " ".join(줄들[:3]) + " " + 파일.stem
    번호 = [대분류번호(분류)]
    단계 = 1
    while 단계 < 깊이한도 and 노드["하위"]:
        찾음 = None
        for 범위 in ((제목범위, 글 or "") if 단계 == 1 else (제목범위,)):
            for i, s, 연도노드 in 펼친하위(노드):
                w = next((w for w in s["단어"] if w and w in 범위), None)
                if w:
                    찾음 = (i, s, 연도노드, w, 범위 is 제목범위)
                    break
            if 찾음:
                break
        if not 찾음:
            결과.append((None, None, "더 아래 단계는 맞는 단어가 없어 여기까지", None))
            break
        i, 노드, 연도노드, w, 제목에서 = 찾음
        if 연도노드 is not None:
            결과.append((노드폴더(연도노드), None, "", 연도노드))
        번호.append(str(i + 1))
        단계 += 1
        결과.append((표시이름(".".join(번호), 노드["폴더이름"]), 번호떼기(노드["폴더이름"]),
                     f"{'제목' if 제목에서 else '본문'}에 '{w}'", 노드))
    return 결과


def 연도넣기(부분, 날짜, 차=0):
    위치 = 설정["연도위치"]
    if 위치 is None or 위치 < 0:
        return 부분
    return 부분[:위치] + [연도글(날짜, 차)] + 부분[위치:]


def 분류연도넣기(분류, 부분, 노드들, 날짜):
    """분류마다 연도 폴더를 넣을지(연도: False / 연도없음), 몇 해 앞·뒤로 할지(연도차) 따져서 넣어요.
    폴더트리처럼 분류 안에 연도 폴더가 단계로 있으면 그 자리에 문서 연도(± 그 연도 폴더의 수)를 넣어요."""
    c = settings.분류찾기(설정, 분류) or {}
    끔 = 설정["연도위치"] is None or 설정["연도위치"] < 0
    if any(x.startswith(연도자리) for x in 부분):
        return [x for x in 부분 if not x.startswith(연도자리)] if 끔 else \
            [연도글(날짜, int(x[len(연도자리):])) if x.startswith(연도자리) else x for x in 부분]
    if 연도폴더있음(c):                  # 아래 단계를 못 찾았을 때: 올해 연도 폴더까지 (00_기본자료로 가면 연도 없이)
        if 끔 or any(n.get("연도없음") for n in 노드들) or len(부분) > 1:
            return 부분
        return 부분[:1] + [연도글(날짜)] + 부분[1:]
    if c.get("연도", True) is False or any(n.get("연도없음") for n in 노드들):
        return 부분
    return 연도넣기(부분, 날짜, sum(int(n.get("연도차", 0) or 0) for n in 노드들))


def 전체경로(분류, 부분, 노드들, 날짜):
    """상위 폴더 + 연도 폴더까지 넣은 정리한 곳 아래 경로.
    다른 분류 안의 폴더로 들어가는 분류(예: '계획' → 02_사업1 › 01_사업계획)는 그 분류와 똑같은 자리에 연도 폴더를 넣어요."""
    자리 = 자리찾기(분류)
    if 자리:
        주인, 지남 = 자리
        주인부분 = [분류폴더이름(주인["id"])] + [노드폴더(n) for n in 지남[:-1]] + 부분
        return 상위폴더(주인["id"]) + 분류연도넣기(주인["id"], 주인부분, [주인] + 지남 + list(노드들[1:]), 날짜)
    return 상위폴더(분류) + 분류연도넣기(분류, 부분, 노드들, 날짜)


def 글자만조각(글):
    글 = re.sub(r"[^가-힣A-Za-z]", "", 글)
    return {글[i:i + 2] for i in range(len(글) - 1)}


def 폴더이름정리(이름):
    return re.sub(r"^[\s\d._\-=☆★()]+", "", 이름)


def 붙여쓰기(글):
    return re.sub(r"\s", "", 글 or "")


def 폴더학습(루트, 깊이=4):
    """'내 기존 폴더에 맞춰 넣기' 용: 기존 폴더 이름과 그 안 파일 이름을 익혀 둬요."""
    후보 = []

    def 둘러(d, rel, 단계):
        try:
            하위 = sorted(p for p in d.iterdir() if p.is_dir())
        except OSError:
            return
        for c in 하위:
            if c.name.startswith(".") or c.name == 설정["확인필요폴더이름"]:
                continue
            이름들 = []                            # 바로 안의 파일 이름 + 하위 폴더 이름 (하위 폴더 속 파일은 하위 폴더 몫)
            try:
                for i, f in enumerate(c.iterdir()):
                    if i > 400:
                        break
                    이름들.append(f.stem if f.is_file() else 폴더이름정리(f.name))
            except OSError:
                pass
            이름 = 폴더이름정리(c.name)
            후보.append({"rel": rel + [c.name], "이름글": 붙여쓰기(이름), "파일글": 붙여쓰기(" ".join(이름들)),
                         "위글": 붙여쓰기(" ".join(폴더이름정리(x) for x in rel)),     # 거쳐 온 위 폴더 이름들
                         "연도": [int(m.group(1)) for x in rel + [c.name] if (m := 번호연도폴더.fullmatch(x))],
                         "이름조각": 글자만조각(이름)})
            if 단계 < 깊이:
                둘러(c, rel + [c.name], 단계 + 1)

    if 루트.exists():
        둘러(루트, [], 1)
    조각df = Counter()
    for h in 후보:
        조각df.update(h["이름조각"])
    n = len(후보)
    return {"후보": 후보, "n": n, "조각idf": {b: log((n + 1) / (c + 0.5)) for b, c in 조각df.items()}}


번호연도폴더 = re.compile(r"(?:\d+[_.]\s*)?(\d{4})년?")      # 2026년 · 02_2026년 · 2026
기존폴더기준 = 2.0      # 이 점수보다 낮으면 '확인필요\분류못함' 으로
흔한조각 = {"자료", "보고", "결과", "현황", "관련", "검토", "추진", "방안", "문서", "기타", "업무", "장애", "애인"}


def 기존폴더찾기(학습, 파일, 글, 분류, 소분류들=(), 날짜=None, 연도차=0):
    """파일에 나온 분류 단어가 어느 기존 폴더(이름 > 안의 파일 이름 · 위 폴더 이름)에 있는지 + 제목과 폴더 이름이 닮았는지.
    연도 폴더(02_2026년 …) 아래에 있는 폴더는 문서 연도(+연도차)와 같은 해 쪽을 골라요."""
    후보 = 학습["후보"]
    if not 후보:
        return None, 0.0
    줄들 = [l for l in (글 or "").splitlines() if l.strip()]
    제목부 = 붙여쓰기(파일.stem + " ".join(줄들[:3]))
    본문 = 붙여쓰기((글 or "")[:4000])
    무게 = {}
    for _, 단어들 in 키워드규칙():
        for w in 단어들:
            w = 붙여쓰기(w)
            if len(w) >= 2:
                if w in 제목부:
                    무게[w] = max(무게.get(w, 0), 3)
                elif w in 본문:
                    무게[w] = max(무게.get(w, 0), 1)
    for w in 분류이름(분류).split("·") + [분류] + [x for x in 소분류들 if x]:
        w = 붙여쓰기(w)
        if len(w) >= 2:
            무게[w] = max(무게.get(w, 0), 2)
    단어df = {w: sum(1 for h in 후보 if w in h["이름글"] or w in h["파일글"]) for w in 무게}
    c = settings.분류찾기(설정, 분류)
    기대이름 = 붙여쓰기(폴더이름정리(c["폴더이름"])) if c and c["id"] not in ("기타", "양식") else ""
    기대위 = [붙여쓰기(폴더이름정리(x)) for x in 상위폴더(분류)] if 기대이름 else []
    제목조각 = 글자만조각(파일.stem + " ".join(줄들[:2])) - 흔한조각
    최선, 최고, 점수 = None, 0.0, {}
    for h in 후보:
        s = 0.0
        for w, 무 in 무게.items():
            if not 단어df[w]:
                continue
            희귀 = log((학습["n"] + 1) / (단어df[w] + 0.5))
            if w in h["이름글"]:
                s += 무 * 2 * 희귀
            elif w in h["파일글"] or w in h.get("위글", ""):
                s += 무 * 희귀
        s += 1.5 * sum(학습["조각idf"][b] for b in 제목조각 & h["이름조각"])
        s *= 1 + 0.05 * (len(h["rel"]) - 1)         # 더 안쪽 폴더가 맞으면 조금 더 쳐줘요 (더 내려갈지는 아래에서 따로)
        if 기대이름 and 기대이름 in h.get("위글", "") + h["이름글"]:      # 판단한 분류의 폴더(예: 01_업무보고) 안쪽이면 더 쳐줘요
            s *= 2 if all(x in h.get("위글", "") for x in 기대위) else 1.4  # 그 위 폴더(09_부서공통)까지 같으면 더
        if 날짜 is not None and h.get("연도"):
            s *= 1 if 날짜.year + 연도차 in h["연도"] else 0.8       # 문서 연도와 다른 연도 폴더는 덜 쳐줘요
        점수[tuple(h["rel"])] = s
        if s > 최고:
            최선, 최고 = h["rel"], s
    # 위 폴더는 안의 폴더 이름 덕분에 점수를 얻기도 해요 → 바로 안의 폴더가 거의 비슷하게 맞으면 그쪽으로 내려가요
    while 최선:
        아래 = [(v, k) for k, v in 점수.items() if len(k) == len(최선) + 1 and list(k[:-1]) == list(최선)]
        v, k = max(아래, default=(0, None))
        if not k or v < 최고 * 0.8:
            break
        최선, 최고 = list(k), max(최고, v)
    return (최선, 최고) if 최고 >= 기존폴더기준 else (None, 최고)


def 연도폴더이름맞추기(부분, 보낼=None):
    """정리한 곳에 '02_2026년' 처럼 번호 붙은 연도 폴더가 이미 있으면 '2026년' 대신 그 이름을 써요.
    없고 옆에 번호 붙은 연도 폴더만 있으면(02_2026년 · 03_2027년) 다음 번호로 만들어요(04_2028년) — 폴더트리_v4 규칙."""
    try:
        위치 = Path(보낼 or 설정["보낼폴더"])
    except TypeError:
        return 부분
    결과 = []
    for x in 부분:
        m = re.fullmatch(r"(\d{4})년?|(\d{2})년", x)
        if m and 위치.is_dir():
            try:
                형제 = [p.name for p in 위치.iterdir() if p.is_dir()]
            except OSError:
                형제 = []
            같은 = next((n for n in 형제 if re.fullmatch(rf"\d+[_.]\s*{re.escape(x)}", n)), None)
            번호연도 = [(int(a), b) for n in 형제 if (mm := re.fullmatch(r"(\d+)[_.]\s*(\d{2,4})년?", n)) for a, b in [mm.groups()]]
            if 같은:
                x = 같은
            elif 번호연도 and m.group(1) and all(len(b) == 4 and int(b) < int(m.group(1)) for _, b in 번호연도):
                x = f"{max(a for a, _ in 번호연도) + 1:02d}_{x}"
        결과.append(x)
        위치 = 위치 / x
    return 결과


def 폴더부분정하기(f, 분류, 글, 날짜, 버전표시, 학습):
    """→ (폴더 이름들, 확인필요인지, 폴더 설명)"""
    확인 = 설정["확인필요폴더이름"]
    if 분류 in settings.확인필요종류:
        c = settings.분류찾기(설정, 분류)
        이름 = c["폴더이름"] if c else 분류
        if 상위폴더(분류):
            return 상위폴더(분류) + [이름], True, "자동으로 분류하지 않고 " + " › ".join(상위폴더(분류) + [이름]) + " 폴더로"
        return [확인, 이름], True, "자동으로 분류하지 않고 확인필요 폴더로"
    경로 = 분류경로(분류, f, 글)
    멈춤 = ""
    if 경로[-1][0] is None:
        멈춤 = "  — " + 경로.pop()[2]
    if 설정["분류방식"] == "기존폴더":
        연도차 = sum(x[3]["연도폴더"] for x in 경로 if 연도노드인가(x[3]))
        rel, 점 = 기존폴더찾기(학습, f, 글, 분류, [x[1] for x in 경로[1:] if x[1]], 날짜, 연도차)
        if not rel:
            c = settings.분류찾기(설정, "분류못함")
            return [확인, c["폴더이름"] if c else "분류못함"], True, "비슷한 기존 폴더를 찾지 못해 확인필요 폴더로"
        이미연도 = any(번호연도폴더.fullmatch(x) for x in rel)       # 02_2026년 › … 처럼 이미 연도 폴더 안이면 또 만들지 않아요
        부분 = list(rel) + ([연도글(날짜)] if 설정["기존폴더_연도폴더"] and not 이미연도 else [])
        설명 = f"기존 폴더 중 이름·안의 파일이 가장 비슷한 곳 (닮은 정도 {점:.1f})"
    else:
        부분 = 연도폴더이름맞추기(전체경로(분류, [x[0] for x in 경로], [x[3] for x in 경로 if x[3]], 날짜))
        설명 = " › ".join(상위폴더(분류) + [x[0] + (f" ({x[2]})" if x[2] else "") for x in 경로]) + 멈춤
    if 설정["이전버전따로"] and 버전표시.get(f) == "이전":
        부분.append("이전버전")
    return 부분, False, 설명


# ═══════════════════════ 8. 정리 계획 세우기 ═══════════════════════
def 건너뛸이유(f):
    """정리하면 안 되는 파일 (시스템·바로가기·작업 중 임시 파일 등)"""
    이름 = f.name
    if 이름.lower() in 건너뛸이름 or 이름.startswith("~$") or 이름.startswith("."):
        return "시스템·임시 파일"
    if f.suffix.lower() in 건너뛸확장자:
        return "바로가기·임시·내려받는 중인 파일"
    속성 = getattr(파일상태(f), "st_file_attributes", 0)
    if 속성 & 0x6:
        return "숨김·시스템 파일"
    return None


def 진행중이유(f, 잠금들, 지금):
    for 잠금 in 잠금들:                       # 한글·오피스가 열어 둔 파일 옆에는 '~$…' 파일이 생겨요
        if len(잠금) > 2 and f.name.endswith(잠금[2:]):
            return "지금 열려 있는 파일"
    if 설정["진행중제외"]:
        for 표 in 설정["진행중표시"]:
            if 표 and 표 in f.name:
                return f"진행 중 표시('{표}')가 있는 파일"
        일수 = 설정["진행중일수"]
        if 일수 > 0 and datetime.fromtimestamp(파일상태(f).st_mtime) > 지금 - timedelta(days=일수):
            return f"최근 {일수}일 안에 고친 파일(진행 중일 수 있음)"
    return None


def 안쪽인가(p, 바깥):
    try:
        p.resolve().relative_to(바깥)
        return True
    except ValueError:
        return False


def 정리할파일목록(폴더, 보낼):
    """'하위 폴더 포함'이면 하위 폴더 속 파일까지 (단, 정리한 곳·숨김 폴더 안은 빼요)"""
    if not 설정["하위폴더포함"]:
        return [p for p in sorted(폴더.iterdir()) if p.is_file()]
    결과 = []
    보낼 = 보낼.resolve()
    for 뿌리, 폴더들, 파일들 in os.walk(폴더):
        뿌리 = Path(뿌리)
        폴더들[:] = sorted(d for d in 폴더들 if not d.startswith(".") and not 안쪽인가(뿌리 / d, 보낼)
                       and not (getattr((뿌리 / d).stat(), "st_file_attributes", 0) & 0x6))
        결과 += [뿌리 / f for f in sorted(파일들)]
    return 결과


def 진행중폴더이유(f, 정리할곳):
    """하위 폴더까지 정리할 때: '☆ 진행중' 같은 표시가 붙은 폴더 안의 파일은 그대로"""
    if not 설정["진행중제외"] or f.parent == 정리할곳:
        return None
    for 부분 in f.parent.relative_to(정리할곳).parts:
        for 표 in 설정["진행중표시"]:
            if 표 and 표 in 부분:
                return f"진행 중 표시가 있는 폴더('{부분}') 안의 파일"
    return None


경로최대 = 250          # 윈도우는 전체 경로가 260자를 넘으면 파일을 못 옮겨요 (같은 이름이 있을 때 붙는 ' (2)' 몫 여유)


def 경로길이맞추기(보낼, 부분, 새이름):
    """폴더가 깊어져 전체 경로가 너무 길면 새 이름 뒤쪽을 줄여요."""
    폴더 = len(str(Path(보낼).joinpath(*부분))) + 1
    남는 = 경로최대 - 폴더
    if len(새이름) <= 남는:
        return 새이름
    확장자 = Path(새이름).suffix
    줄인 = Path(새이름).stem[:max(남는 - len(확장자), 12)].rstrip(" ._-")
    return 줄인 + 확장자


버전설명 = {"이름": "파일 이름의 버전 표기에서", "내용 후보": "내용이 비슷한 파일들과 비교해서 정함",
            "기본": "버전 표기가 없어 1로"}


def 계획세우기(정리할폴더=None, 보낼폴더=None, 진행=None):
    """정리 계획을 세워요(아무것도 바꾸지 않음).
    돌려주는 값: {'항목': [...], '제외': [(파일, 이유)], '버전목록', '내용후보', '보낼폴더', '경고': [...]}"""
    global _상태캐시
    _상태캐시 = {}
    try:
        return _계획세우기(정리할폴더, 보낼폴더, 진행)
    finally:
        _상태캐시 = None


def _계획세우기(정리할폴더, 보낼폴더, 진행):
    설정다시읽기()
    정리할 = [Path(p) for p in (정리할폴더 or 설정["정리할폴더"])]
    보낼 = Path(보낼폴더 or 설정["보낼폴더"])
    지금 = datetime.now()
    파일들, 제외, 경고 = [], [], []
    본파일 = set()
    for 폴더 in 정리할:
        if not 폴더.exists():
            경고.append(f"정리할 폴더가 없어요: {폴더}")
            continue
        목록 = 정리할파일목록(폴더, 보낼)
        잠금들 = {}
        for p in 목록:
            if p.name.startswith("~$"):
                잠금들.setdefault(p.parent, []).append(p.name)
        for f in 목록:
            if f in 본파일:                        # 정리할 곳이 서로 겹쳐도 한 번만
                continue
            본파일.add(f)
            이유 = 건너뛸이유(f)
            if 이유:
                if 이유 != "시스템·임시 파일" and 이유 != "숨김·시스템 파일":
                    제외.append((f, 이유))
                continue
            이유 = 진행중이유(f, 잠금들.get(f.parent, []), 지금) or 진행중폴더이유(f, 폴더)
            if 이유:
                제외.append((f, 이유))
            else:
                파일들.append(f)

    판단 = {}
    with ThreadPoolExecutor(max_workers=min(8, (os.cpu_count() or 2) + 2)) as 풀:   # 여러 파일을 한꺼번에 읽어요
        미래들 = {풀.submit(분류판단, f): f for f in 파일들}
        for i, 미래 in enumerate(as_completed(미래들)):
            f = 미래들[미래]
            판단[f] = 미래.result()
            if 진행:
                진행(i + 1, len(파일들), f.name)
    분류결과 = {f: (r["분류"], r["이유"], r["표시"]) for f, r in 판단.items()}
    버전표시, 버전목록 = 버전묶기(파일들)
    내용후보 = 내용버전찾기(파일들, 분류결과)
    버전번호 = 버전번호정하기(파일들, 버전목록, 내용후보)
    학습 = 폴더학습(보낼) if 설정["분류방식"] == "기존폴더" else None
    if 설정["분류방식"] == "기존폴더" and not (학습 and 학습["후보"]):
        경고.append(f"'내 기존 폴더에 맞춰 넣기'인데 보낼 폴더에 하위 폴더가 없어요: {보낼}")

    항목들 = []
    for f in 파일들:
        분류, 이유, 표시 = 분류결과[f]
        점수 = 판단[f]["점수"]
        글, _ = 내용읽기(f)
        날짜, 날짜출처 = 날짜정하기(f)
        if (설정["보관기간확인"] and 분류 not in settings.확인필요종류
                and 날짜 < 지금 - timedelta(days=365.25 * 설정["보관기간년"])):
            이유 = (f"{날짜:%Y.%m.%d} 문서라 보관기간 {설정['보관기간년']}년이 지나 따로 둠"
                  f" (내용으로는 '{분류이름(분류)}')")
            분류 = "보관기간경과"
        if 버전표시.get(f) == "이전":
            표시 += "🕘"
        elif 버전표시.get(f) == "최신":
            표시 += "🆕"
        v, 버전출처 = 버전번호[f]
        if 버전출처 == "내용 후보":
            표시 += "🔎"
        그대로 = 설정["날짜로시작하면그대로"] and 날짜로시작(f.stem)
        if 그대로:
            새이름 = f.name
        else:
            새이름 = 이름만들기(날짜, 주제뽑기(f, 글, 분류), v, f.stem, 요청처찾기(글), 기한찾기(글), f.suffix)
        부분, 확인필요, 폴더설명 = 폴더부분정하기(f, 분류, 글, 날짜, 버전표시, 학습)
        새이름 = 경로길이맞추기(보낼, 부분, 새이름)
        if 확인필요 and 분류 not in settings.확인필요종류:
            이유 += " · 맞는 기존 폴더가 없어 확인필요로"
        자세히 = [f"분류   {분류이름(분류)}  ←  {이유}"]
        if 점수:
            자세히.append("        분류별 점수: " + " · ".join(f"{분류이름(k)} {n}" for k, n in 점수.items())
                         + "   (그 분류의 단어가 나온 횟수, 첫 줄(제목)은 3배)")
        자세히.append(f"폴더   {폴더설명}")
        if 그대로:
            자세히.append("이름   이미 날짜로 시작하는 이름이라 바꾸지 않음")
        else:
            자세히.append(f"이름   날짜는 {날짜출처 if 날짜출처 != '이름' else '파일 이름'}에서 ({날짜:%Y.%m.%d}), "
                         f"버전 v{v}은 {버전설명.get(버전출처, 버전출처)}")
        if 버전표시.get(f):
            자세히.append(f"버전   이름이 같은 주제의 파일 중 {'가장 최신' if 버전표시[f] == '최신' else '이전'} 버전")
        항목들.append({"파일": f, "분류": 분류, "분류이름": 분류이름(분류), "이유": 이유, "표시": 표시,
                       "폴더부분": 부분, "새이름": 새이름, "날짜": 날짜, "날짜출처": 날짜출처,
                       "버전": v, "버전출처": 버전출처, "확인필요": 확인필요, "포함": True,
                       "자세히": "\n".join(자세히)})
    return {"항목": 항목들, "제외": 제외, "버전목록": 버전목록, "내용후보": 내용후보,
            "보낼폴더": 보낼, "정리할폴더": [str(p) for p in 정리할], "경고": 경고}


def 겹치지않는이름(목적지):
    if not 목적지.exists():
        return 목적지
    n = 2
    while True:
        후보 = 목적지.with_name(f"{목적지.stem} ({n}){목적지.suffix}")
        if not 후보.exists():
            return 후보
        n += 1


def 실행하기(계획, 작업="이동", 진행=None):
    """계획에서 '포함'된 항목만 옮기거나 복사하고, 한 줄씩 기록해요. → (실행번호, 성공 수, [실패])
    작업: '이동' / '복사' / '바로가기' (옮기고 원래 자리에 바로가기를 남김)"""
    import movelog
    import shortcut
    번호 = movelog.새실행번호()
    목적루트 = 계획["보낼폴더"]
    대상 = [h for h in 계획["항목"] if h["포함"]]
    성공, 실패 = 0, []
    지문들 = movelog.지문여럿([h["파일"] for h in 대상])      # 내용 지문은 미리 한꺼번에 (여러 파일 동시에)
    with movelog.기록장() as 장:
        for i, h in enumerate(대상):
            if 진행:
                진행(i + 1, len(대상), h["파일"].name)
            파일 = h["파일"]
            목적 = 목적루트.joinpath(*h["폴더부분"])
            행 = {"실행번호": 번호, "작업": 작업, "파일 이름": 파일.name, "분류": h["분류이름"],
                 "원래 위치": str(파일), "목적 폴더": str(목적루트), "판단 이유": h["이유"], "표시": h["표시"]}
            try:
                정보 = 파일.stat()
                미리 = 지문들.get(파일)                        # (그때 수정 시각, 지문) 또는 None
                if 미리 and 미리[0] == 정보.st_mtime_ns:
                    지문 = 미리[1]
                else:
                    지문 = movelog.지문(파일)                  # 미리 못 구했거나 그 사이 고쳐졌으면 다시 (오류면 실패로 기록)
                행.update({"크기(바이트)": 정보.st_size,
                          "수정한 날짜": f"{datetime.fromtimestamp(정보.st_mtime):%Y-%m-%d %H:%M}",
                          "지문": 지문})
                목적.mkdir(parents=True, exist_ok=True)
                새위치 = 겹치지않는이름(목적 / h["새이름"])
                if 작업 == "복사":
                    shutil.copy2(파일, 새위치)
                else:
                    shutil.move(str(파일), str(새위치))
                행.update({"새 위치": str(새위치), "결과": "완료"})
                if 작업 == "바로가기":                       # 옮긴 뒤 원래 자리에 새 위치를 가리키는 바로가기를 둬요
                    try:
                        링크 = 겹치지않는이름(shortcut.이름(파일))
                        shortcut.만들기(링크, 새위치, f"칼퇴비서가 옮긴 파일: {새위치}")
                        행["바로가기"] = str(링크)
                    except OSError as e:                     # 파일은 옮겨졌으니 '완료'로 둬요 (되돌리기 되게)
                        행["판단 이유"] += f" · 바로가기 못 만듦({e})"
                        실패.append(f"{파일.name}: 옮겼지만 바로가기를 못 만듦 ({e})")
                성공 += 1
            except OSError as e:
                행["결과"] = f"실패: {e}"
                실패.append(f"{파일.name}: {e}")
            행["시각"] = f"{datetime.now():%Y-%m-%d %H:%M:%S}"
            장.적기(행)
    return 번호, 성공, 실패


# ═══════════════════════ 9. 폴더 이름 바꾸기 (계속 적용) ═══════════════════════
연도폴더모양 = re.compile(r"^(?:\d+[_.]\s*)?(?:20\d{2}년?|\d{2}년)$")     # 2026년 · 26년 · 02_2026년


def 확인필요폴더찾기(옛이름, id=None):
    위 = 상위폴더(id) if id else []
    p = Path(설정["보낼폴더"]).joinpath(*(위 or [설정["확인필요폴더이름"]])) / 옛이름
    return [p] if p.is_dir() else []


def 빈폴더트리(날짜=None):
    """분류 설정대로 만들 폴더들 (정리한 곳 기준 상대 경로). 연도 폴더는 올해 기준 (연도차 반영)."""
    s = 설정
    날짜 = 날짜 or datetime.now()
    경로들 = []

    def 내려가기(분류, 위, 노드들, 노드, 번호):
        for i, h in enumerate(노드["하위"]):
            if 연도노드인가(h):                  # 연도 폴더는 단계로 세지 않아요
                경로 = 위 + [노드폴더(h)]
                경로들.append((분류, 경로, 노드들 + [h]))
                내려가기(분류, 경로, 노드들 + [h], h, 번호)
                continue
            n = f"{번호}.{i + 1}"
            경로 = 위 + [표시이름(n, h["폴더이름"], s)]
            경로들.append((분류, 경로, 노드들 + [h]))
            if sum(1 for x in 경로 if not x.startswith(연도자리)) < s["분류깊이"]:
                내려가기(분류, 경로, 노드들 + [h], h, n)

    for c in s["분류"]:
        if c["id"] in settings.확인필요종류:
            continue
        경로들.append((c["id"], [분류폴더이름(c["id"], s)], [c]))
        if not c.get("특수"):
            내려가기(c["id"], [분류폴더이름(c["id"], s)], [c], c, 대분류번호(c["id"], s))
    결과 = []
    for 분류, 경로, 노드들 in 경로들:
        결과.append(tuple(전체경로(분류, 경로, 노드들, 날짜)))
    결과.append((s["확인필요폴더이름"],))
    for id in settings.확인필요종류:
        c = settings.분류찾기(s, id)
        if c:
            결과.append(tuple((상위폴더(id) or [s["확인필요폴더이름"]]) + [c["폴더이름"]]))
    본 = set()
    return [x for x in 결과 if not (x in 본 or 본.add(x))]


def 빈폴더트리만들기(루트=None):
    """→ (새로 만든 폴더 수, 이미 있던 폴더 수)"""
    루트 = Path(루트 or 설정["보낼폴더"])
    폴더들 = [루트.joinpath(*rel) for rel in 빈폴더트리()]
    없던 = [p for p in 폴더들 if not p.is_dir()]          # 만들기 전에 세어요 (안쪽 폴더를 만들며 바깥 폴더가 먼저 생겨도 맞게)
    for p in 없던:
        p.mkdir(parents=True, exist_ok=True)
    return len(없던), len(폴더들) - len(없던)


def 디스크폴더찾기(옛경로):
    """보낼 폴더 안에서 이름을 바꿔야 할 실제 폴더들.
    옛경로: 바꾸기 전 폴더 이름들 ['1.국회', '1.1.국정감사'] — 사이에 낀 연도 폴더는 건너뛰고 맞춰 봐요."""
    루트 = Path(설정["보낼폴더"])
    if not 루트.exists() or not 옛경로:
        return []
    결과 = []
    최대 = len(옛경로) + 1                      # 연도 폴더 하나가 끼어 있을 수 있어요
    for 뿌리, 폴더들, _ in os.walk(루트):
        rel = Path(뿌리).relative_to(루트).parts
        if len(rel) >= 최대:
            폴더들[:] = []
            continue
        분류부분 = [x for x in rel if not 연도폴더모양.match(x)]
        if 분류부분 != list(옛경로[:len(분류부분)]):        # 길이 다른 갈래는 더 들어가지 않아요
            폴더들[:] = []
            continue
        if len(분류부분) == len(옛경로) - 1 and 옛경로[-1] in 폴더들:
            결과.append(Path(뿌리) / 옛경로[-1])
    return 결과


# ═══════════════════════ 10. 명령줄 ═══════════════════════
def 옵션값(이름):
    if 이름 in sys.argv:
        i = sys.argv.index(이름)
        if i + 1 < len(sys.argv):
            return sys.argv[i + 1]
        raise SystemExit(f"{이름} 뒤에 값을 적어 주세요.")
    return None


def 계획출력(계획):
    print(f"정리할 곳: {', '.join(계획.get('정리할폴더') or 설정['정리할폴더'])}\n정리한 곳: {계획['보낼폴더']}")
    print(f"이름 형식: {설정['이름형식']}   폴더: "
          f"{str(설정['분류깊이']) + '단계 분류' if 설정['분류방식'] == '기본분류' else '내 기존 폴더'}")
    for x in 계획["경고"]:
        print(f" ⚠ {x}")
    나무 = {}
    for h in 계획["항목"]:
        나무.setdefault(tuple(h["폴더부분"]), []).append(h)
    for 경로 in sorted(나무):
        print(f"\n📁 {' \\ '.join(경로)} ({len(나무[경로])}개)")
        for h in 나무[경로]:
            print(f"   {h['표시']:3} {h['새이름']}")
            print(f"         ← {h['파일'].name}   [{h['이유']} / 날짜: {h['날짜출처']}]")
    if 계획["제외"]:
        print(f"\n⏸ 그대로 두는 파일 ({len(계획['제외'])}개)")
        for f, 이유 in 계획["제외"]:
            print(f"   {f.name}  ← {이유}")
    확인 = sum(1 for h in 계획["항목"] if h["확인필요"])
    print(f"\n정리 {len(계획['항목'])}개 (그중 확인필요 {확인}개)  |  그대로 둠 {len(계획['제외'])}개")


def main():
    import movelog
    묻지않기 = "--yes" in sys.argv
    if "--log" in sys.argv:
        return movelog.기록보기()
    if "--verify" in sys.argv:
        return movelog.확인하기(옵션값("--run"))
    if "--undo" in sys.argv:
        return movelog.되돌리기(옵션값("--run"), 묻지않기)
    if "--find" in sys.argv:
        for x in movelog.위치찾기(옵션값("--find")):
            print(f"{x['원래 이름']}\n   지금 위치: {x['지금 위치']}  ({x['상태']})")
        return

    작업 = ("이동" if "--move" in sys.argv else "복사" if "--copy" in sys.argv
          else "바로가기" if "--shortcut" in sys.argv else None)
    정리할 = [옵션값("--from")] if 옵션값("--from") else None
    계획 = 계획세우기(정리할, 옵션값("--to"))
    계획출력(계획)
    if not 작업:
        print("[미리보기] 아무 파일도 바뀌지 않았어요.  정리:  --move    복사로 정리:  --copy    바로가기 남기고 정리:  --shortcut")
        return
    if not 묻지않기:
        try:
            답 = input(f"\n{len(계획['항목'])}개를 {작업}하려면 '예' 를 입력하세요: ").strip()
        except EOFError:
            답 = ""
        if 답 != "예":
            print("취소했어요. 아무것도 바뀌지 않았어요.")
            return
    번호, 성공, 실패 = 실행하기(계획, 작업)
    print(f"\n[{작업} 완료] {성공}개 성공, {len(실패)}개 실패   (실행번호 {번호})")
    for x in 실패:
        print(f"   - {x}")
    if not 성공:                        # 옮긴 파일이 없으면 기록도 없어서 확인할 것이 없어요
        return
    movelog.확인하기(번호)
    print("\n  되돌리려면:  python organize.py --undo")


if __name__ == "__main__":
    main()
