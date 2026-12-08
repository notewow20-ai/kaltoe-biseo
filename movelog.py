# 이동 기록지 · 실행 후 확인 · 되돌리기 · 원래 위치 찾기 · 폴더 이름 바꾸기 기록
#
# 파일을 옮기거나 복사하거나 폴더 이름을 바꿀 때마다 한 줄씩 '이동기록.csv' 에 적어요.
# 이 기록만 있으면 "제대로 됐는지 확인", "원래대로 되돌리기", "지금 어디 있는지 찾기" 를 할 수 있어요.
#   - 이동기록.csv  : 진짜 기록 (지우거나 고치지 마세요)
#   - 이동기록.xlsx : 보기 좋게 만든 기록지 (실행할 때마다 다시 만들어요)
import csv
import hashlib
import os
import shutil
import threading
from datetime import datetime
from pathlib import Path

import settings

기록폴더 = settings.데이터폴더
기록파일 = 기록폴더 / "이동기록.csv"
기록지 = 기록폴더 / "이동기록.xlsx"
열 = ["실행번호", "시각", "작업", "파일 이름", "분류", "원래 위치", "새 위치", "목적 폴더",
      "크기(바이트)", "수정한 날짜", "지문", "판단 이유", "표시", "되돌린 실행", "결과", "바로가기"]
파일작업 = ("이동", "복사", "바로가기")
옮긴작업 = ("이동", "바로가기")          # 원본이 원래 자리를 떠나는 작업 (바로가기 = 옮기고 원래 자리에 바로가기 .lnk)


def _지문(path):
    return 지문(path)


def 지문(path):
    """파일 내용의 지문(SHA-256 앞 16자리). 한 글자라도 바뀌면 지문이 달라져요."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for 조각 in iter(lambda: f.read(1024 * 1024), b""):
            h.update(조각)
    return h.hexdigest()[:16]


def 지문여럿(경로들):
    """여러 파일의 지문을 동시에 구해요 → {경로: (그때 수정 시각, 지문) 또는 None(못 구함)}"""
    from concurrent.futures import ThreadPoolExecutor

    def 하나(p):
        try:
            시각 = os.stat(p).st_mtime_ns
            return 시각, 지문(p)
        except OSError:
            return None
    경로들 = list(경로들)
    if not 경로들:
        return {}
    with ThreadPoolExecutor(max_workers=min(8, len(경로들))) as 풀:
        return dict(zip(경로들, 풀.map(하나, 경로들)))


def 새실행번호():
    return datetime.now().strftime("%Y%m%d-%H%M%S-%f")[:-3]


def 출력(*a):
    print(*a)


class 기록장:
    """with 기록장() as 장: 장.적기({...})  ─ 한 줄 적을 때마다 바로 디스크에 저장해요."""

    def __enter__(self):
        기록폴더.mkdir(parents=True, exist_ok=True)
        새파일 = not 기록파일.exists() or 기록파일.stat().st_size == 0
        if not 새파일:
            열맞추기()
        try:
            self.f = open(기록파일, "a", encoding="utf-8-sig", newline="")
        except PermissionError:
            raise RuntimeError(f"기록지({기록파일.name})가 다른 프로그램(엑셀 등)에서 열려 있어요. "
                               "닫고 다시 실행하세요. 아무 파일도 옮기지 않았어요.")
        self.w = csv.DictWriter(self.f, fieldnames=열)
        self.줄수 = 0
        if 새파일:
            self.w.writeheader()
        return self

    def 적기(self, 행):
        self.w.writerow({k: 행.get(k, "") for k in 열})
        self.f.flush()                       # 프로그램이 갑자기 꺼져도 기록은 남아요
        self.줄수 += 1
        if self.줄수 % 20 == 0:              # 디스크까지 확실히 쓰는 건 20줄마다 (매 줄마다 하면 느려요)
            os.fsync(self.f.fileno())

    def __exit__(self, *a):
        self.f.flush()
        os.fsync(self.f.fileno())
        self.f.close()
        기록지뒤에서만들기()          # 보기용 엑셀은 뒤에서 만들어요 (기록이 많아도 정리 결과가 바로 보이게)


def 열맞추기():
    """예전 버전 기록지에 새로 생긴 열(바로가기 등)이 없으면, 내용은 그대로 두고 첫 줄(열 이름)만 넓혀요."""
    try:
        with open(기록파일, encoding="utf-8-sig", newline="") as f:
            머리 = next(csv.reader(f), [])
    except PermissionError:
        return                                   # 열려 있으면 아래 open 에서 알려 줘요
    if 머리 == 열 or not all(k in 열 for k in 머리):
        return
    행들 = 기록읽기()
    임시 = 기록파일.with_suffix(".tmp")
    with open(임시, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=열)
        w.writeheader()
        for r in 행들:
            w.writerow({k: r.get(k) or "" for k in 열})
    os.replace(임시, 기록파일)


_기록캐시 = {}          # {기록파일 경로: ((수정 시각, 크기), 읽은 행들)}  기록이 그대로면 다시 읽지 않아요


def 기록읽기():
    """기록지의 모든 행 (새 dict 들이라 고쳐 써도 기억해 둔 것은 그대로예요)"""
    try:
        st = 기록파일.stat()
    except OSError:
        return []
    열쇠 = (st.st_mtime_ns, st.st_size)
    있음 = _기록캐시.get(기록파일)
    if not 있음 or 있음[0] != 열쇠:
        with open(기록파일, encoding="utf-8-sig", newline="") as f:
            행들 = tuple({**{k: "" for k in 열}, **{k: v for k, v in r.items() if k is not None}}
                       for r in csv.DictReader(f))
        _기록캐시.clear()
        _기록캐시[기록파일] = 있음 = (열쇠, 행들)
    return [dict(r) for r in 있음[1]]


_기록지잠금 = threading.Lock()


def 엑셀기록지만들기(꼭=False):
    """보기 좋은 엑셀 기록지(이동기록.xlsx)를 만들어요. 기록(.csv)보다 새것이면 그대로 둬요(꼭=True 면 다시)."""
    from office_tools import 엑셀저장
    with _기록지잠금:
        try:
            if not 꼭 and 기록지.stat().st_mtime_ns >= 기록파일.stat().st_mtime_ns:
                return True
        except OSError:
            pass
        행들 = 기록읽기()
        if not 행들:                          # 아직 정리를 한 번도 안 했으면 만들 기록지가 없어요
            return False
        표 = [["파일 정리 이동 기록지"], [f"마지막 갱신: {datetime.now():%Y-%m-%d %H:%M}   (원본 기록: 이동기록.csv)"], 열]
        표 += [[r.get(k, "") for k in 열] for r in 행들]
        임시 = 기록지.with_name(기록지.stem + "_만드는중.xlsx")
        try:
            지금 = datetime.now()
            기록폴더.mkdir(parents=True, exist_ok=True)
            엑셀저장(임시, 표, [20, 17, 14, 34, 14, 50, 50, 30, 12, 17, 18, 34, 6, 20, 26, 50], 2, len(표) - 1, 지금, 지금)
            os.replace(임시, 기록지)          # 다 만든 뒤 바꿔 끼워요 (만드는 도중에 꺼져도 예전 기록지는 멀쩡해요)
            return True
        except OSError:                      # 엑셀에서 열려 있거나 저장할 수 없을 때 (원본 기록 .csv 는 그대로예요)
            try:
                임시.unlink()
            except OSError:
                pass
            return False


def 기록지뒤에서만들기():
    """엑셀 기록지를 뒤에서 만들어요. 프로그램을 닫아도 다 만들 때까지는 기다려요 (daemon 이 아니라서)."""
    threading.Thread(target=엑셀기록지만들기, name="기록지만들기").start()


# ═══════════════════════ 실행 목록 ═══════════════════════
def 실행요약():
    """[(실행번호, 작업, 완료 수, 전체 수, 되돌렸는지, 시각)]  오래된 것부터"""
    행들 = 기록읽기()
    되돌린 = {r["되돌린 실행"] for r in 행들 if r["되돌린 실행"] and r["결과"].startswith("완료")}
    요약 = {}
    for r in 행들:
        s = 요약.setdefault(r["실행번호"], {"작업": r["작업"], "완료": 0, "전체": 0, "시각": r["시각"]})
        s["전체"] += 1
        s["완료"] += r["결과"].startswith("완료")
    return [(번호, s["작업"], s["완료"], s["전체"], 번호 in 되돌린, s["시각"]) for 번호, s in 요약.items()]


def 기록보기():
    목록 = 실행요약()
    if not 목록:
        출력("아직 기록이 없어요.")
        return
    출력(f"기록지: {기록파일}\n")
    for 번호, 작업, 완료, 전체, 되돌림, _ in 목록:
        상태 = "되돌림" if 되돌림 else ("" if 작업.startswith("되돌림") else "적용 중")
        출력(f"  {번호}   {작업:18} {완료:>4}/{전체:<4}   {상태}")


def 실행찾기(실행번호):
    for x in 실행요약():
        if x[0] == 실행번호 and not x[1].startswith("되돌림"):
            return x
    raise RuntimeError(f"실행번호 {실행번호} 를 기록에서 찾지 못했어요.")


def 마지막실행():
    목록 = [x for x in 실행요약() if not x[1].startswith("되돌림")]
    if not 목록:
        raise RuntimeError("아직 기록이 없어요.")
    return 목록[-1]


def 대상실행(실행번호=None):
    if 실행번호:
        x = 실행찾기(실행번호)
        if x[4]:
            raise RuntimeError(f"실행 {실행번호} 는 이미 되돌렸어요.")
        return x
    남은 = [x for x in 실행요약() if not x[1].startswith("되돌림") and not x[4]]
    if not 남은:
        raise RuntimeError("되돌릴 수 있는 실행이 없어요.")
    return 남은[-1]


# ═══════════════════════ 폴더 이름이 바뀐 뒤에도 따라가기 ═══════════════════════
def 모든폴더변경():
    """되돌리지 않은 '폴더이름변경' 전부 [(실행번호, 옛, 새)]  — 기록을 한 번만 읽으려고 따로 구해 둬요."""
    되돌린 = {x[0] for x in 실행요약() if x[4]}
    return [(r["실행번호"], r["원래 위치"], r["새 위치"]) for r in 기록읽기()
            if r["작업"] == "폴더이름변경" and r["결과"] == "완료" and r["실행번호"] not in 되돌린]


def 폴더변경목록(이후="", 변경=None):
    """되돌리지 않은 '폴더이름변경' 들 (실행번호 순)"""
    변경 = 모든폴더변경() if 변경 is None else 변경
    return [(옛, 새) for 번호, 옛, 새 in 변경 if 번호 > 이후]


def 경로따라가기(경로, 이후="", 변경=None):
    """기록된 위치가 그 뒤 폴더 이름 바꾸기로 바뀌었으면 지금 위치로 고쳐서 돌려줘요.
    변경: 모든폴더변경() 을 미리 구해 넘기면 기록을 다시 읽지 않아 빨라요."""
    p = str(경로)
    for 옛, 새 in 폴더변경목록(이후, 변경):
        if p == 옛 or p.startswith(옛 + os.sep):
            p = 새 + p[len(옛):]
    return Path(p)


# ═══════════════════════ 실행 후 확인 ═══════════════════════
def 확인하기(실행번호=None):
    """→ {'번호', '작업', '되돌림', '전체', '분류별', '문제': [...]}"""
    번호, 작업, _, _, 되돌림, _ = 실행찾기(실행번호) if 실행번호 else 마지막실행()
    행들 = [r for r in 기록읽기() if r["실행번호"] == 번호 and r["결과"] == "완료"]
    변경 = 모든폴더변경()
    문제 = []
    if 작업 != "폴더이름변경":                      # 확인할 파일들의 지문을 한꺼번에 미리 구해요
        봐야 = [경로따라가기(r["새 위치"], 번호, 변경) if not 되돌림 else Path(r["원래 위치"]) for r in 행들]
        미리 = 지문여럿([p for p in 봐야 if p.exists()])
    else:
        미리 = {}

    def 지문(p):
        x = 미리.get(Path(p))
        return x[1] if x else _지문(p)

    for r in 행들:
        원래 = Path(r["원래 위치"])
        새 = 경로따라가기(r["새 위치"], 번호, 변경) if not 되돌림 else Path(r["새 위치"])
        if 작업 == "폴더이름변경":
            있어야, 없어야 = (원래, 새) if 되돌림 else (새, 원래)
            if not 있어야.is_dir():
                문제.append(f"폴더가 없음: {있어야}")
            if 없어야.exists():
                문제.append(f"바뀌기 전 이름의 폴더가 남아 있음: {없어야}")
            continue
        if 되돌림:
            if 작업 in 옮긴작업 and not 원래.exists():
                문제.append(f"원래 자리에 없음: {원래}")
            elif 작업 in 옮긴작업 and 지문(원래) != r["지문"]:
                문제.append(f"되돌렸지만 내용이 바뀌어 있음: {원래}")
            if 경로따라가기(r["새 위치"], 번호, 변경).exists():
                문제.append(f"새 위치에 아직 남아 있음: {새}")
            if 작업 == "바로가기" and r.get("바로가기") and Path(r["바로가기"]).exists():
                import shortcut                      # 사용자가 다른 곳을 가리키게 바꾼 바로가기는 사용자 것이라 문제 아님
                대상 = r["새 위치"] if 손안댄바로가기(r) else shortcut.대상읽기(r["바로가기"])
                if 대상 and Path(대상) == Path(r["새 위치"]):
                    문제.append(f"원래 자리에 바로가기가 남아 있음: {r['바로가기']}")
            continue
        if not 새.exists():
            문제.append(f"새 위치에 없음: {새}")
            continue
        if 지문(새) != r["지문"]:
            문제.append(f"내용이 기록과 다름(옮긴 뒤 고쳐졌거나 손상): {새}")
        if 작업 in 옮긴작업 and 원래.exists():
            문제.append(f"원래 자리에 같은 이름의 파일이 다시 생김: {원래}")
        if 작업 == "복사" and not 원래.exists():
            문제.append(f"복사한 원본이 사라짐: {원래}")
        if 작업 == "바로가기" and not (r.get("바로가기") and Path(r["바로가기"]).exists()):
            문제.append(f"원래 자리에 바로가기가 없음: {원래.parent / (원래.name + '.lnk')}")

    분류별 = {}
    if not 되돌림:
        for r in 행들:
            분류별[r["분류"]] = 분류별.get(r["분류"], 0) + 1
    출력(f"\n[확인] 실행 {번호} ({'되돌린 상태' if 되돌림 else 작업 + ' 상태'})  ─  기록된 항목 {len(행들)}개")
    for k in sorted(분류별):
        출력(f"   📁 {k:20} {분류별[k]}개")
    if 문제:
        출력(f"\n ⚠ 문제 {len(문제)}건:")
        for x in 문제[:30]:
            출력(f"   - {x}")
    else:
        출력(" ✅ 모든 항목이 기록과 일치해요 (위치와 내용 지문 모두 확인).")
    return {"번호": 번호, "작업": 작업, "되돌림": 되돌림, "전체": len(행들), "분류별": 분류별, "문제": 문제}


# ═══════════════════════ 되돌리기 ═══════════════════════
def 빈폴더지우기(루트):
    if not 루트.exists():
        return
    for d in sorted((p for p in 루트.rglob("*") if p.is_dir()), key=lambda p: -len(p.parts)):
        try:
            if not any(d.iterdir()):
                d.rmdir()
        except OSError:
            pass
    try:
        if not any(루트.iterdir()):
            루트.rmdir()
    except OSError:
        pass


def 손안댄바로가기(r):
    """칼퇴비서가 만든 뒤 아무도 손대지 않은 바로가기인가 (수정 시각이 기록 시각 무렵 그대로).
    바로가기 파일을 여는 데 백신 검사로 하나에 0.05~0.1초가 걸려서, 열지 않고 시각만 봐요.
    사용자가 다른 곳을 가리키게 고치거나 다른 바로가기로 바꿔 놓았으면 시각이 달라져 → 직접 열어 확인해요."""
    try:
        기록 = datetime.strptime(r["시각"], "%Y-%m-%d %H:%M:%S").timestamp()
        수정 = Path(r["바로가기"]).stat().st_mtime
    except (OSError, ValueError, KeyError):
        return False
    return 기록 - 60 <= 수정 <= 기록 + 2


def 바로가기지우기(r, 새):
    """정리할 때 남긴 바로가기를 지워요. 칼퇴비서가 만든 것(옮긴 파일을 가리킴)만 지워요. → 비고 글"""
    import shortcut
    링크 = Path(r["바로가기"])
    if not 링크.exists():
        return ""
    대상 = r["새 위치"] if 손안댄바로가기(r) else shortcut.대상읽기(링크)
    if 대상 is None or Path(대상) not in (Path(r["새 위치"]), Path(새)):
        return " (원래 자리의 바로가기가 다른 곳을 가리켜 남겨 둠)"
    try:
        링크.unlink()
    except OSError as e:
        return f" (바로가기를 못 지움: {e})"
    return ""


def 되돌리기(실행번호=None, 묻지않기=False):
    """→ {'번호', '되돌린번호', '성공', '건너뜀': [...], '확인': {...}} 또는 취소 시 None"""
    번호, 작업, _, _, _, _ = 대상실행(실행번호)
    행들 = [r for r in 기록읽기() if r["실행번호"] == 번호 and r["결과"] == "완료"]
    출력(f"\n[되돌리기] 실행 {번호} ({작업}) 의 항목 {len(행들)}개")
    if not 묻지않기:
        try:
            답 = input("  되돌리려면 '예' 를 입력하세요: ").strip()
        except EOFError:
            답 = ""
        if 답 != "예":
            출력("  취소했어요. 아무것도 바뀌지 않았어요.")
            return None

    새번호 = 새실행번호()
    성공, 건너뜀, 루트들 = 0, [], set()
    변경 = 모든폴더변경()
    with 기록장() as 장:
        for r in reversed(행들):
            원래 = Path(r["원래 위치"])
            새 = 경로따라가기(r["새 위치"], 번호, 변경)
            if r["목적 폴더"]:
                루트들.add(Path(r["목적 폴더"]))
            결과, 비고 = "완료", ""
            if 작업 == "폴더이름변경":
                if not 새.is_dir():
                    결과 = "건너뜀: 바뀐 이름의 폴더가 없음"
                elif 원래.exists():
                    결과 = "건너뜀: 원래 이름의 폴더가 이미 있음(합치지 않음)"
                else:
                    try:
                        새.rename(원래)
                    except OSError as e:
                        결과 = f"실패: {e}"
            elif not 새.exists():
                결과 = "건너뜀: 새 위치에 파일이 없음"
            elif 작업 in 옮긴작업:
                if 원래.exists():
                    결과 = "건너뜀: 원래 자리에 다른 파일이 있음(덮어쓰지 않음)"
                else:
                    if 지문(새) != r["지문"]:
                        비고 = " (옮긴 뒤 내용이 바뀐 파일 - 바뀐 그대로 되돌림)"
                    try:
                        원래.parent.mkdir(parents=True, exist_ok=True)
                        shutil.move(str(새), str(원래))
                    except OSError as e:
                        결과 = f"실패: {e}"
                    if 결과 == "완료" and r.get("바로가기"):        # 원래 자리에 남겨 둔 바로가기는 이제 필요 없어요
                        비고 += 바로가기지우기(r, 새)
            else:
                if 지문(새) != r["지문"]:
                    결과 = "건너뜀: 복사본이 바뀌어 있음(직접 확인)"
                elif not 원래.exists() or 지문(원래) != r["지문"]:
                    결과 = "건너뜀: 원본이 없거나 바뀌어서 복사본을 남겨 둠"
                else:
                    try:
                        새.unlink()
                    except OSError as e:
                        결과 = f"실패: {e}"
            장.적기({**r, "실행번호": 새번호, "시각": f"{datetime.now():%Y-%m-%d %H:%M:%S}",
                    "작업": f"되돌림({작업})", "되돌린 실행": 번호, "결과": 결과 + 비고})
            if 결과 == "완료":
                성공 += 1
            else:
                건너뜀.append(f"{r['파일 이름']}: {결과}")
    if 작업 in 파일작업:
        for 루트 in 루트들:
            빈폴더지우기(루트)

    출력(f"\n  되돌림 {성공}개, 건너뜀·실패 {len(건너뜀)}개   (기록 번호 {새번호})")
    for x in 건너뜀:
        출력(f"   - {x}")
    return {"번호": 번호, "되돌린번호": 새번호, "성공": 성공, "건너뜀": 건너뜀, "확인": 확인하기(번호)}


# ═══════════════════════ 원래 위치 찾기 ═══════════════════════
def 위치찾기(검색어):
    """옛 이름(또는 새 이름 일부)으로 찾기 → [{'원래 이름', '원래 위치', '지금 위치', '상태', '실행번호'}]"""
    검색어 = (검색어 or "").strip().lower()
    if not 검색어:
        return []
    되돌린 = {x[0] for x in 실행요약() if x[4]}
    변경 = 모든폴더변경()
    결과, 본파일 = [], set()
    for r in reversed(기록읽기()):                 # 최근 기록부터, 같은 파일은 가장 최근 것만
        if r["작업"] not in 파일작업 or r["결과"] != "완료":
            continue
        if 검색어 not in r["파일 이름"].lower() and 검색어 not in Path(r["새 위치"]).name.lower():
            continue
        if r["원래 위치"] in 본파일:
            continue
        본파일.add(r["원래 위치"])
        if r["실행번호"] in 되돌린:
            지금, 상태 = Path(r["원래 위치"]), "되돌려서 원래 자리에 있음"
        else:
            지금 = 경로따라가기(r["새 위치"], r["실행번호"], 변경)
            상태 = "옮기고 원래 자리에 바로가기 남김" if r["작업"] == "바로가기" else f"{r['작업']}됨"
        if not 지금.exists():
            상태 += " · ⚠ 지금은 그 자리에 없음(사용자가 옮기거나 지웠을 수 있음)"
        결과.append({"원래 이름": r["파일 이름"], "원래 위치": r["원래 위치"], "지금 위치": str(지금),
                     "상태": 상태, "실행번호": r["실행번호"], "시각": r["시각"]})
    return 결과


# ═══════════════════════ 폴더 이름 바꾸기 (기록 + 되돌리기 가능) ═══════════════════════
def 폴더이름바꾸기(바꿀것들, 목적폴더=""):
    """바꿀것들: [(옛 폴더 경로, 새 폴더 경로)]  → (실행번호, 성공, [건너뜀])"""
    번호 = 새실행번호()
    성공, 건너뜀 = 0, []
    with 기록장() as 장:
        for 옛, 새 in 바꿀것들:
            옛, 새 = Path(옛), Path(새)
            결과 = "완료"
            if not 옛.is_dir():
                결과 = "건너뜀: 폴더가 없음"
            elif 새.exists():
                결과 = "건너뜀: 같은 이름의 폴더가 이미 있음(합치지 않음)"
            else:
                try:
                    옛.rename(새)
                except OSError as e:
                    결과 = f"실패: {e}"
            장.적기({"실행번호": 번호, "시각": f"{datetime.now():%Y-%m-%d %H:%M:%S}", "작업": "폴더이름변경",
                    "파일 이름": f"{옛.name} → {새.name}", "원래 위치": str(옛), "새 위치": str(새),
                    "목적 폴더": str(목적폴더), "결과": 결과})
            if 결과 == "완료":
                성공 += 1
            else:
                건너뜀.append(f"{옛.name}: {결과}")
    return 번호, 성공, 건너뜀
