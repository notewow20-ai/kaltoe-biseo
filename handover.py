# 폴더지도(인수인계) 만들기 — 폴더 안의 모든 파일을 엑셀 한 장으로 정리해요.
#   폴더 / 파일 이름 / 형식 / 수정한 날짜 / 크기 / 분류(추정) / 버전 / 상태(최근 수정 = 진행 중일 수 있음)
from datetime import datetime, timedelta
from pathlib import Path

import organize
from office_tools import 엑셀저장

최대파일수 = 5000


def 인수인계목록(폴더, 저장경로, 진행=None):
    폴더, 저장경로 = Path(폴더), Path(저장경로)
    organize.설정다시읽기()
    파일들 = []
    for f in 폴더.rglob("*"):
        if f.is_file() and not organize.건너뛸이유(f):
            파일들.append(f)
            if len(파일들) >= 최대파일수:
                break
    파일들.sort(key=lambda f: (str(f.parent).lower(), f.name.lower()))
    버전표시, _ = organize.버전묶기(파일들)
    최근 = datetime.now() - timedelta(days=max(organize.설정["진행중일수"], 14))
    행들 = []
    for i, f in enumerate(파일들):
        if 진행:
            진행(i + 1, len(파일들), f.name)
        정보 = f.stat()
        수정 = datetime.fromtimestamp(정보.st_mtime)
        분류, _, _ = organize.분류하기(f)
        행들.append([str(f.parent.relative_to(폴더)) if f.parent != 폴더 else ".", f.name,
                     organize.형식이름.get(f.suffix.lower(), f.suffix), f"{수정:%Y-%m-%d %H:%M}",
                     round(정보.st_size / 1024, 1), organize.분류이름(분류),
                     {"최신": "최신본", "이전": "이전 버전"}.get(버전표시.get(f), ""),
                     "최근 수정(진행 중일 수 있음)" if 수정 > 최근 else ""])
    지금 = datetime.now()
    폴더수 = len({r[0] for r in 행들})
    표 = [[f"폴더지도(인수인계) — {폴더.name}"],
          [f"만든 날: {지금:%Y-%m-%d %H:%M}   파일 {len(행들)}개 · 폴더 {폴더수}개 · "
           f"최근 수정 {sum(1 for r in 행들 if r[7])}개   (위치: {폴더})"],
          ["폴더", "파일 이름", "형식", "수정한 날짜", "크기(KB)", "분류(추정)", "버전", "상태"]] + 행들
    엑셀저장(저장경로, 표, [36, 56, 10, 17, 10, 14, 10, 24], 2, len(표) - 1, 지금, 지금)
    return len(행들)
