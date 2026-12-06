# 내용 기반 버전 찾기 채점기: 정답표_버전50.csv 와 organize.py 의 판단을 비교해요.
#   python check_versions.py
import csv
from itertools import combinations
from pathlib import Path

from organize import 내용버전찾기, 원본폴더

정답 = list(csv.DictReader(open(Path(__file__).resolve().parent / "정답표_버전50.csv", encoding="utf-8-sig")))
새파일 = {r["파일"] for r in 정답}
진짜묶음 = {r["파일"]: r["묶음"] for r in 정답 if r["묶음"] != "단독"}

후보 = 내용버전찾기(sorted(f for f in 원본폴더.iterdir() if f.is_file()))
판단묶음 = {}
for i, g in enumerate(후보):
    for f, _ in g["순서"]:
        판단묶음[f.name] = i

# ── 1. 짝 맞추기: "이 두 파일은 같은 글인가?" ──
맞힘 = 헛짚음 = 놓침 = 0
for a, b in combinations(sorted(새파일), 2):
    진짜 = a in 진짜묶음 and 진짜묶음.get(a) == 진짜묶음.get(b)
    판단 = a in 판단묶음 and 판단묶음.get(a) == 판단묶음.get(b)
    맞힘 += 진짜 and 판단
    헛짚음 += 판단 and not 진짜
    놓침 += 진짜 and not 판단
print(f"[같은 글 짝 찾기]  맞힘 {맞힘}  /  헛짚음 {헛짚음}  /  놓침 {놓침}")

# ── 2. 묶음별: 다 모였나, 최신본 맞나, 순서 맞나 ──
print("\n[버전 묶음별]")
묶음이름들 = sorted({r["묶음"] for r in 정답 if r["묶음"] != "단독"})
점수 = {"모임": 0, "최신": 0, "순서": 0}
for 이름 in 묶음이름들:
    행들 = [r for r in 정답 if r["묶음"] == 이름]
    번호들 = {판단묶음.get(r["파일"]) for r in 행들}
    다모임 = len(번호들) == 1 and None not in 번호들
    결과 = []
    if 다모임:
        g = 후보[번호들.pop()]
        끼어든 = [f.name for f, _ in g["순서"] if f.name not in {r["파일"] for r in 행들}]
        진짜최신 = max((r for r in 행들 if r["관계"] == "버전"), key=lambda r: int(r["버전 순서"]))["파일"]
        최신맞음 = g["최신"].name == 진짜최신
        판단순서 = [f.name for f, 원본 in g["순서"] if 원본 is None]
        기대순서 = [r["파일"] for r in sorted(행들, key=lambda r: int(r["버전 순서"])) if r["파일"] in 판단순서]
        순서맞음 = 판단순서 == 기대순서 or [x for x in 판단순서 if x in 기대순서] == 기대순서
        점수["모임"] += 1
        점수["최신"] += 최신맞음
        점수["순서"] += 순서맞음
        결과.append("모임 ✓")
        결과.append("최신 ✓" if 최신맞음 else f"최신 ✗ (판단 {g['최신'].name} / 정답 {진짜최신})")
        결과.append("순서 ✓" if 순서맞음 else f"순서 ✗ (판단 {판단순서})")
        if 끼어든:
            결과.append(f"다른 파일 끼어듦: {끼어든}")
        if any("가장 늦게 저장" in x for x in g["확인"]):
            결과.append("⚠늦게저장 경고")
        if any("중복" in x for x in g["확인"]):
            결과.append("⚠중복 경고")
    else:
        흩어짐 = {}
        for r in 행들:
            흩어짐.setdefault(판단묶음.get(r["파일"], "-"), []).append(r["파일"])
        결과.append(f"모임 ✗ {list(흩어짐.values())}")
    print(f"  {이름:28} " + " | ".join(결과))
n = len(묶음이름들)
print(f"\n  다 모인 묶음 {점수['모임']}/{n}, 최신본 맞음 {점수['최신']}/{n}, 순서 맞음 {점수['순서']}/{n}")

# ── 3. 함정에 걸렸나 ──
print("\n[함정 파일]  (버전으로 묶이면 안 되는 파일)")
걸림 = 0
for r in 정답:
    if r["묶음"] == "단독" and r["파일"] in 판단묶음:
        g = 후보[판단묶음[r["파일"]]]
        같이 = [f.name for f, _ in g["순서"] if f.name != r["파일"]]
        print(f"  ✗ {r['파일']:32} ← {같이[:3]}{' …' if len(같이) > 3 else ''}")
        걸림 += 1
print(f"  함정에 걸린 파일 {걸림} / {sum(1 for r in 정답 if r['묶음'] == '단독')}")
