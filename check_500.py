# 대량 연습 파일(testfolder_500) 채점기:  python check_500.py
import csv
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path

import organize
import settings

폴더 = organize.기준 / "testfolder_500"
정답 = list(csv.DictReader(open(Path(__file__).resolve().parent / "정답표_대량500.csv", encoding="utf-8-sig")))
있는 = [r for r in 정답 if (폴더 / r["파일"]).exists()]
print(f"파일 {len(있는)} / 정답표 {len(정답)}개\n")

# ── 1. 분류 ──
맞음, 틀린짝 = Counter(), Counter()
형식별 = defaultdict(lambda: [0, 0])
틀린예 = defaultdict(list)
for r in 있는:
    판단 = organize.분류하기(폴더 / r["파일"])[0]
    ok = 판단 == r["정답 분류"]
    맞음[ok] += 1
    형식별[r["형식"]][0] += ok
    형식별[r["형식"]][1] += 1
    if not ok:
        틀린짝[(r["정답 분류"], 판단)] += 1
        틀린예[(r["정답 분류"], 판단)].append(r["파일"])
print(f"[분류] {맞음[True]} / {len(있는)} 맞음 ({맞음[True] / len(있는):.0%})")
print("  형식별: " + "  ".join(f"{k} {a}/{b}" for k, (a, b) in sorted(형식별.items())))
if 틀린짝:
    print("  자주 틀린 경우 (정답 → 판단):")
    for (a, b), n in 틀린짝.most_common(10):
        print(f"    {a} → {b}: {n}개   예) {틀린예[(a, b)][0]}")

# ── 2. 연도 ──
연도맞음 = Counter()
for r in 있는:
    날짜, 출처 = organize.날짜정하기(폴더 / r["파일"])
    연도맞음[(출처, 날짜.year == int(r["문서 연도"]))] += 1
print("\n[연도] 날짜를 어디서 가져왔는지별 정답률")
for 출처 in ("이름", "문서 속성", "수정한 날짜"):
    a, b = 연도맞음[(출처, True)], 연도맞음[(출처, True)] + 연도맞음[(출처, False)]
    if b:
        print(f"  {출처:8} {a}/{b}")

# ── 3. 보관기간·진행 중 ──
지금 = datetime.now()
기준일 = 지금 - timedelta(days=365.25 * organize.설정["보관기간년"])
오래된 = [r for r in 있는 if datetime.strptime(r["작성일"], "%Y-%m-%d") < 기준일]
최근 = [r for r in 있는 if datetime.strptime(r["저장일"], "%Y-%m-%d %H:%M") > 지금 - timedelta(days=organize.설정["진행중일수"])]
계획 = organize.계획세우기(정리할폴더=[str(폴더)])
보관 = {h["파일"].name for h in 계획["항목"] if h["분류"] == "보관기간경과"}
제외 = {f.name for f, _ in 계획["제외"]}
print(f"\n[보관기간 {organize.설정['보관기간년']}년] 작성일 기준 지난 파일 {len(오래된)}개 중 잡아냄 {sum(1 for r in 오래된 if r['파일'] in 보관)}개"
      f"  (잘못 잡음 {len(보관 - {r['파일'] for r in 오래된})}개)")
print(f"[진행 중 {organize.설정['진행중일수']}일] 최근 수정 {len(최근)}개 중 그대로 둠 {sum(1 for r in 최근 if r['파일'] in 제외)}개"
      f"  (전체 그대로 둠 {len(제외)}개)")

# ── 4. 버전 묶음·중복 ──
후보 = 계획["내용후보"]
판단묶음 = {f.name: i for i, g in enumerate(후보) for f, _ in g["순서"]}
묶음들 = defaultdict(list)
for r in 있는:
    if r["묶음"].startswith("V"):
        묶음들[r["묶음"]].append(r["파일"])
다모임 = sum(1 for fs in 묶음들.values()
          if len({판단묶음.get(f) for f in fs if f not in 제외}) == 1 and None not in {판단묶음.get(f) for f in fs if f not in 제외})
print(f"\n[버전 묶음] {len(묶음들)}묶음 중 다 모임 {다모임}")
정기 = [r["파일"] for r in 있는 if r["묶음"] == "정기"]
print(f"[주간보고 함정] {len(정기)}개 중 버전으로 묶인 것 {sum(1 for f in 정기 if f in 판단묶음)}개")
중복 = [r for r in 있는 if r["묶음"] == "중복"]
print(f"[복사본] {len(중복)}개 중 원본과 같은 묶음으로 찾음 "
      f"{sum(1 for r in 중복 if r['파일'] in 판단묶음 and 판단묶음.get(r['비고'].split(chr(39))[1]) == 판단묶음[r['파일']])}개")
print(f"\n정리 계획: {len(계획['항목'])}개 정리 · {len(제외)}개 그대로 · 확인필요 {sum(1 for h in 계획['항목'] if h['확인필요'])}개")
