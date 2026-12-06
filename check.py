# 정리 프로그램 채점기: 정답표_추가50.csv 와 organize.py 의 판단을 비교해요.
#   python check.py
import csv
from pathlib import Path

from organize import 분류하기, 원본폴더

정답파일 = Path(__file__).resolve().parent / "정답표_추가50.csv"
# 정답표를 만들 때의 분류 이름 → 지금(인터뷰 반영) 분류 이름
새이름 = {"국회": "국회", "보도자료": "홍보·보도", "예산": "예산·결산", "계획": "계획", "회의": "회의·위원회",
          "양식": "양식", "개인정보_확인필요": "개인정보", "기타": "기타"}

맞음, 틀림 = [], []
with open(정답파일, encoding="utf-8-sig") as f:
    for 행 in csv.DictReader(f):
        파일 = 원본폴더 / 행["파일"]
        폴더, 이유, 표시 = 분류하기(파일)
        행["내용 기준 정답"] = 새이름.get(행["내용 기준 정답"], 행["내용 기준 정답"])
        (맞음 if 폴더 == 행["내용 기준 정답"] else 틀림).append((행, 폴더, 이유, 표시))

print(f"채점 결과: {len(맞음)} / {len(맞음) + len(틀림)} 맞음\n")

묶음별 = {}
for 행, *_ in 맞음 + 틀림:
    묶음별.setdefault(행["묶음"], [0, 0])[1] += 1
for 행, *_ in 맞음:
    묶음별[행["묶음"]][0] += 1
for 묶음, (a, b) in 묶음별.items():
    print(f"  {묶음:12} {a}/{b}")

if 틀림:
    print("\n틀린 파일:")
    for 행, 폴더, 이유, 표시 in 틀림:
        print(f"  {행['파일']:32} 정답 {행['내용 기준 정답']:8} ← 판단 {폴더} ({이유})")

# ── 버전 검사: 'A.버전' 파일들에서 주제별 가장 큰 v 가 최신으로 뽑혔는지 ──
from organize import 버전묶기, 버전분석

with open(정답파일, encoding="utf-8-sig") as f:
    버전파일 = [원본폴더 / 행["파일"] for 행 in csv.DictReader(f) if 행["묶음"] == "A.버전"]
기대 = {}
for p in 버전파일:
    열쇠, _, v, _ = 버전분석(p.stem)
    if 열쇠 not in 기대 or v > 기대[열쇠][1]:
        기대[열쇠] = (p, v)
_, 묶음목록 = 버전묶기(sorted(원본폴더.iterdir()))
뽑힘 = {버전분석(최신.stem)[0]: 최신 for _, _, 최신, _ in 묶음목록}
버전맞음 = sum(1 for k, (p, _) in 기대.items() if 뽑힘.get(k) == p)
print(f"\n버전 최신본 고르기: {버전맞음} / {len(기대)} 맞음")
for k, (p, _) in 기대.items():
    if 뽑힘.get(k) != p:
        print(f"  {k}: 정답 {p.name} ← 판단 {뽑힘.get(k).name if 뽑힘.get(k) else '묶이지 않음'}")

이름다름 = [(행, 표시) for 행, _, _, 표시 in 맞음 + 틀림 if 행["비고"].startswith("이름≠내용")]
잡음 = sum(1 for _, 표시 in 이름다름 if "🔀" in 표시)
print(f"\n이름≠내용 파일 중 🔀 표시로 잡아낸 것: {잡음} / {len(이름다름)}")
