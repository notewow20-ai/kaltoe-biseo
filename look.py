# 폴더 안 파일을 "보기만" 하는 프로그램입니다. 아무것도 옮기거나 지우지 않아요.
import re
from pathlib import Path

폴더 = Path(__file__).resolve().parent.parent / "testfolder"   # 이 코드 파일 기준으로 testfolder를 찾아요 (폴더를 옮겨도 동작)

# 주민등록번호 모양(숫자6-숫자7)을 찾아서 뒷자리를 가립니다
주민번호 = re.compile(r"(\d{6})-(\d)\d{6}")

def 가리기(글):
    return 주민번호.sub(r"\1-\2******", 글)

for 파일 in sorted(폴더.iterdir()):
    if 파일.suffix == ".txt":
        내용 = 파일.read_text(encoding="utf-8")
        표시 = "⚠ 개인정보 " if 주민번호.search(내용) else ""
        print(f"{파일.name:25} | {표시}{가리기(내용)[:30]}")
    else:
        print(f"{파일.name:25} | (텍스트 아님: {파일.suffix})")
