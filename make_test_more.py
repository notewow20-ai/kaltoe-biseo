# 연습용 파일 50개를 추가로 만드는 코드입니다 (워드·엑셀·한글·텍스트).
# 진짜 업무 파일은 건드리지 않아요. 다시 실행해도 같은 50개가 나와요.
#
#   A. 버전 파일 10개   : 작성일_주제_vN  (파일의 '수정한 날짜'는 작성일과 다르게)
#   B. 엑셀 10개        : 내용 약 1500자 (일부는 이름과 내용이 안 맞음)
#   C. 이름≠내용 10개   : 이름은 회의인데 내용은 보도자료 같은 파일
#   D. 양식 10개        : 빈칸만 있는 서식 (엑셀·워드·한글)
#   E. 일반 임시 10개   : 임시 이름 + 정상 내용
#
# 한글(.hwp) 파일은 이 코드가 'hwp_jobs.json' 을 만들고,
# make_hwp.ps1 이 한글 프로그램을 이용해 실제 파일로 저장해요.
# 어떤 파일이 어디로 가야 맞는지는 '정답표_추가50.csv' 에 적어 둬요.
import csv
import json
import os
import random
import zipfile
from datetime import datetime, timedelta
from pathlib import Path
from xml.sax.saxutils import escape

코드폴더 = Path(__file__).resolve().parent
폴더 = 코드폴더.parent / "testfolder"
폴더.mkdir(parents=True, exist_ok=True)
random.seed(1123)

상한 = datetime(2026, 11, 20, 18, 0)   # 저장일이 이 날짜를 넘지 않게


# ═══════════════════════ 날짜 도우미 ═══════════════════════
def 랜덤작성일():
    return datetime(2026, 1, 5, 9) + timedelta(
        days=random.randint(0, 280), hours=random.randint(0, 8), minutes=random.randint(0, 59))


def 저장일만들기(작성일):
    d = 작성일 + timedelta(days=random.randint(2, 35), hours=random.randint(0, 6),
                           minutes=random.randint(0, 59))
    return min(d, 상한)


def 수정날짜바꾸기(path, 저장일):
    ts = 저장일.timestamp()
    os.utime(path, (ts, ts))


# ═══════════════════════ 오피스 파일 공통 ═══════════════════════
XML머리 = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def 문서속성(작성일, 저장일):
    utc = lambda d: (d - timedelta(hours=9)).strftime("%Y-%m-%dT%H:%M:%SZ")
    return (XML머리 +
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            '<dc:creator>연습용</dc:creator>'
            f'<dcterms:created xsi:type="dcterms:W3CDTF">{utc(작성일)}</dcterms:created>'
            f'<dcterms:modified xsi:type="dcterms:W3CDTF">{utc(저장일)}</dcterms:modified>'
            '</cp:coreProperties>')


def 바깥연결(본문경로):
    return (XML머리 +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="{본문경로}"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '</Relationships>')


# ═══════════════════════ 엑셀(.xlsx) 만들기 ═══════════════════════
엑셀종류 = (XML머리 +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '</Types>')

엑셀통합문서 = (XML머리 +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')

엑셀통합문서연결 = (XML머리 +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '</Relationships>')

# 스타일 0: 보통, 1: 테두리, 2: 굵은 큰 제목
엑셀스타일 = (XML머리 +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="2"><font><sz val="11"/><name val="맑은 고딕"/></font>'
    '<font><b/><sz val="14"/><name val="맑은 고딕"/></font></fonts>'
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
    '<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right>'
    '<top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>'
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    '</styleSheet>')


def 엑셀저장(path, 행들, 너비, 표시작, 표끝, 작성일, 저장일):
    """행들: [[값, 값, ...], ...]  표시작~표끝(포함) 행에는 테두리를 그려요."""
    칸수 = len(행들[표시작])
    열 = "".join(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>' for i, w in enumerate(너비))
    줄들 = []
    for r, 행 in enumerate(행들):
        표안 = 표시작 <= r <= 표끝
        칸들 = []
        for c in range(max(len(행), 칸수 if 표안 else 0)):
            v = 행[c] if c < len(행) else ""
            ref = f"{chr(65 + c)}{r + 1}"
            s = ' s="1"' if 표안 else (' s="2"' if r == 0 and c == 0 else "")
            if v == "" or v is None:
                if 표안:
                    칸들.append(f'<c r="{ref}"{s}/>')
            elif isinstance(v, (int, float)):
                칸들.append(f'<c r="{ref}"{s}><v>{v}</v></c>')
            else:
                칸들.append(f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>')
        줄들.append(f'<row r="{r + 1}">{"".join(칸들)}</row>')
    시트 = (XML머리 + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<cols>{열}</cols><sheetData>{"".join(줄들)}</sheetData></worksheet>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", 엑셀종류)
        z.writestr("_rels/.rels", 바깥연결("xl/workbook.xml"))
        z.writestr("docProps/core.xml", 문서속성(작성일, 저장일))
        z.writestr("xl/workbook.xml", 엑셀통합문서)
        z.writestr("xl/_rels/workbook.xml.rels", 엑셀통합문서연결)
        z.writestr("xl/styles.xml", 엑셀스타일)
        z.writestr("xl/worksheets/sheet1.xml", 시트)


# ═══════════════════════ 워드(.docx) 만들기 ═══════════════════════
워드종류 = (XML머리 +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '</Types>')


def 워드문단(글, 굵게=False, 크기=None, 가운데=False):
    ppr = '<w:pPr><w:jc w:val="center"/></w:pPr>' if 가운데 else ""
    rpr = ""
    if 굵게 or 크기:
        rpr = "<w:rPr>" + ("<w:b/>" if 굵게 else "") + (f'<w:sz w:val="{크기}"/>' if 크기 else "") + "</w:rPr>"
    return f'<w:p>{ppr}<w:r>{rpr}<w:t xml:space="preserve">{escape(글)}</w:t></w:r></w:p>'


def 워드표(행들):
    n = max(len(r) for r in 행들)
    w = 9000 // n
    선 = "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
                for s in ["top", "left", "bottom", "right", "insideH", "insideV"])
    격자 = "".join(f'<w:gridCol w:w="{w}"/>' for _ in range(n))
    줄 = ""
    for r in 행들:
        r = list(r) + [""] * (n - len(r))
        줄 += "<w:tr>" + "".join(
            f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>{워드문단(str(c))}</w:tc>' for c in r) + "</w:tr>"
    return (f'<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>{선}</w:tblBorders></w:tblPr>'
            f'<w:tblGrid>{격자}</w:tblGrid>{줄}</w:tbl>')


def 워드저장(path, 블록들, 작성일, 저장일):
    본문 = ""
    for 종류, 값 in 블록들:
        if 종류 == "title":
            본문 += 워드문단(값, 굵게=True, 크기=32, 가운데=True)
        elif 종류 == "h":
            본문 += 워드문단(값, 굵게=True, 크기=24)
        elif 종류 == "table":
            본문 += 워드표(값) + 워드문단("")
        else:
            본문 += 워드문단(값)
    문서 = (XML머리 + '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
            + 본문 +
            '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" '
            'w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", 워드종류)
        z.writestr("_rels/.rels", 바깥연결("word/document.xml"))
        z.writestr("docProps/core.xml", 문서속성(작성일, 저장일))
        z.writestr("word/document.xml", 문서)


def 줄로(블록들):
    줄들 = []
    for 종류, 값 in 블록들:
        if 종류 == "table":
            줄들 += [" | ".join(str(c) if c != "" else "          " for c in r) for r in 값]
        else:
            줄들.append(값)
    return 줄들


# ═══════════════════════ 내용 재료 ═══════════════════════
사업들 = ["장애인 일자리 지원", "발달장애인 주간활동 서비스", "장애인 활동지원", "장애아동 가족지원",
          "장애인 보조기기 지원", "장애인 거주시설 운영", "장애인 직업재활시설 지원", "중증장애인 생산품 판로 지원",
          "장애인 이동편의 증진", "장애인 건강보건관리", "장애인 정보접근성 제고", "장애인 체육활동 지원",
          "장애인 인식개선 교육", "장애인 의료비 지원", "장애인 연금 지급", "장애수당 지급"]
부서들 = ["장애인정책과", "장애인자립기반과", "장애인서비스과", "장애인권익지원과"]
기관들 = ["한국장애인개발원", "한국장애인고용공단", "국립재활원", "시·도"]
시도들 = ["서울", "부산", "대구", "인천", "광주", "대전", "울산", "세종", "경기",
          "강원", "충북", "충남", "전북", "전남", "경북", "경남", "제주"]
회의명들 = ["주간 업무회의", "관계기관 간담회", "실무협의회", "시·도 담당자 회의", "현장 점검 회의"]
서비스들 = ["장애인 활동지원 서비스", "발달장애인 주간활동 서비스", "장애인 보조기기 지원", "장애인 일자리 사업"]
계획주제들 = ["장애인 정책", "발달장애인 지원", "장애인 일자리 확대", "장애인 이동권 증진"]

논의들 = ["시·도별 서비스 제공 현황 점검", "현장 애로사항 공유", "제공기관 종사자 처우 개선 건의 검토",
          "민원 응대 기준 통일", "이용자 만족도 조사 결과 공유", "관계기관 정보 공유 체계 마련"]
결정들 = ["시·도별 현황 자료 취합 후 공유", "월 1회 정례 회의 개최", "업무 처리 지침 개정안 마련",
          "담당자 연락 체계 정비", "현장 점검 일정 확정"]


# ═══════════════════════ 문서 내용 만들기 (워드·한글·텍스트) ═══════════════════════
def 문서_보도(작성일):
    주제 = random.choice(서비스들)
    return [
        ("title", "보도자료"),
        ("p", f"배포 일시: {작성일:%Y. %m. %d.} / 보도 시점: 배포 즉시"),
        ("h", f"{주제}, 내년부터 지원 대상 확대"),
        ("p", f"- 2027년 정부 예산안에 관련 예산 {random.randint(120, 980)}억 원 반영, 전년 대비 {random.randint(5, 30)}% 증가 -"),
        ("p", f"□ 보건복지부는 {주제}의 지원 대상을 확대하고 서비스 단가를 인상하는 내용을 담은 개선 방안을 발표하였다."),
        ("p", "□ 이번 개선 방안은 현장 의견 수렴 결과를 바탕으로 마련되었으며, 서비스 이용자와 가족의 부담을 줄이는 데 중점을 두었다."),
        ("p", f"  ○ 우선, 지원 대상을 현행 {random.randint(1, 3)}만 명에서 {random.randint(4, 6)}만 명으로 늘리고, "
              "시간당 단가를 인상하여 제공기관의 인력 확보를 지원한다."),
        ("p", "  ○ 또한, 시·도별 서비스 격차를 줄이기 위해 지역 여건을 반영한 맞춤형 지원 모델을 단계적으로 도입한다."),
        ("p", "□ 담당 국장은 \"이번 조치로 당사자의 일상생활 참여가 한층 넓어질 것으로 기대한다\"며 "
              "\"현장의 목소리를 지속적으로 듣겠다\"고 밝혔다."),
        ("p", f"담당 부서: {random.choice(부서들)} / 문의: 044-202-0000"),
    ]


def 문서_회의(작성일):
    회의명 = random.choice(회의명들)
    return [
        ("title", f"{회의명} 결과 보고"),
        ("h", "1. 회의 개요"),
        ("p", f"  ○ 일시: {작성일:%Y. %m. %d.} 14:00~16:00"),
        ("p", "  ○ 장소: 정부세종청사 ○동 회의실"),
        ("p", f"  ○ 참석: 과장 및 담당 사무관·주무관 등 {random.randint(6, 25)}명"),
        ("h", "2. 주요 논의사항"),
        *[("p", f"  ○ {x}") for x in random.sample(논의들, 4)],
        ("h", "3. 결정 사항"),
        *[("p", f"  ○ {x}") for x in random.sample(결정들, 2)],
        ("h", "4. 향후 조치"),
        ("p", "  ○ 회의 결과를 관계기관에 공유하고 이행 상황을 점검"),
        ("p", f"  ○ 차기 회의: {작성일 + timedelta(days=14):%m월 %d일} 개최 예정"),
    ]


def 문서_국회(작성일):
    주제 = random.choice(서비스들)
    return [
        ("title", "국회 서면질의 답변서"),
        ("p", f"질의 의원: {random.choice('가나다라마바사')} 의원 (보건복지위원회)"),
        ("p", f"질의 일자: {작성일:%Y. %m. %d.}"),
        ("h", "질의 요지"),
        ("p", f"  ○ {주제} 관련 최근 3년간 추진 실적과 향후 개선 방안은?"),
        ("h", "답변"),
        ("p", f"  ○ 최근 3년간 관련 사업은 지원 인원과 서비스 제공 시간이 꾸준히 증가하였으며, "
              f"2026년 10월 기준 이용자는 약 {random.randint(8, 95) * 1000:,}명입니다."),
        ("p", "  ○ 다만, 지역별 제공기관 분포에 차이가 있어 일부 지역에서는 서비스 대기가 발생하고 있는 것으로 파악하고 있습니다."),
        ("p", "  ○ 이에 따라 제공기관 확충과 종사자 교육 강화를 추진하고, 의원님께서 지적하신 사항을 면밀히 검토하여 제도 개선에 반영하겠습니다."),
        ("p", "  ○ 아울러 국정감사 지적사항에 대한 조치 결과를 정리하여 별도로 보고드리겠습니다."),
        ("p", "붙임: 연도별 추진 실적 1부."),
    ]


def 문서_계획(작성일):
    주제 = random.choice(계획주제들)
    return [
        ("title", f"2027년 {주제} 추진계획(안)"),
        ("h", "Ⅰ. 추진 배경"),
        ("p", "  ○ 당사자 중심의 서비스 전달 체계 구축에 대한 사회적 요구 증가"),
        ("p", "  ○ 지역 간 서비스 격차 해소와 지속 가능한 지원 기반 마련 필요"),
        ("h", "Ⅱ. 추진 목표"),
        ("p", "  ○ 비전: 모두가 함께하는 포용 사회"),
        ("p", f"  ○ 목표: 서비스 이용자 {random.randint(10, 30)}% 확대, 만족도 {random.randint(80, 90)}점 달성"),
        ("h", "Ⅲ. 추진 과제"),
        ("p", "  ① 맞춤형 서비스 확대 및 지원 대상 단계적 확대"),
        ("p", "  ② 제공기관 확충과 종사자 전문성 강화"),
        ("p", "  ③ 지역 중심 지원 체계 구축"),
        ("p", "  ④ 성과 관리 및 현장 점검 강화"),
        ("h", "Ⅳ. 추진 일정"),
        ("p", "  ○ 1분기: 세부 시행지침 마련 및 시·도 안내"),
        ("p", "  ○ 2분기: 사업 착수 및 현장 점검"),
        ("p", "  ○ 3분기: 중간 점검 및 보완"),
        ("p", "  ○ 4분기: 성과 평가 및 차년도 계획 수립"),
        ("h", "Ⅴ. 행정사항"),
        ("p", f"  ○ 시·도는 세부 시행 계획을 수립하여 {random.randint(1, 3)}월 {random.randint(10, 28)}일까지 제출"),
    ]


def 문서_예산(작성일):
    사업 = random.choice(사업들)
    요구액 = random.randint(2000, 60000)
    증감 = random.randint(-1500, 6000)
    표 = [["항목", "단가(천원)", "수량", "산출액(천원)"]]
    for 항목 in random.sample(["인건비", "운영비", "교육비", "시설비", "장비 구입비", "사업비"], 4):
        단가, 수량 = random.choice([150, 320, 2500, 3100, 1200]), random.randint(10, 400)
        표.append([항목, f"{단가:,}", str(수량), f"{단가 * 수량:,}"])
    return [
        ("title", f"2027년 예산 요구 검토 보고 ({사업})"),
        ("h", "1. 요구 개요"),
        ("p", f"  ○ 2027년 요구액: {요구액:,}백만 원 (전년 대비 {증감:+,}백만 원)"),
        ("h", "2. 세부 산출근거"),
        ("table", 표),
        ("h", "3. 증액 사유"),
        ("p", "  ○ 서비스 이용자 증가에 따른 지원 인원 확대 필요"),
        ("p", "  ○ 최저임금 인상분을 반영한 종사자 인건비 단가 조정"),
        ("h", "4. 검토 의견"),
        ("p", "  ○ 집행 실적과 수요 전망을 고려할 때 요구액의 일부 조정이 필요하며, 산출근거 보완 후 재검토 예정"),
    ]


def 문서_메모(작성일):
    return [("p", "메모"), ("p", "- 내일 오전 10시 과장님께 전화드리기"),
            ("p", "- 택배 수령 확인"), ("p", "- 다음 주 화요일 교육 신청 마감"), ("p", "- 점심 약속 장소 정하기")]


# ═══════════════════════ 엑셀 내용 만들기 (약 1500자) ═══════════════════════
def 글자수(행들):
    return sum(len(str(c)) for r in 행들 for c in r if c not in ("", None))


def 엑셀표(제목, 머리, 행함수, 목표=1500):
    행들 = [[제목], [], 머리]
    i = 1
    while 글자수(행들) < 목표:
        행들.append(행함수(i))
        i += 1
    return 행들


def 아무날(월들):
    return datetime(2026, random.choice(월들), random.randint(1, 28))


def 표_예산집행():
    def 행(i):
        예산 = random.randint(300, 48000)
        집행 = int(예산 * random.uniform(0.35, 0.98))
        return [i, 사업들[(i - 1) % len(사업들)], random.choice(["인건비", "사업비", "운영비", "보조금"]),
                예산, 집행, round(집행 / 예산 * 100, 1), random.choice(부서들),
                random.choice(["정상 집행", "하반기 집중 집행 예정", "불용 예상액 발생", "이월 검토 필요", "집행 부진 사유 소명 필요"])]
    return 엑셀표("2026년 장애인 정책 사업별 예산 집행 현황 (10월 말 기준)",
               ["연번", "사업명", "세부내역", "예산액(백만원)", "집행액(백만원)", "집행률(%)", "담당부서", "비고"], 행), \
        [6, 28, 10, 14, 14, 10, 16, 24]


def 표_국회요구():
    요구들 = ["최근 3년간 장애인 일자리 사업 집행 현황", "시·도별 발달장애인 주간활동 서비스 이용자 수",
              "장애인 거주시설 인권침해 신고 및 조치 현황", "장애인 활동지원 서비스 단가 산정 근거",
              "장애인 보조기기 지원 품목별 실적", "장애인 의무고용 이행 현황", "장애인 연금 수급자 추이"]

    def 행(i):
        요구일 = 아무날([9, 10])
        return [f"2026-보복-{i:03d}", f"{random.choice('가나다라마바사')} 의원실", f"{요구일:%Y-%m-%d}",
                random.choice(요구들), random.choice(부서들), f"{요구일 + timedelta(days=7):%Y-%m-%d}",
                random.choice(["제출 완료", "작성 중", "검토 중", "기한 연장 요청"])]
    return 엑셀표("국회 보건복지위원회 요구자료 접수·처리 현황",
               ["접수번호", "요구 의원실", "요구일", "요구 내용", "담당부서", "제출기한", "처리상태"], 행), \
        [14, 12, 12, 42, 16, 12, 14]


def 표_산출근거():
    def 행(i):
        단가 = random.choice([150, 320, 2500, 3100, 45, 1200])
        수량, 개월 = random.randint(5, 400), random.choice([1, 6, 12])
        return [사업들[(i - 1) % len(사업들)], random.choice(["인건비", "운영비", "교육비", "시설비", "장비 구입비"]),
                단가, 수량, 개월, 단가 * 수량 * 개월, f"{단가:,}천원 × {수량}명 × {개월}개월"]
    return 엑셀표("2027년 예산 요구 산출근거",
               ["사업명", "항목", "단가(천원)", "수량", "개월", "산출액(천원)", "산출근거"], 행), \
        [28, 12, 12, 8, 8, 14, 28]


def 표_회의결과():
    def 행(i):
        return [random.choice(회의명들), f"{아무날(range(1, 11)):%Y. %m. %d.}",
                random.choice(["세종청사 회의실", "서울 사무소", "화상회의", "한국장애인개발원"]),
                random.randint(6, 40), random.choice(논의들), random.choice(결정들)]
    return 엑셀표("2026년 회의 개최 결과 및 후속 조치 현황",
               ["회의명", "개최일", "장소", "참석 인원", "주요 논의사항", "후속 조치"], 행), \
        [18, 14, 18, 10, 32, 28]


def 표_추진일정():
    세부들 = ["맞춤형 일자리 발굴", "공공기관 의무고용 점검", "저상버스 도입 확대", "특별교통수단 운영 개선",
              "주간활동 서비스 확대", "가족 휴식 지원", "인권 실태 조사", "공공 웹사이트 접근성 점검"]

    def 행(i):
        return [random.choice(["일자리 확대", "이동권 증진", "돌봄 강화", "권익 보호", "정보 접근성 제고"]),
                random.choice(세부들), random.choice(["1분기", "2분기", "3분기", "4분기", "상반기", "하반기", "연중"]),
                random.choice(부서들), random.choice(기관들),
                random.choice(["세부 지침 마련 및 시·도 안내", "시범 사업 운영", "현장 점검 및 컨설팅",
                               "성과 분석 및 개선안 도출", "관계기관 협의체 운영"])]
    return 엑셀표("2027년 장애인 정책 추진계획 세부 일정표",
               ["추진과제", "세부과제", "추진 시기", "주관", "협조", "추진 내용"], 행), \
        [16, 24, 10, 16, 18, 30]


def 표_국감조치():
    def 행(i):
        return [i, f"{random.choice('가나다라마바사')} 의원",
                random.choice(["장애인 거주시설 인권침해 대응 미흡", "활동지원 서비스 지역 격차 해소 필요",
                               "보조기기 지원 절차 간소화 필요", "장애인 일자리 사업 성과 관리 부실",
                               "발달장애인 돌봄 공백 대책 마련 필요"]),
                random.choice(["점검 체계 개선 및 매뉴얼 개정", "지역별 제공기관 확충", "신청 서류 간소화 추진",
                               "성과 지표 개편", "24시간 지원 모델 시범 운영"]),
                random.choice(["조치 완료", "추진 중", "검토 중"]), random.choice(["완료", "진행", "미착수"])]
    return 엑셀표("2026년 국정감사 지적사항 조치 현황",
               ["연번", "지적 의원", "지적사항", "조치계획", "조치결과", "완료 여부"], 행), \
        [6, 12, 36, 30, 12, 10]


def 표_보도모니터링():
    def 행(i):
        return [f"2026-11-{random.randint(1, 20):02d}", random.choice(["○○일보", "△△신문", "□□뉴스", "◇◇방송", "☆☆경제"]),
                random.choice(["장애인 활동지원 서비스 대기 길어져", "발달장애인 주간활동 서비스 만족도 높아",
                               "장애인 일자리 예산 확대에도 현장은 체감 못해", "보조기기 지원 절차 간소화 환영",
                               "장애인 거주시설 점검 강화 필요"]),
                random.choice(["긍정", "부정", "중립"]),
                random.choice(["설명자료 배포", "해명자료 배포", "보도참고자료 제공", "대응 불요"]),
                random.choice(["통계 수치 오류 정정 요청", "정책 추진 현황 설명", "후속 보도 모니터링", "관련 부서 공유", "추가 취재 대응"])]
    return 엑셀표("언론 보도 모니터링 결과 (2026년 11월)",
               ["보도일", "언론사", "제목", "보도 유형", "대응", "대응 내용"], 행), \
        [12, 12, 40, 10, 18, 24]


def 표_시도회의():
    def 행(i):
        시도 = 시도들[(i - 1) % len(시도들)]
        return [f"{(i - 1) // len(시도들) + 1}차", 시도, f"{시도} 장애인복지과", random.choice(["사무관", "주무관", "팀장"]),
                random.choice(["참석", "참석", "불참(서면 의견 제출)"]),
                random.choice(["인력 증원 필요", "지침 해석 통일 요청", "전산 시스템 개선 요청", "교육 기회 확대 요청", "특이사항 없음"])]
    return 엑셀표("시·도 장애인 업무 담당자 회의 참석 현황",
               ["차수", "시·도", "참석자 소속", "직급", "참석 여부", "건의사항"], 행), \
        [8, 8, 20, 10, 22, 24]


def 표_대상자명단():
    성들, 이름들 = "김이박최정강조윤장임", ["민준", "서연", "도윤", "하은", "지호", "수아", "예준", "지민", "현우", "서윤"]

    def 행(i):
        return [i, random.choice(성들) + random.choice(이름들),
                f"010-{random.randint(1000, 9999)}-{random.randint(1000, 9999)}", random.choice(시도들),
                random.choice(["전동휠체어", "보청기", "점자정보단말기", "음성인식 소프트웨어", "욕창방지 매트리스"]),
                random.randint(200, 3500)]
    return 엑셀표("2026년 보조기기 지원 대상자 명단 (연습용 가짜 정보)",
               ["연번", "성명", "연락처", "시·도", "지원 품목", "지원 금액(천원)"], 행), \
        [6, 10, 16, 8, 22, 16]


def 표_총괄():
    def 행(i):
        a = random.randint(1000, 50000)
        b = int(a * random.uniform(0.9, 1.3))
        return [사업들[(i - 1) % len(사업들)], a, b, b - a,
                random.choice(["대상 확대", "단가 인상", "신규 과제 추진", "현행 유지", "제도 개선 병행"]),
                random.choice(["증액 요구", "동결", "감액 조정"])]
    return 엑셀표("2027년 예산 요구 및 사업 추진계획 총괄표",
               ["사업명", "2026 예산(백만원)", "2027 요구액(백만원)", "증감", "추진계획", "비고"], 행), \
        [28, 18, 20, 10, 18, 12]


# ═══════════════════════ 저장 + 정답표 기록 ═══════════════════════
정답표 = []
한글작업 = []


def 기록(이름, 묶음, 내용분류, 이름이암시, 작성일, 저장일, 비고=""):
    정답표.append({"파일": 이름, "묶음": 묶음, "내용 기준 정답": 내용분류, "이름이 암시하는 분류": 이름이암시,
                   "작성일": f"{작성일:%Y-%m-%d %H:%M}", "저장일(수정한 날짜)": f"{저장일:%Y-%m-%d %H:%M}", "비고": 비고})


def 문서저장(이름, 블록들, 작성일, 저장일=None):
    저장일 = 저장일 or 저장일만들기(작성일)
    path = 폴더 / 이름
    확장자 = path.suffix.lower()
    if 확장자 == ".docx":
        워드저장(path, 블록들, 작성일, 저장일)
    elif 확장자 == ".txt":
        path.write_text("\n".join(줄로(블록들)), encoding="utf-8")
    elif 확장자 == ".hwp":
        한글작업.append({"path": str(path), "lines": 줄로(블록들), "saved": 저장일.strftime("%Y-%m-%d %H:%M:%S")})
        return 저장일
    수정날짜바꾸기(path, 저장일)
    return 저장일


def 엑셀파일저장(이름, 표와너비, 작성일, 표시작=2, 표끝=None):
    행들, 너비 = 표와너비
    저장일 = 저장일만들기(작성일)
    path = 폴더 / 이름
    엑셀저장(path, 행들, 너비, 표시작, len(행들) - 1 if 표끝 is None else 표끝, 작성일, 저장일)
    수정날짜바꾸기(path, 저장일)
    return 저장일


문서함수 = {"보도자료": 문서_보도, "회의": 문서_회의, "국회": 문서_국회, "계획": 문서_계획, "예산": 문서_예산, "기타": 문서_메모}

# ── A. 버전 파일 10개: 작성일_주제_vN ─────────────────────────────
버전들 = [
    ("장애인정책추진계획", 1, datetime(2026, 3, 2, 10, 15), "docx", "계획"),
    ("장애인정책추진계획", 2, datetime(2026, 3, 10, 14, 0), "docx", "계획"),
    ("장애인정책추진계획", 3, datetime(2026, 3, 18, 9, 30), "hwp", "계획"),
    ("장애인정책추진계획", 4, datetime(2026, 3, 25, 16, 40), "docx", "계획"),
    ("국감답변자료", 1, datetime(2026, 9, 15, 11, 20), "txt", "국회"),
    ("국감답변자료", 2, datetime(2026, 9, 22, 15, 5), "docx", "국회"),
    ("국감답변자료", 5, datetime(2026, 10, 5, 10, 0), "hwp", "국회"),
    ("복지예산보도자료", 1, datetime(2026, 8, 20, 9, 45), "docx", "보도자료"),
    ("복지예산보도자료", 7, datetime(2026, 9, 1, 13, 30), "txt", "보도자료"),
    ("복지예산보도자료", 10, datetime(2026, 9, 11, 17, 10), "docx", "보도자료"),
]
수정메모들 = ["과장님 검토 의견 반영", "통계 수치 최신화", "문구 수정", "국장님 보고 후 일부 과제 조정",
              "관계부처 의견 반영", "오탈자 수정"]
for 주제, v, 작성일, 확장자, 분류 in 버전들:
    이름 = f"{작성일:%Y%m%d}_{주제}_v{v}.{확장자}"
    블록 = 문서함수[분류](작성일)
    블록.insert(1, ("p", f"※ v{v} 수정사항: {random.choice(수정메모들)}"))
    저장일 = 작성일 + timedelta(days=random.randint(3, 20), hours=random.randint(1, 6), minutes=random.randint(0, 59))
    문서저장(이름, 블록, 작성일, 저장일)
    기록(이름, "A.버전", 분류, 분류, 작성일, 저장일, "이름의 날짜 = 작성일, 수정한 날짜 = 저장일")

# ── B. 엑셀 10개 (내용 약 1500자) ─────────────────────────────────
엑셀들 = [
    ("임시_예산집행현황.xlsx", 표_예산집행, "예산", "예산", ""),
    ("임시1.xlsx", 표_국회요구, "국회", "-", "이름에 힌트 없음"),
    ("회의자료_정리.xlsx", 표_산출근거, "예산", "회의", "이름≠내용"),
    ("보도자료_통계.xlsx", 표_회의결과, "회의", "보도자료", "이름≠내용"),
    ("새 통합 문서 (2).xlsx", 표_추진일정, "계획", "-", "이름에 힌트 없음"),
    ("임시_집계.xlsx", 표_국감조치, "국회", "-", "이름에 힌트 없음"),
    ("예산_최종.xlsx", 표_보도모니터링, "보도자료", "예산", "이름≠내용"),
    ("temp_0812.xlsx", 표_시도회의, "회의", "-", "이름에 힌트 없음"),
    ("임시_명단.xlsx", 표_대상자명단, "개인정보_확인필요", "-", "가짜 전화번호 포함"),
    ("작업중.xlsx", 표_총괄, "예산", "-", "예산+계획 섞임"),
]
for 이름, 표함수, 분류, 암시, 비고 in 엑셀들:
    작성일 = 랜덤작성일()
    표 = 표함수()
    저장일 = 엑셀파일저장(이름, 표, 작성일)
    기록(이름, "B.엑셀", 분류, 암시, 작성일, 저장일, f"{비고} / 약 {글자수(표[0])}자".strip(" /"))

# ── C. 이름과 내용이 안 맞는 파일 10개 ────────────────────────────
불일치들 = [
    ("회의록_최종.docx", "보도자료", "회의"),
    ("예산안_v2_진짜.docx", "회의", "예산"),
    ("보도자료_초안.hwp", "국회", "보도자료"),
    ("국회답변.docx", "계획", "국회"),
    ("계획안.txt", "예산", "계획"),
    ("임시_회의.hwp", "예산", "회의"),
    ("임시저장_보도.docx", "회의", "보도자료"),
    ("임시_국감.txt", "보도자료", "국회"),
    ("임시_계획_수정.hwp", "국회", "계획"),
    ("임시_예산참고.docx", "계획", "예산"),
]
for 이름, 분류, 암시 in 불일치들:
    작성일 = 랜덤작성일()
    저장일 = 문서저장(이름, 문서함수[분류](작성일), 작성일)
    기록(이름, "C.이름≠내용", 분류, 암시, 작성일, 저장일, "이름≠내용")

# ── D. 양식 10개 (빈칸만 있는 서식) ──────────────────────────────
빈줄 = lambda n, k: [[""] * k for _ in range(n)]

양식엑셀 = [
    ("출장신청서_양식.xlsx", "기타(출장)",
     ([["출장 신청서"], [], ["소속", ""], ["직급", ""], ["성명", ""],
       ["출장 기간", "      년    월    일  ~      년    월    일"], ["출장지", ""], ["출장 목적", ""],
       ["동행자", ""], ["소요 경비", ""], ["신청일", "      년    월    일"], ["신청인", "                    (서명)"]],
      [16, 52]), 2, None),
    ("예산요구서(양식).xlsx", "예산",
     ([["2027년 예산 요구서 (양식)"], ["부서명:"], ["사업명", "항목", "단가(천원)", "수량", "산출액(천원)", "산출근거"],
       *빈줄(12, 6), [], ["※ 작성 요령: 산출근거는 '단가 × 수량 × 개월' 형식으로 작성"]],
      [24, 14, 12, 8, 14, 30]), 2, 14),
    ("참석자명단_양식.xlsx", "회의",
     ([["회의 참석자 명단"], ["회의명:"], ["일시:"], ["장소:"], [],
       ["연번", "소속", "직급", "성명", "연락처", "서명"], *[[n, "", "", "", "", ""] for n in range(1, 16)]],
      [6, 22, 10, 12, 18, 12]), 5, None),
    ("임시_서식.xlsx", "기타(실적보고)",
     ([["분기별 사업 실적 보고 (서식)"], ["작성 부서:", "", "작성자:"], [],
       ["사업명", "연간 목표", "1분기", "2분기", "3분기", "4분기", "달성률(%)", "비고"], *빈줄(10, 8)],
      [24, 12, 10, 10, 10, 10, 12, 16]), 3, None),
]
for 이름, 주제, 표, 시작, 끝 in 양식엑셀:
    작성일 = 랜덤작성일()
    저장일 = 엑셀파일저장(이름, 표, 작성일, 시작, 끝)
    기록(이름, "D.양식", "양식", 주제, 작성일, 저장일, "빈칸만 있는 서식")

양식문서 = [
    ("회의록 양식.docx", "회의", [
        ("title", "회의록"),
        ("table", [["회의명", ""], ["일시", ""], ["장소", ""], ["참석자", ""], ["안건", ""],
                   ["논의 내용", ""], ["결정 사항", ""], ["향후 조치", ""]]),
        ("p", "작성자:                         (인)")]),
    ("보도자료_서식.docx", "보도자료", [
        ("title", "보도자료"),
        ("table", [["배포 일시", "", "보도 시점", ""], ["담당 부서", "", "담당자", ""], ["연락처", "", "", ""]]),
        ("h", "(제목을 입력하세요)"), ("p", "- (부제목) -"),
        ("p", "□ "), ("p", "  ○ "), ("p", "□ "), ("p", "  ○ "), ("p", "※ 붙임: ")]),
    ("임시_양식.docx", "기타(결과보고)", [
        ("title", "결과 보고서"),
        ("p", "1. 개요"), ("p", "  ○ 일시: "), ("p", "  ○ 장소: "), ("p", "  ○ 참석: "),
        ("p", "2. 주요 내용"), ("p", "  ○ "), ("p", "3. 향후 조치"), ("p", "  ○ "), ("p", "붙임 "),
        ("table", [["작성", "검토", "결재"], ["", "", ""]])]),
    ("국회요구자료_답변서식.hwp", "국회", [("p", x) for x in [
        "국회 요구자료 답변서", "", "요구 의원: ________________", "요구 번호: ________________",
        "요구 일자: ________________", "", "1. 요구 내용", "", "", "2. 답변", "", "", "3. 붙임 자료", "", "",
        "담당 부서: __________   담당자: __________   연락처: __________"]]),
    ("사업계획서_양식.hwp", "계획", [("p", x) for x in [
        "사업계획서", "", "1. 사업 개요", "  가. 사업명: ", "  나. 사업 기간: ", "  다. 사업 대상: ", "",
        "2. 추진 배경 및 필요성", "", "", "3. 세부 추진 내용", "", "", "4. 추진 일정", "", "",
        "5. 소요 재원", "", "", "6. 기대 효과", ""]]),
    ("임시_서식2.hwp", "기타(출장결과)", [("p", x) for x in [
        "출장 결과 보고서", "", "출장자: __________ (소속 / 직급 / 성명)",
        "출장 기간: ____년 __월 __일 ~ ____년 __월 __일", "출장지: __________", "",
        "1. 출장 목적", "", "2. 주요 활동 내용", "", "3. 결과 및 건의사항", "",
        "보고일: ____년 __월 __일", "보고자: __________ (서명)"]]),
]
for 이름, 주제, 블록 in 양식문서:
    작성일 = 랜덤작성일()
    저장일 = 문서저장(이름, 블록, 작성일)
    기록(이름, "D.양식", "양식", 주제, 작성일, 저장일, "빈칸만 있는 서식")

# ── E. 일반 임시 파일 10개 (이름은 임시, 내용은 정상) ──────────────
일반들 = [
    ("임시 (51).docx", "회의"), ("임시_작성중.docx", "계획"), ("임시저장 (2).docx", "국회"),
    ("임시문서.docx", "예산"), ("임시 (52).hwp", "보도자료"), ("임시_검토.hwp", "회의"),
    ("임시파일.hwp", "계획"), ("임시_메모.txt", "기타"), ("임시 (53).txt", "국회"), ("임시_참고.txt", "예산"),
]
for 이름, 분류 in 일반들:
    작성일 = 랜덤작성일()
    저장일 = 문서저장(이름, 문서함수[분류](작성일), 작성일)
    기록(이름, "E.일반 임시", 분류, "-", 작성일, 저장일, "업무와 무관한 메모" if 분류 == "기타" else "")

# ═══════════════════════ 마무리 ═══════════════════════
with open(코드폴더 / "정답표_추가50.csv", "w", encoding="utf-8-sig", newline="") as f:
    w = csv.DictWriter(f, fieldnames=list(정답표[0]))
    w.writeheader()
    w.writerows(정답표)

(코드폴더 / "hwp_jobs.json").write_text(json.dumps(한글작업, ensure_ascii=False, indent=1), encoding="utf-8")

print(f"워드·엑셀·텍스트 {len(정답표) - len(한글작업)}개를 만들었어요 → {폴더}")
print(f"한글 파일 {len(한글작업)}개는 make_hwp.ps1 로 만들어요.")
print(f"정답표: {코드폴더 / '정답표_추가50.csv'}")
