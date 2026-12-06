# 워드(.docx)·엑셀(.xlsx) 파일을 추가 설치 없이 만드는 도구 모음입니다.
# make_test_versions.py 에서 불러 써요.
import os
import zipfile
from datetime import timedelta
from xml.sax.saxutils import escape

XML머리 = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def 수정날짜바꾸기(path, 저장일):
    ts = 저장일.timestamp()
    os.utime(path, (ts, ts))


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


# ═══════════════════════ 엑셀 ═══════════════════════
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
    """행들: [[값, ...], ...]  표시작~표끝(포함) 행에는 테두리를 그려요."""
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


# ═══════════════════════ 워드 ═══════════════════════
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
    """블록들: [("title"|"h"|"p", 글) 또는 ("table", [[칸, ...], ...]), ...]"""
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
    """블록들을 텍스트 줄 목록으로 (텍스트·한글 파일용)"""
    줄들 = []
    for 종류, 값 in 블록들:
        if 종류 == "table":
            줄들 += [" | ".join(str(c) if c != "" else "          " for c in r) for r in 값]
        else:
            줄들.append(값)
    return 줄들
