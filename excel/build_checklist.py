"""체크리스트 xlsx 에 버튼 두 개([계산서 만들기], [새로고침])와 '설정' 시트를 넣어 xlsm 으로 만든다.

사용: python build_checklist.py 체크리스트.xlsx 결과.xlsm
체크박스·수식·드롭다운이 그대로 남도록 시트 XML 은 필요한 곳만 고친다.
"""
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from vba_project import build

HERE = Path(__file__).parent
SETTINGS = [
    ("항목", "값", "설명"),
    ("견적 폴더", r"D:\01. 더스퀘어원\02.견적서\2026\01. 소량견적", "[새로고침]이 견적서를 찾는 폴더입니다. 폴더를 바꾸려면 이 칸만 고치세요."),
    ("파일 이름 단어", "택배,퀵,완료", "파일 이름에 이 단어 중 하나가 있으면 목록에 넣습니다. 쉼표로 구분합니다."),
    ("폴더 이름 단어", "완료", "이름에 이 단어가 있는 하위 폴더는 그 안의 견적서를 모두 목록에 넣습니다."),
    ("제외 폴더", "00.완료,00.취소", "위 단어가 있어도 보지 않는 폴더입니다. 00.완료는 발행이 끝난 견적서를 두는 곳이라 뺍니다."),
    ("요청 폴더", r"D:\07.구글드리이브 동기화 폴더\더스퀘어원\업체 사업자등록증\계산서 요청", "[계산서 만들기]가 서버와 주고받는 폴더입니다. 구글 드라이브로 동기화되는 곳이어야 합니다."),
]
HELP = [
    "[계산서 만들기] 버튼: 발행 요청에 체크된 새 건을 이카운트 매출전표로 저장합니다. 보내기 전에 목록과 합계를 보여 주고, 1~3분 안에 처리 결과 칸에 전표번호가 적힙니다. 저장된 줄은 완료 시트로, 견적서 파일은 00.완료 폴더로 옮겨지고, 다시 저장되거나 새로고침으로 돌아오지 않습니다. 국세청 전송은 이카운트에서 직접 하세요.",
    "[새로고침] 버튼: 설정 시트의 견적 폴더를 다시 읽어 새 견적서를 추가하고, 아직 저장하지 않은 건의 금액과 날짜를 견적서에 맞춥니다. 체크, 고친 업체명, 직접 선택, 처리 결과, 완료 기록은 그대로 둡니다.",
]
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PX = 9525


def sub1(pattern, repl, s):
    s, n = re.subn(pattern, lambda m: repl(m) if callable(repl) else repl, s, count=1, flags=re.S)
    if n != 1:
        raise ValueError(f"찾지 못함: {pattern}")
    return s


def button(i, name, macro, color, x, w, y=5, h=30):
    return (f'<xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>{x * PX}</xdr:colOff><xdr:row>0</xdr:row>'
            f'<xdr:rowOff>{y * PX}</xdr:rowOff></xdr:from><xdr:ext cx="{w * PX}" cy="{h * PX}"/>'
            f'<xdr:sp macro="[0]!{macro}" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{i + 1}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{w * PX}" cy="{h * PX}"/></a:xfrm>'
            f'<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:ln w="9525"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></xdr:spPr>'
            f'<xdr:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"/><a:p><a:pPr algn="ctr"/>'
            f'<a:r><a:rPr lang="ko-KR" sz="1100" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            f'<a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/></a:rPr><a:t>{name}</a:t></a:r></a:p></xdr:txBody></xdr:sp>'
            f'<xdr:clientData fPrintsWithSheet="0"/></xdr:oneCellAnchor>')


def convert(src, dst):
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}
    txt = {n: parts[n].decode("utf-8") for n in parts if n.endswith((".xml", ".rels"))}

    wb = txt["xl/workbook.xml"]
    rels = dict(re.findall(r'<Relationship Id="([^"]+)"[^>]*Target="([^"]+)"', txt["xl/_rels/workbook.xml.rels"]))
    sheets = re.findall(r'<sheet name="([^"]+)" sheetId="(\d+)" r:id="([^"]+)"', wb)
    path = {name: "xl/" + rels[rid] for name, _, rid in sheets}
    code = {name: f"Sheet{i + 1}" for i, (name, _, _) in enumerate(sheets)}

    # 시트마다 VBA 이름
    for name, p in path.items():
        if "<sheetPr" in txt[p]:
            raise ValueError("sheetPr 가 이미 있음")
        txt[p] = sub1(r"<dimension", f'<sheetPr codeName="{code[name]}"/><dimension', txt[p])

    # 버튼이 들어갈 제목 줄: 높이를 키우고 '파일명'은 왼쪽 정렬
    st = txt["xl/styles.xml"]
    xfs = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', st, re.S)
    first_two = re.findall(r"<xf [^>]*?/>|<xf .*?</xf>", xfs[2], re.S)
    left = re.sub(r'horizontal="\w+"', 'horizontal="left"', first_two[1])
    if left == first_two[1]:
        raise ValueError("제목 서식에 가운데 정렬이 없음")
    n = int(xfs[1])
    txt["xl/styles.xml"] = st.replace(xfs[0], f'<cellXfs count="{n + 1}">{xfs[2]}{left}</cellXfs>')
    p = path["계산서 체크리스트"]
    s = txt[p]
    s = sub1(r'(<row r="1" [^>]*?ht=")[\d.]+"', lambda m: m[1] + '30"', s)
    s = sub1(r'<c r="E1" s="1"', f'<c r="E1" s="{n}"', s)
    s = sub1(r"(<pageMargins [^>]*/>)", lambda m: m[1] + '<drawing r:id="rIdBtn"/>', s)
    if "<pageSetup" in s or p.replace("worksheets/", "worksheets/_rels/") + ".rels" in parts:
        raise ValueError("예상하지 못한 시트 구성")
    txt[p] = s
    txt[p.replace("worksheets/", "worksheets/_rels/") + ".rels"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{PKG}">'
        f'<Relationship Id="rIdBtn" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>')
    txt["xl/drawings/drawing1.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}">'
        + button(1, "계산서 만들기", "MakeInvoices", "1F6FEB", 62, 122) + button(2, "새로고침", "RefreshList", "3C7D4F", 190, 98)
        + "</xdr:wsDr>")

    # 안내 추가
    p = path["안내"]
    last = max(int(x) for x in re.findall(r'<row r="(\d+)"', txt[p]))
    style = re.search(r'<c r="A1" s="(\d+)"', txt[p])
    sty = f' s="{style[1]}"' if style else ""
    add = "".join(f'<row r="{last + i}"><c r="A{last + i}"{sty} t="inlineStr"><is><t>{escape(t)}</t></is></c></row>'
                  for i, t in enumerate(HELP, 1))
    txt[p] = sub1(r"</sheetData>", add + "</sheetData>", txt[p])
    txt[p] = sub1(r'<dimension ref="A1:A\d+"', f'<dimension ref="A1:A{last + len(HELP)}"', txt[p])

    # 설정 시트
    code["설정"] = f"Sheet{len(sheets) + 1}"
    rows = "".join(
        f'<row r="{r}">' + "".join(
            f'<c r="{"ABC"[c]}{r}" s="{1 if r == 1 else 0}" t="inlineStr"><is><t>{escape(v)}</t></is></c>' for c, v in enumerate(vals))
        + "</row>" for r, vals in enumerate(SETTINGS, 1))
    txt["xl/worksheets/sheetSettings.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}"><sheetPr codeName="{code["설정"]}"/>'
        f'<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="75" customWidth="1"/>'
        f'<col min="3" max="3" width="95" customWidth="1"/></cols><sheetData>{rows}</sheetData></worksheet>')

    # 통합 문서
    wb = sub1(r"<workbookPr ", '<workbookPr codeName="ThisWorkbook" ', wb)
    sid = max(int(x[1]) for x in sheets) + 1
    wb = sub1(r"</sheets>", f'<sheet name="설정" sheetId="{sid}" r:id="rIdSet"/></sheets>', wb)
    wb = sub1(r"<calcPr ", '<calcPr fullCalcOnLoad="1" ', wb)
    txt["xl/workbook.xml"] = wb
    txt["xl/_rels/workbook.xml.rels"] = sub1(
        r"</Relationships>", f'<Relationship Id="rIdSet" Type="{REL}/worksheet" Target="worksheets/sheetSettings.xml"/>'
        '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'
        "</Relationships>", txt["xl/_rels/workbook.xml.rels"])
    ct = txt["[Content_Types].xml"]
    ct = ct.replace("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                    "application/vnd.ms-excel.sheet.macroEnabled.main+xml")
    ct = sub1(r"</Types>", '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
              '<Override PartName="/xl/worksheets/sheetSettings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
              '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>', ct)
    txt["[Content_Types].xml"] = ct

    mods = [{"name": "ThisWorkbook", "kind": "workbook", "code": (HERE / "this_workbook.cls").read_text(encoding="utf-8")}]
    mods += [{"name": c, "kind": "sheet", "code": ""} for c in code.values()]
    mods.append({"name": "InvoiceButton", "kind": "std", "code": (HERE / "invoice_button.bas").read_text(encoding="utf-8")})
    for k, v in txt.items():
        parts[k] = v.encode("utf-8")
    parts["xl/vbaProject.bin"] = build(mods)
    order = ["[Content_Types].xml"] + [k for k in parts if k != "[Content_Types].xml"]
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for k in order:
            z.writestr(k, parts[k])


if __name__ == "__main__":
    convert(sys.argv[1], sys.argv[2])
