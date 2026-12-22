"""이미 쓰고 있는 체크리스트 xlsm 의 버튼 코드만 새것으로 바꾼다 (시트 내용은 그대로).

사용: python update_vba.py 지금파일.xlsm 새파일.xlsm
"""
import re
import sys
import zipfile
from pathlib import Path

from vba_project import build

HERE = Path(__file__).parent


def update(src, dst):
    with zipfile.ZipFile(src) as z:
        items = [(i, z.read(i)) for i in z.infolist()]
    names = {i.filename: d for i, d in items}
    wb = names["xl/workbook.xml"].decode("utf-8")
    rels = {}
    for tag in re.findall(r"<Relationship [^>]+>", names["xl/_rels/workbook.xml.rels"].decode("utf-8")):
        rels[re.search(r'Id="([^"]+)"', tag)[1]] = re.search(r'Target="([^"]+)"', tag)[1]
    if 'codeName="ThisWorkbook"' not in wb:
        raise ValueError("ThisWorkbook 이름을 찾지 못함")
    mods = [{"name": "ThisWorkbook", "kind": "workbook", "code": (HERE / "this_workbook.cls").read_text(encoding="utf-8")}]
    for tag in re.findall(r"<sheet [^>]+>", wb):
        path = "xl/" + rels[re.search(r'r:id="([^"]+)"', tag)[1]].removeprefix("/xl/")
        code = re.search(r'<sheetPr[^>]*codeName="([^"]+)"', names[path].decode("utf-8"))
        if not code:
            # 버튼 코드가 만든 시트(완료)는 VBA 편집기를 연 적이 없으면 코드 이름이 없고, 엑셀도 모듈 없이 저장한다
            continue
        mods.append({"name": code[1], "kind": "sheet", "code": ""})
    mods.append({"name": "InvoiceButton", "kind": "std", "code": (HERE / "invoice_button.bas").read_text(encoding="utf-8")})
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for i, d in items:
            z.writestr(i.filename, build(mods) if i.filename == "xl/vbaProject.bin" else d)


if __name__ == "__main__":
    update(sys.argv[1], sys.argv[2])
