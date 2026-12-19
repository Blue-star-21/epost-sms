"""인터넷우체국 로그인 -> 창구소포 이용내역에서 오늘 사전접수 건의 엑셀을 모두 받기.

사용: python download_excel.py --outdir data [--date YYYYMMDD]
받은 파일: data/<사전접수번호>.xls

※ 조회와 엑셀 다운로드만 합니다. 취소/삭제 관련 주소는 절대 호출하지 않습니다.
"""
import argparse
import os
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

from playwright.sync_api import sync_playwright

KST = timezone(timedelta(hours=9))
SVC = "https://service.epost.go.kr"
LIST_URL = SVC + "/front.commonpostplus.ParcelRetrieveMyBefRecevList.postal"
DETAIL_URL = SVC + "/commonpostplus.RetrieveMyBefRecvDtailInfo.postal?serviceType=H&tmprecevno={no}&sGubun="
EXCEL_URL = SVC + "/front.commonpostplus.TmpRecevDataToExcel.postal"
LOGIN_URL = ("https://www.epost.go.kr/usr/login/cafzc008k01.jsp?loginType=login&s_url="
             + LIST_URL + "&login=plus_bsearch&webacc=")
XLS_MAGIC = (b"\xd0\xcf\x11\xe0", b"PK\x03\x04")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--outdir", type=Path, default=Path("data"))
    ap.add_argument("--date", default=datetime.now(KST).strftime("%Y%m%d"))
    ap.add_argument("--headed", action="store_true")
    args = ap.parse_args()
    args.outdir.mkdir(parents=True, exist_ok=True)
    Path("debug").mkdir(exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not args.headed)
        ctx = browser.new_context(locale="ko-KR", timezone_id="Asia/Seoul", accept_downloads=True)
        page = ctx.new_page()
        page.on("dialog", lambda d: d.accept())  # 안내 alert 자동 확인
        try:
            page.goto(LOGIN_URL, wait_until="domcontentloaded")
            page.fill("#id", os.environ["EPOST_ID"])
            page.fill("#passwd", os.environ["EPOST_PW"])
            page.click("a[onclick^='checkVal']")
            page.wait_for_url("**service.epost.go.kr/**", timeout=90000)

            page.goto(LIST_URL, wait_until="networkidle")
            html = page.content()
            if "pageItemForm" not in html:
                raise RuntimeError("이용내역 화면을 열지 못했습니다(로그인 실패 가능).")
            nos = sorted(set(re.findall(r"openRecv\(event,'(\d{16})'", html)))
            todays = [n for n in nos if n.startswith(args.date)]
            print(f"목록 {len(nos)}건 중 {args.date} 사전접수 {len(todays)}건")

            for no in todays:
                detail = DETAIL_URL.format(no=no)
                page.goto(detail, wait_until="networkidle")
                res = ctx.request.post(EXCEL_URL, form={"tmprecevno": no},
                                       headers={"Referer": detail})
                body = res.body()
                if not body.startswith(XLS_MAGIC):
                    # 예비 방법: 화면의 엑셀 다운로드 버튼 클릭
                    with page.expect_download(timeout=60000) as dl:
                        page.click("#btnExcelDown")
                    dl.value.save_as(args.outdir / f"{no}.xls")
                else:
                    (args.outdir / f"{no}.xls").write_bytes(body)
                print(f"  받음: {no}.xls")
        except Exception:
            page.screenshot(path="debug/error.png", full_page=True)
            Path("debug/error.html").write_text(page.content())
            raise
        finally:
            browser.close()


if __name__ == "__main__":
    main()
