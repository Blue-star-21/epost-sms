"""인터넷우체국 로그인 후 오늘 이용내역 엑셀 다운로드 (Playwright).

※ 메뉴 경로/선택자는 실제 화면 확인 후 채워 넣을 예정입니다.
"""
import argparse
import os
from datetime import datetime, timedelta, timezone
from pathlib import Path

from playwright.sync_api import sync_playwright

KST = timezone(timedelta(hours=9))
LIST_URL = "https://service.epost.go.kr/front.commonpostplus.ParcelRetrieveMyBefRecevList.postal"
LOGIN_URL = ("https://www.epost.go.kr/usr/login/cafzc008k01.jsp?loginType=login&s_url="
             + LIST_URL + "&login=plus_bsearch&webacc=")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=Path("today.xlsx"))
    ap.add_argument("--headed", action="store_true")
    args = ap.parse_args()
    today = datetime.now(KST).strftime("%Y%m%d")
    Path("debug").mkdir(exist_ok=True)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not args.headed)
        page = browser.new_context(locale="ko-KR", timezone_id="Asia/Seoul",
                                   accept_downloads=True).new_page()
        try:
            page.goto(LOGIN_URL, wait_until="domcontentloaded")
            page.fill("#id", os.environ["EPOST_ID"])
            page.fill("#passwd", os.environ["EPOST_PW"])
            page.click("a[onclick^='checkVal']")
            page.wait_for_url("**service.epost.go.kr/**", timeout=60000)
            page.wait_for_load_state("networkidle")

            # TODO: 우체국B2B > 국내소포 > ... 이용내역 조회 화면으로 이동, 날짜=today 조회
            with page.expect_download() as dl:
                page.click("text=엑셀")
            dl.value.save_as(args.out)
            print(f"다운로드 완료: {args.out} ({today})")
        except Exception:
            page.screenshot(path="debug/error.png", full_page=True)
            raise
        finally:
            browser.close()


if __name__ == "__main__":
    main()
