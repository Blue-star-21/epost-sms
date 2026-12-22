"""우체국 이용내역 엑셀 -> 받는 분에게 등기번호 문자 발송.

환경변수 (서버의 .env 파일):
  EPOST_ID, EPOST_PW          인터넷우체국 로그인
  SOLAPI_API_KEY, SOLAPI_API_SECRET
  SENDER_NUMBER               솔라피에 등록한 발신번호
  MESSAGE_TEMPLATE            (선택) {name} {tracking} 사용 가능
  DRY_RUN                     "1"(기본) 이면 실제 발송 안 함
  TEST_TO                     (선택) 지정하면 모든 문자를 이 번호로만 보냄
"""
import argparse
import os
import re
import sys
from pathlib import Path

import pandas as pd

DEFAULT_TEMPLATE = (
    "[더스퀘어원 제품 발송 안내] {name}님, 주문하신 상품이 오늘 우체국택배로 발송되었습니다.\n"
    "등기번호: {tracking}\n"
    "조회: https://service.epost.go.kr/trace.RetrieveDomRigiTraceList.comm?sid1={tracking}"
)

NAME_KEYS = ["받는분", "받는 분", "수취인", "수령인", "수신인"]
PHONE_KEYS = ["휴대폰", "휴대전화", "핸드폰", "전화", "연락처"]
TRACK_KEYS = ["등기번호", "운송장", "송장번호"]
DATE_KEYS = ["사전접수일", "접수일"]
SENT_LOG = Path("data/sent.txt")


def find_col(columns, keys, exclude=()):
    for k in keys:
        for c in columns:
            cs = str(c).replace(" ", "")
            if k.replace(" ", "") in cs and not any(e in cs for e in exclude):
                return c
    return None


def load_rows(path: Path, only_date: str | None = None):
    raw = pd.read_excel(path, header=None, dtype=str)
    # 제목줄 등이 위에 있을 수 있어 '등기번호' 가 있는 줄을 헤더로 사용
    header_idx = next(
        (i for i, row in raw.iterrows()
         if any(find_col([v], TRACK_KEYS) for v in row.dropna())), None)
    if header_idx is None:
        print(f"[SKIP] no tracking-number column: {path}")
        return []
    df = raw.iloc[header_idx + 1:].copy()
    df.columns = [str(c).strip() for c in raw.iloc[header_idx]]
    cols = list(df.columns)
    name_c = find_col(cols, NAME_KEYS)
    phone_c = find_col(cols, PHONE_KEYS, exclude=("보내는", "발송인"))
    track_c = find_col(cols, TRACK_KEYS)
    date_c = find_col(cols, DATE_KEYS)
    if not (phone_c and track_c):
        print(f"[SKIP] columns not found in {path}: {cols}")
        return []

    rows, seen = [], set()
    for _, r in df.iterrows():
        tracking = re.sub(r"\D", "", str(r.get(track_c) or ""))
        phone = re.sub(r"\D", "", str(r.get(phone_c) or ""))
        name = str(r.get(name_c) or "").strip() if name_c else ""
        if len(tracking) != 13 or not phone.startswith("01") or len(phone) not in (10, 11):
            continue
        if only_date and date_c and re.sub(r"\D", "", str(r.get(date_c)))[:8] != only_date:
            continue
        if tracking in seen:
            continue
        seen.add(tracking)
        rows.append({"name": name if name != "nan" else "", "phone": phone, "tracking": tracking})
    return rows


def mask(phone):
    return phone[:3] + "****" + phone[-4:]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("excel", nargs="+", help="엑셀 경로(여러 개 가능), 또는 sample")
    ap.add_argument("--limit", type=int, help="앞에서 N건만 (시험용)")
    ap.add_argument("--date", help="이 사전접수일(YYYYMMDD)만 발송. 생략하면 날짜 무관")
    args = ap.parse_args()

    dry = os.environ.get("DRY_RUN", "1") != "0"
    test_to = re.sub(r"\D", "", os.environ.get("TEST_TO", ""))
    template = os.environ.get("MESSAGE_TEMPLATE") or DEFAULT_TEMPLATE
    from datetime import datetime, timedelta, timezone
    today = datetime.now(timezone(timedelta(hours=9))).strftime("%Y%m%d")
    if args.date and args.date != today:
        template = template.replace("오늘 ", "")

    if args.excel == ["sample"]:
        if not test_to:
            sys.exit("sample 시험은 .env 에 TEST_TO(본인 번호)를 넣어야 합니다.")
        rows = [{"name": "테스트", "phone": test_to, "tracking": "6070000000000"}]
    else:
        rows, seen = [], set()
        for x in args.excel:
            try:
                got = load_rows(Path(x), args.date)
            except Exception as e:
                print(f"[SKIP] cannot read {x}: {e}")
                got = []
            for r in got:
                if r["tracking"] not in seen:
                    seen.add(r["tracking"]); rows.append(r)
        sent = set(SENT_LOG.read_text().split()) if SENT_LOG.exists() else set()
        skipped = [r for r in rows if r["tracking"] in sent]
        rows = [r for r in rows if r["tracking"] not in sent]
        if skipped:
            print(f"이미 보낸 {len(skipped)}건은 건너뜁니다.")
    if args.limit:
        rows = rows[:args.limit]
    print(f"발송 대상 {len(rows)}건 (DRY_RUN={'예' if dry else '아니오'}"
          f"{', 테스트번호로만 발송' if test_to else ''})")
    msgs = []
    for r in rows:
        text = template.format(name=r["name"] or "고객", tracking=r["tracking"])
        to = test_to or r["phone"]
        print(f"- {r['name'] or '(이름없음)'} {mask(r['phone'])} {r['tracking']}")
        msgs.append((to, text))

    if not msgs:
        print("보낼 건이 없습니다.")
        return
    if dry:
        print("\n[미리보기]\n" + msgs[0][1])
        print("\nDRY_RUN 이므로 실제 발송하지 않았습니다.")
        return

    from solapi import SolapiMessageService
    from solapi.model import RequestMessage

    svc = SolapiMessageService(os.environ["SOLAPI_API_KEY"], os.environ["SOLAPI_API_SECRET"])
    sender = re.sub(r"\D", "", os.environ["SENDER_NUMBER"])
    reqs = [RequestMessage(from_=sender, to=to, text=text) for to, text in msgs]
    res = svc.send(reqs)
    info = res.group_info.count
    if not test_to and args.excel != ["sample"]:
        SENT_LOG.parent.mkdir(exist_ok=True)
        with SENT_LOG.open("a") as f:
            f.writelines(r["tracking"] + "\n" for r in rows)
    print(f"발송 요청 완료: 전체 {info.total}, 성공접수 {info.registered_success}, "
          f"실패 {info.registered_failed}")


if __name__ == "__main__":
    main()
