"""구글 드라이브 '사업자등록증 정리.xlsx' 에서 '이카운트 등록'(R열)이 빈 줄을 이카운트 거래처로 등록.

설정 파일 (커밋 금지):
  ~/.ecount/ecount.json   {"COM_CODE": "...", "USER_ID": "...", "API_CERT_KEY": "...", "MODE": "test" | "prod",
                           "DRIVE_FILE_ID": "1e5tbEJ55LQ_ggTpnnM2ipQSSNfwy6G3F"}
  ~/.ecount/gdrive-sa.json  구글 서비스 계정 키 (파일을 이 계정 이메일에 '편집자'로 공유)

사용:
  python ecount_register.py                 # 미리보기: 보낼 값만 출력 (전송 안 함)
  python ecount_register.py --commit        # 실제 전송
  python ecount_register.py --xlsx 파일.xlsx  # 드라이브 대신 로컬 파일로 미리보기

결과: logs/ecount_YYYYMMDD_HHMMSS.csv (줄별 성공/실패 사유)
MODE=prod 이고 --commit 일 때만 성공한 줄의 R열에 '등록 YYYY-MM-DD' 를 써서 드라이브에 다시 저장합니다.
(MODE=test 는 이카운트 테스트 서버라 R열을 건드리지 않습니다.)
"""
import argparse
import csv
import io
import json
import re
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests
from openpyxl import load_workbook

KST = timezone(timedelta(hours=9))
CONF_DIR = Path.home() / ".ecount"
STATUS_HEADER = "이카운트 등록"

# 엑셀 열 이름 -> 이카운트 SaveBasicCust 필드 (API 매뉴얼 [거래처등록] 기본 탭 기준)
# 열 이름에 아래 단어가 들어 있으면 그 열을 씀 (띄어쓰기·괄호·줄바꿈 무시)
FIELD_MAP = {
    "BUSINESS_NO": ["사업자등록번호", "사업자번호"],
    "CUST_NAME": ["상호", "법인명", "거래처명"],
    "BOSS_NAME": ["대표자"],
    "UPTAE": ["업태"],
    "JONGMOK": ["종목"],
    "TEL": ["전화번호"],
    "EMAIL": ["이메일"],
    "ADDR": ["사업장주소", "주소"],
}
REQUIRED = ["BUSINESS_NO", "CUST_NAME"]


# ---------- 구글 드라이브 ----------
def drive_service():
    """~/.ecount/gdrive-user.json(사용자 구글 계정 로그인)이 있으면 그것을, 없으면 서비스 계정을 사용."""
    from googleapiclient.discovery import build
    scopes = ["https://www.googleapis.com/auth/drive"]
    user_tok = CONF_DIR / "gdrive-user.json"
    if user_tok.exists():
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials
        creds = Credentials.from_authorized_user_file(str(user_tok), scopes)
        if not creds.valid:
            creds.refresh(Request())
            user_tok.write_text(creds.to_json())
    else:
        from google.oauth2 import service_account
        creds = service_account.Credentials.from_service_account_file(
            str(CONF_DIR / "gdrive-sa.json"), scopes=scopes)
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def drive_download(svc, file_id) -> bytes:
    from googleapiclient.http import MediaIoBaseDownload
    buf = io.BytesIO()
    dl = MediaIoBaseDownload(buf, svc.files().get_media(fileId=file_id, supportsAllDrives=True))
    done = False
    while not done:
        _, done = dl.next_chunk()
    return buf.getvalue()


def drive_upload(svc, file_id, data: bytes):
    from googleapiclient.http import MediaIoBaseUpload
    media = MediaIoBaseUpload(io.BytesIO(data),
                              mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    svc.files().update(fileId=file_id, media_body=media, supportsAllDrives=True).execute()


# ---------- 엑셀 ----------
def read_rows(wb):
    ws = wb.worksheets[0]
    header = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    if STATUS_HEADER not in header:
        sys.exit(f"'{STATUS_HEADER}' 열을 찾지 못했습니다. 첫 줄: {header}")
    status_col = header.index(STATUS_HEADER) + 1
    COLS.update(map_columns(header))
    letters = {h: ws.cell(1, i + 1).column_letter for i, h in enumerate(header)}
    COLS["_info"] = "columns: " + ", ".join(f"{k}<-{letters[v]}" for k, v in COLS.items())
    nf = [k for k in FIELD_MAP if k not in COLS]
    if nf:
        COLS["_info"] += " | NOT found: " + ", ".join(nf)
    rows = []
    for r in range(2, ws.max_row + 1):
        vals = {h: ws.cell(r, i + 1).value for i, h in enumerate(header) if h}
        if not any(v not in (None, "") for k, v in vals.items() if k != STATUS_HEADER):
            continue  # 빈 줄
        if str(vals.get(STATUS_HEADER) or "").strip():
            continue  # 이미 등록 표시됨
        rows.append((r, vals))
    return ws, status_col, rows


def norm(h):
    return re.sub(r"[\s()（）]", "", str(h or ""))


def map_columns(header):
    cols = {}
    for key, words in FIELD_MAP.items():
        for w in words:
            hit = next((h for h in header if h and w in norm(h) and "담당자" not in norm(h)), None)
            if hit:
                cols[key] = hit
                break
    return cols


COLS = {}


def to_cust(vals):
    cust = {}
    for key in FIELD_MAP:
        v = vals.get(COLS.get(key))
        v = "" if v is None else str(v).strip()
        if key == "BUSINESS_NO":
            d = re.sub(r"\D", "", v)
            v = f"{d[:3]}-{d[3:5]}-{d[5:]}" if len(d) == 10 else d  # 713-88-01549 형식
        cust[key] = v
    missing = [k for k in REQUIRED if not cust[k]]
    return cust, missing


# ---------- 이카운트 ----------
class Ecount:
    def __init__(self, conf):
        self.c = conf
        self.prefix = "sboapi" if conf.get("MODE", "test") != "prod" else "oapi"
        self.s = requests.Session()

    def _post(self, url, body):
        r = self.s.post(url, json=body, timeout=30)
        r.raise_for_status()
        j = r.json()
        if str(j.get("Status")) != "200":
            raise RuntimeError(f"{url.split('/OAPI/')[-1]}: {j.get('Error') or j}")
        return j

    def login(self):
        z = self._post(f"https://{self.prefix}.ecount.com/OAPI/V2/Zone", {"COM_CODE": self.c["COM_CODE"]})
        self.zone = z["Data"]["ZONE"]
        j = self._post(f"https://{self.prefix}{self.zone}.ecount.com/OAPI/V2/OAPILogin", {
            "COM_CODE": self.c["COM_CODE"], "USER_ID": self.c["USER_ID"],
            "API_CERT_KEY": self.c["API_CERT_KEY"], "LAN_TYPE": "ko-KR", "ZONE": self.zone})
        self.session_id = j["Data"]["Datas"]["SESSION_ID"]

    def save_cust(self, cust):
        url = (f"https://{self.prefix}{self.zone}.ecount.com/OAPI/V2/AccountBasic/SaveBasicCust"
               f"?SESSION_ID={self.session_id}")
        j = self._post(url, {"CustList": [{"BulkDatas": cust}]})
        d = j.get("Data") or {}
        if d.get("FailCnt"):
            det = (d.get("ResultDetails") or [{}])[0]
            raise RuntimeError(det.get("TotalError") or json.dumps(det, ensure_ascii=False))
        return d


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--commit", action="store_true", help="실제로 이카운트에 전송")
    ap.add_argument("--quiet", action="store_true", help="새 줄이 없으면 아무것도 출력하지 않음 (자동 실행용)")
    ap.add_argument("--xlsx", type=Path, help="드라이브 대신 로컬 엑셀 (미리보기용)")
    args = ap.parse_args()

    conf = json.loads((CONF_DIR / "ecount.json").read_text())
    mode = conf.get("MODE", "test")

    svc = None
    if args.xlsx:
        data = args.xlsx.read_bytes()
    else:
        svc = drive_service()
        data = drive_download(svc, conf["DRIVE_FILE_ID"])
    wb = load_workbook(io.BytesIO(data))
    ws, status_col, rows = read_rows(wb)
    if not rows and args.quiet:
        return
    print(COLS.pop("_info"))
    print(f"rows to register: {len(rows)} (MODE={mode}, {'COMMIT' if args.commit else 'PREVIEW only'})")

    api = None
    if args.commit and rows:
        api = Ecount(conf)
        api.login()

    today = datetime.now(KST).strftime("%Y-%m-%d")
    results, changed = [], False
    for r, vals in rows:
        cust, missing = to_cust(vals)
        name = cust["CUST_NAME"] or f"(행 {r})"
        if missing:
            res, reason = "실패", f"필수값 없음: {', '.join(missing)}"
        elif not args.commit:
            res, reason = "미리보기", json.dumps(cust, ensure_ascii=False)
        else:
            try:
                api.save_cust(cust)
                res, reason = "성공", ""
                if mode == "prod":
                    ws.cell(r, status_col).value = f"등록 {today}"
                    changed = True
            except Exception as e:
                res, reason = "실패", str(e)[:300]
        tag = {"성공": "OK", "실패": "FAIL", "미리보기": "PREVIEW"}[res]
        print(f"- row {r} [{tag}] biz={cust['BUSINESS_NO']} {name} {reason}")
        results.append({"행": r, "상호": name, "사업자번호": cust["BUSINESS_NO"], "결과": res, "사유": reason})

    Path("logs").mkdir(exist_ok=True)
    out = Path("logs") / f"ecount_{datetime.now(KST).strftime('%Y%m%d_%H%M%S')}.csv"
    with out.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["행", "상호", "사업자번호", "결과", "사유"])
        w.writeheader(); w.writerows(results)
    print(f"result csv: {out}")

    if changed and svc:
        buf = io.BytesIO(); wb.save(buf)
        drive_upload(svc, conf["DRIVE_FILE_ID"], buf.getvalue())
        print("drive file updated (column R marked)")


if __name__ == "__main__":
    main()
