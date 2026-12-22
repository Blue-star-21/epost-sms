"""엑셀 체크리스트의 [계산서 만들기] 버튼이 구글 드라이브에 놓은 요청 파일을 읽어 이카운트 매출전표로 저장.

흐름: 엑셀 → '업체 사업자등록증/계산서 요청/요청_*.txt' (드라이브 동기화) → 이 스크립트 → 같은 파일에 결과를 덮어씀 → 엑셀이 읽음

설정 (~/.ecount/ecount.json)
  INVOICE_MODE     "preview"(기본: 저장하지 않고 확인만) | "prod"(실제 저장)
                   | "test"(새 API 검증용 테스트 인증키로 전송. 이것도 실제 장부에 저장되므로 prod 와 똑같이 장부에 남긴다)
  API_CERT_KEY     실제 저장(prod)에 쓰는 인증키
  TEST_API_CERT_KEY  test 일 때 쓰는 인증키 (없으면 API_CERT_KEY)
  INVOICE_CR_CODE  매출계정 (기본 4049 제품매출)
  INVOICE_REMARKS  적요 (기본 '유럽형 배선기구'). 이카운트가 적요를 세금계산서 품목으로 찍는다. 견적번호는 서버 장부에만 남는다

국세청 전송은 하지 않는다. 저장한 건은 ~/.ecount/invoice_ledger.json 에 남겨 같은 건을 다시 저장하지 않는다.
저장 요청 뒤 응답을 못 받은 건은 '확인 필요'로 두고 자동으로 다시 보내지 않는다.

사용
  python ecount_invoice.py                                       # 대기 중인 요청 처리
  python ecount_invoice.py --mark-saved 견적번호:사업자번호:전표번호 ...  # 이미 저장된 건을 장부에 등록
  python ecount_invoice.py --clear 견적번호:사업자번호               # 이카운트에 없는 것을 확인한 건을 다시 보낼 수 있게
"""
import argparse
import json
import re
import time
from datetime import datetime, timedelta, timezone

import requests

from ecount_register import CONF_DIR, Ecount, drive_download, drive_service

KST = timezone(timedelta(hours=9))
CERT_FOLDER_ID = "1CGTN3SZrQ5uANUnIoi2KcjndjqpNq-El"
REQUEST_FOLDER = "계산서 요청"
LEDGER = CONF_DIR / "invoice_ledger.json"
SEEN = CONF_DIR / "invoice_seen.json"
SESSION = CONF_DIR / "invoice_session.json"
SESSION_AGE = 9 * 60  # 이카운트 로그인은 10분에 1회만 되므로 그 사이에는 앞서 받은 세션을 다시 쓴다
MAX_AGE = timedelta(minutes=30)
API_GAP = 11  # 이카운트 제한: 10초에 1회
MAX_ROWS = 30


class Rejected(Exception):
    """이카운트가 저장하지 않았다고 분명히 답한 경우"""

    def __init__(self, msg, cust=False, retry=False):
        super().__init__(msg)
        self.cust = cust
        self.retry = retry  # 내용 문제가 아니라 연결 문제라 나중에 그대로 다시 보내도 되는 경우


class Uncertain(Exception):
    """저장됐는지 알 수 없는 경우"""


# ---------- 파일 형식 ----------
def parse_request(text):
    lines = text.lstrip("\ufeff").replace("\r", "").split("\n")
    head = lines[0].split("\t")
    if len(head) < 5 or head[0] != "ECOUNT-INVOICE" or head[2] != "REQUEST":
        return None
    created = datetime.strptime(head[4].strip(), "%Y-%m-%d %H:%M:%S").replace(tzinfo=KST)
    rows = []
    for ln in lines[1:]:
        f = [x.strip() for x in ln.split("\t")]
        if f[0] == "ROW":
            rows.append(dict(zip(("quote", "date", "biz", "name", "supply", "vat"), f[1:] + [""] * 6)))
    return {"id": head[3], "created": created, "rows": rows}


def format_result(req_id, results):
    def clean(s):
        return re.sub(r"\s+", " ", str(s or "")).strip()
    out = ["\t".join(["ECOUNT-INVOICE", "1", "DONE", req_id, datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")])]
    for r in results:
        out.append("\t".join(["RES", r["quote"], r["biz"], r["status"], clean(r.get("slip")), clean(r.get("note"))[:200]]))
    return "\ufeff" + "\r\n".join(out) + "\r\n"


def problem(row):
    if not row["quote"]:
        return "견적번호 없음"
    if not re.fullmatch(r"\d{10}", row["biz"]):
        return "사업자번호 확인"
    try:
        datetime.strptime(row["date"], "%Y%m%d")
        supply, vat = int(row["supply"]), int(row["vat"])
    except ValueError:
        return "날짜 또는 금액 확인"
    if supply <= 0 or abs(vat - supply * 0.1) > 1:
        return "금액 확인"
    return ""


# ---------- 이카운트 ----------
def loads(v):
    return json.loads(v) if isinstance(v, str) and v.strip() else (v or [])


def read_response(j):
    """성공이면 전표번호, 거절이면 Rejected, 판단할 수 없으면 Uncertain"""
    if str(j.get("Status")) != "200":
        raise Rejected(json.dumps(j.get("Error") or j.get("Errors") or j, ensure_ascii=False))
    d = j.get("Data") or {}
    if isinstance(d, list):
        d = d[0] if d else {}
    if int(d.get("SuccessCnt") or 0) >= 1:
        slips = loads(d.get("SlipNos"))
        return str(slips[0]) if slips else ""
    if int(d.get("FailCnt") or 0) >= 1:
        det = (loads(d.get("ResultDetails")) or [{}])[0]
        errs = det.get("Errors") or []
        msg = det.get("TotalError") or "; ".join(str(e.get("Message")) for e in errs) or "이카운트가 거절함"
        cust = any(e.get("ColCd") == "CUST" for e in errs) or "거래처코드" in msg
        raise Rejected(msg, cust)
    raise Uncertain("이카운트 응답을 해석하지 못함")


def slip_label(s):
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})-(\d+)", s)
    return f"{m[1]}/{m[2]}/{m[3]}-{m[4]}" if m else s


class InvoiceApi:
    def __init__(self, conf, mode):
        c = dict(conf, MODE=mode)
        if mode == "test":
            c["API_CERT_KEY"] = conf.get("TEST_API_CERT_KEY") or conf["API_CERT_KEY"]
        self.cr_code = str(conf.get("INVOICE_CR_CODE", "4049"))
        self.remarks = conf.get("INVOICE_REMARKS", "유럽형 배선기구")
        self.e = Ecount(c)
        old = load_json(SESSION)
        self.reused = old.get("mode") == mode and 0 <= time.time() - old.get("at", 0) < SESSION_AGE
        if self.reused:
            self.e.zone, self.e.session_id = old["zone"], old["id"]
        else:
            self.e.login()
            save_json(SESSION, {"mode": mode, "at": time.time(), "zone": self.e.zone, "id": self.e.session_id})
        # 다른 실행이 방금 보냈을 수 있으므로 다시 쓰는 세션은 첫 요청도 간격을 둔다
        self.last = time.monotonic() if self.reused else 0.0

    def _send(self, row, cust):
        time.sleep(max(0, self.last + API_GAP - time.monotonic()))
        url = (f"https://{self.e.prefix}{self.e.zone}.ecount.com/OAPI/V2/InvoiceAuto/SaveInvoiceAuto"
               f"?SESSION_ID={self.e.session_id}")
        body = {"InvoiceAutoList": [{"BulkDatas": {
            "TRX_DATE": row["date"], "TAX_GUBUN": "11", "CUST": cust,
            "SUPPLY_AMT": row["supply"], "VAT_AMT": row["vat"],
            "CR_CODE": self.cr_code, "REMARKS": self.remarks}}]}
        try:
            r = self.e.s.post(url, json=body, timeout=60)
            r.raise_for_status()
            j = r.json()
        except (requests.RequestException, ValueError) as e:
            # 주소에 세션 ID 가 들어 있으므로 오류 원문은 남기지 않는다
            code = getattr(getattr(e, "response", None), "status_code", None)
            raise Uncertain(f"이카운트 응답을 받지 못함 ({code or type(e).__name__})") from None
        finally:
            self.last = time.monotonic()
        if self.reused and str(j.get("Status")) != "200":
            SESSION.unlink(missing_ok=True)
            raise Rejected("이카운트 연결이 끊겨 저장하지 않음. 10분쯤 뒤에 다시 시도", retry=True)
        return read_response(j)

    def save(self, row):
        b = row["biz"]
        # ERP 거래처코드는 보통 하이픈 형식(000-00-00000). 없는 코드라고 하면 숫자만으로 한 번 더 찾는다
        try:
            return self._send(row, f"{b[:3]}-{b[3:5]}-{b[5:]}")
        except Rejected as e:
            if not e.cust:
                raise
        return self._send(row, b)


# ---------- 처리 ----------
def load_json(p):
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}


def save_json(p, d):
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.chmod(0o600)
    tmp.replace(p)


def key_of(quote, biz):
    return f"{quote.replace(' ', '').upper()}:{re.sub(r'[^0-9]', '', biz)}"


def process(req, mode, make_api, now=None):
    """요청 한 건을 처리해 줄별 결과를 돌려준다. 장부는 저장 요청 직전과 직후에 바로 기록한다."""
    now = now or datetime.now(KST)
    base = [{"quote": r["quote"], "biz": r["biz"]} for r in req["rows"]]
    if now - req["created"] > MAX_AGE:
        return [dict(b, status="FAIL", note="요청이 30분 넘게 지나 처리하지 않음. 버튼을 다시 눌러 주세요") for b in base]
    ledger, api, results, stop = load_json(LEDGER), None, [], ""
    for i, (row, b) in enumerate(zip(req["rows"], base)):
        key = key_of(row["quote"], row["biz"])
        old = ledger.get(key)
        bad = problem(row) or ("한 번에 30건까지만 처리" if i >= MAX_ROWS else "")
        if old and old["state"] == "saved":
            res = dict(b, status="DUP", slip=old.get("slip"))
        elif old:
            res = dict(b, status="CHECK", note="앞서 보낸 결과를 확인하지 못한 건. 이카운트에서 먼저 확인")
        elif bad:
            res = dict(b, status="FAIL", note=bad)
        elif mode == "preview":
            res = dict(b, status="PREVIEW")
        elif stop:
            res = dict(b, status="FAIL", note=stop)
        else:
            res = send_one(row, b, key, mode, ledger, api, make_api)
            api = res.pop("_api", api)
            stop = res.pop("_stop", "")
        results.append(res)
    return results


def send_one(row, b, key, mode, ledger, api, make_api):
    if api is None:
        try:
            api = make_api()
        except Exception as e:  # 로그인 단계라 저장된 것은 없음
            note = f"이카운트 로그인 실패 ({type(e).__name__})"
            print(note, "" if isinstance(e, requests.RequestException) else str(e)[:300])
            return dict(b, status="FAIL", note=note, retry=True, _stop=note)
    ledger[key] = {"state": "sending", "at": datetime.now(KST).isoformat(timespec="seconds"), "mode": mode, **row}
    save_json(LEDGER, ledger)
    try:
        slip = slip_label(api.save(row))
        res = dict(b, status="SAVED", slip=slip)
        ledger[key].update(state="saved", slip=slip)
    except Rejected as e:
        res = dict(b, status="FAIL", note=str(e), retry=e.retry)
        if e.retry:
            res["_stop"] = str(e)
        ledger.pop(key, None)
    except Uncertain as e:
        res = dict(b, status="CHECK", note=str(e))
    save_json(LEDGER, ledger)
    return dict(res, _api=api)


def list_requests(svc, conf):
    parent = conf.get("CERT_FOLDER_ID", CERT_FOLDER_ID)
    opt = dict(supportsAllDrives=True, includeItemsFromAllDrives=True)
    fid = conf.get("INVOICE_FOLDER_ID")
    if not fid:
        q = (f"'{parent}' in parents and name = '{REQUEST_FOLDER}' and "
             "mimeType = 'application/vnd.google-apps.folder' and trashed = false")
        hit = svc.files().list(q=q, fields="files(id)", **opt).execute().get("files", [])
        if not hit:
            return []
        fid = hit[0]["id"]
    since = (datetime.now(timezone.utc) - timedelta(days=2)).strftime("%Y-%m-%dT%H:%M:%S")
    q = f"'{fid}' in parents and name contains '요청_' and modifiedTime > '{since}' and trashed = false"
    return svc.files().list(q=q, orderBy="createdTime", pageSize=100, fields="files(id,name)", **opt).execute().get("files", [])


def upload_text(svc, fid, text):
    import io

    from googleapiclient.http import MediaIoBaseUpload
    media = MediaIoBaseUpload(io.BytesIO(text.encode("utf-8")), mimetype="text/plain")
    svc.files().update(fileId=fid, media_body=media, supportsAllDrives=True).execute()


def run(conf):
    mode = conf.get("INVOICE_MODE", "preview")
    if mode not in ("preview", "test", "prod"):
        raise SystemExit(f"INVOICE_MODE 값이 잘못됨: {mode}")
    svc = drive_service()
    seen = load_json(SEEN)  # 파일 ID -> 결과 (업로드만 실패했으면 다시 저장하지 않고 결과만 다시 올림)
    for f in list_requests(svc, conf):
        st = seen.get(f["id"])
        if st and st.get("uploaded"):
            continue
        if not st:
            req = parse_request(drive_download(svc, f["id"]).decode("utf-8", "replace"))
            if not req:
                continue
            results = process(req, mode, lambda: InvoiceApi(conf, mode))
            st = seen[f["id"]] = {"text": format_result(req["id"], results), "at": datetime.now(KST).isoformat()}
            save_json(SEEN, seen)
            print(f"request {req['id']} ({mode}): " + ", ".join(f"{r['quote']}={r['status']}" for r in results))
        upload_text(svc, f["id"], st["text"])
        st["uploaded"] = True
        st.pop("text")
        save_json(SEEN, seen)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--mark-saved", nargs="+", metavar="견적번호:사업자번호:전표번호")
    ap.add_argument("--clear", metavar="견적번호:사업자번호")
    args = ap.parse_args()
    if args.mark_saved or args.clear:
        ledger = load_json(LEDGER)
        for item in args.mark_saved or []:
            quote, biz, slip = item.split(":", 2)
            ledger[key_of(quote, biz)] = {"state": "saved", "slip": slip, "quote": quote, "biz": biz}
        if args.clear:
            quote, biz = args.clear.split(":", 1)
            print("cleared" if ledger.pop(key_of(quote, biz), None) else "not found")
        save_json(LEDGER, ledger)
        print(f"ledger: {len(ledger)} invoices")
        return
    run(json.loads((CONF_DIR / "ecount.json").read_text()))


if __name__ == "__main__":
    main()
