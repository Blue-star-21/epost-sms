"""구글 시트 '택배퀵 계산서 체크리스트'에서 체크한 견적을 이카운트 매출전표로 저장 (휴대폰·PC 공용).

invoice_cron.sh 가 1분마다 실행한다. 엑셀 버튼(ecount_invoice.py)과 같은 장부를 써서 같은 건을 두 번 저장하지 않는다.
1) '설정' 탭의 견적 폴더에서 파일 이름에 택배/퀵/완료가 든 견적서를 읽어 '계산서' 탭에 넣고 업체를 찾는다
2) '발행 요청'에 체크된 줄은 한 번 예고하고, 다음 확인(약 1분 뒤) 때도 그대로면 저장한다
3) 저장한 줄은 '완료' 탭으로, 견적서와 같은 견적의 PDF 는 00.완료 폴더로 옮긴다
국세청 전송은 하지 않는다.

시트는 '업체 사업자등록증' 폴더 안에서 이름으로 찾는다. 시트가 없으면 아무것도 하지 않는다.
필요한 것: 구글 클라우드에서 Google Sheets API 사용, 견적 폴더를 서버 계정에 '편집자'로 공유
"""
import io
import json
import re
import time
from datetime import datetime, timedelta

from openpyxl import load_workbook

import ecount_invoice as inv
from ecount_register import CONF_DIR, drive_download, drive_service

KST = inv.KST
SHEET_NAME = "택배퀵 계산서 체크리스트"
LIST, DONE, CUST, CONF = "계산서", "완료", "거래처목록", "설정"
FIRST = 2  # '계산서' 탭의 첫 자료 줄 (0부터). 위 두 줄은 상태와 제목
CHK, ST, PICK, NAME, TOTAL, DATE, SHIP, NO, SUP, VAT, WHO, NOTE, FILE, FID, MEMO = range(15)
# '완료' 탭: 저장한 날, 전표, 업체, 합계, 견적일자, 배송, 견적번호, 공급가액, 부가세, 견적서 업체명, 담당자, 비고, 파일명, 파일 상태, ID
D_PICK, D_NAME, D_FILE, D_FSTATE, D_FID = 2, 9, 12, 13, 14
FIND_ALL = "직접 찾기 (전체 목록)"
MOVED = "00.완료로 옮김"
WAIT = "약 1분 뒤 저장합니다. 취소하려면 체크를 푸세요"
STATE = CONF_DIR / "sheet_state.json"
XL_EXT = (".xlsx", ".xlsm")
FOLDER = "application/vnd.google-apps.folder"
EPOCH = datetime(1899, 12, 30)


# ---------- 이름 다루기 ----------
def squash(v):
    return re.sub(r"\s", "", str(v if v is not None else "")).replace("\u00a0", "")


def cust_key(s):
    s = squash(s).lower()
    for w in ("(주)", "주식회사", "㈜", "-"):
        s = s.replace(w, "")
    return s.replace("앤", "엔")


def quote_no(fname):
    m = re.match(r"Q\d+-[A-Z]*\d+(?:-\d+)?", squash(fname).upper())
    return m.group(0) if m else ""


def file_key(fname):
    """배송 표시와 확장자가 달라도 같은 견적이면 같은 값"""
    s = squash(re.sub(r"\.\w{3,4}$", "", fname)).upper()
    if ")" in s:
        return s[:s.index(")") + 1]
    return re.sub(r"(직접)?(택배|퀵|완료).*$", "", s)


def biz_of(label):
    d = re.sub(r"\D", "", str(label).rsplit("|", 1)[1]) if "|" in str(label) else ""
    return d if len(d) == 10 else ""


def words(s):
    return [w.strip() for w in str(s).split(",") if w.strip()]


def has(s, ws):
    return any(w in s for w in ws)


# ---------- 견적서 읽기 ----------
def to_date(v):
    if isinstance(v, datetime):
        return v
    p = [x for x in re.split(r"[.\-/년월일]", squash(v)) if x]
    try:
        return datetime(int(p[0]), int(p[1]), int(p[2]))
    except (ValueError, IndexError):
        return None


def number(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def read_sheet(ws):
    q = dict(name="", who="", date=None, supply=None, vat=None, total=None, no="")
    grid = [list(r) for r in ws.iter_rows(min_row=1, max_row=150, max_col=26, values_only=True)]
    name = ""
    for row in grid:
        for c, cell in enumerate(row[:18]):
            t = squash(cell)
            if t not in ("업체명", "견적번호", "견적일자", "합계", "공급가액", "VAT", "부가세", "총합계"):
                continue
            v = next((x for x in row[c + 1:c + 9] if squash(x) not in ("", ":")), None)
            if t == "업체명":
                name = name or str(v or "").strip()
            elif t == "견적번호":
                q["no"] = q["no"] or squash(v)
            elif t == "견적일자":
                q["date"] = q["date"] or to_date(v)
            elif t in ("합계", "공급가액"):
                q["supply"] = number(v)
            elif t in ("VAT", "부가세"):
                q["vat"] = number(v)
            else:
                q["total"] = number(v)
    a, _, b = name.partition("/")
    q["name"], q["who"] = a.replace("귀중", "").strip(), b.replace("귀중", "").strip()
    q["ok"] = None not in (q["date"], q["supply"], q["vat"], q["total"])
    return q


def read_quote(data, no):
    """시트가 여러 장이면 저장할 때 보던 시트, 견적번호가 파일 이름과 같은 시트, 읽을 수 있는 시트 순서로 고른다"""
    wb = load_workbook(io.BytesIO(data), data_only=True)
    active = read_sheet(wb.active)
    if active["ok"] and active["no"].upper() == no:
        return active
    good = [q for q in map(read_sheet, wb.worksheets) if q["ok"]]
    same = [q for q in good if q["no"].upper() == no]
    return (same or ([active] if active["ok"] else good) or [active])[0]


# ---------- 구글 ----------
def serial(d):
    return (d - EPOCH).days


def cell(v):
    if v is None or v == "":
        return {}
    if isinstance(v, bool):
        return {"userEnteredValue": {"boolValue": v}}
    if isinstance(v, (int, float)):
        return {"userEnteredValue": {"numberValue": v}}
    return {"userEnteredValue": {"stringValue": str(v)}}


class Book:
    def __init__(self, sheets, sid):
        self.api, self.id = sheets.spreadsheets(), sid
        meta = self.api.get(spreadsheetId=sid, fields="sheets.properties").execute()
        self.tabs = {s["properties"]["title"]: s["properties"] for s in meta["sheets"]}
        self.reqs = []

    def read(self, tab, width=15):
        got = self.api.values().get(spreadsheetId=self.id, range=f"'{tab}'!A1:{chr(64 + width)}",
                                    valueRenderOption="UNFORMATTED_VALUE").execute().get("values", [])
        return [r + [""] * (width - len(r)) for r in got]

    def put(self, tab, row, col, *vals):
        self.reqs.append({"updateCells": {
            "start": {"sheetId": self.tabs[tab]["sheetId"], "rowIndex": row, "columnIndex": col},
            "rows": [{"values": [cell(v) for v in vals]}], "fields": "userEnteredValue"}})

    def rng(self, tab, row, c1, c2, rows=1):
        return {"sheetId": self.tabs[tab]["sheetId"], "startRowIndex": row, "endRowIndex": row + rows,
                "startColumnIndex": c1, "endColumnIndex": c2}

    def room(self, tab, row):
        g = self.tabs[tab]["gridProperties"]
        if row + 5 > g["rowCount"]:
            self.reqs.append({"appendDimension": {"sheetId": self.tabs[tab]["sheetId"], "dimension": "ROWS", "length": 200}})
            g["rowCount"] += 200

    def fmt(self, tab, row, cols, kind, pattern):
        for c in cols:
            self.reqs.append({"repeatCell": {
                "range": self.rng(tab, row, c, c + 1), "fields": "userEnteredFormat.numberFormat",
                "cell": {"userEnteredFormat": {"numberFormat": {"type": kind, "pattern": pattern}}}}})

    def rule(self, row, col, cond, strict=True):
        self.reqs.append({"setDataValidation": {"range": self.rng(LIST, row, col, col + 1), "rule": {
            "condition": cond, "strict": strict, "showCustomUi": True}}})

    def delete(self, tab, row):
        self.reqs.append({"deleteDimension": {"range": {
            "sheetId": self.tabs[tab]["sheetId"], "dimension": "ROWS", "startIndex": row, "endIndex": row + 1}}})
        self.tabs[tab]["gridProperties"]["rowCount"] -= 1

    def flush(self):
        if self.reqs:
            self.api.batchUpdate(spreadsheetId=self.id, body={"requests": self.reqs}).execute()
            self.reqs = []


def children(svc, fid, extra=""):
    out, token = [], None
    while True:
        r = svc.files().list(q=f"'{fid}' in parents and trashed = false{extra}", pageSize=1000, pageToken=token,
                             fields="nextPageToken,files(id,name,mimeType,modifiedTime)",
                             supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
        out += r.get("files", [])
        token = r.get("nextPageToken")
        if not token:
            return out


def scan(svc, conf):
    """견적 폴더의 모든 파일과, 그중 목록에 넣을 견적서"""
    every, picked = [], {}
    names, dirs = words(conf.get("파일 이름 단어", "")), words(conf.get("폴더 이름 단어", ""))
    also, skip = words(conf.get("함께 볼 폴더", "")), words(conf.get("제외 폴더", ""))
    for root in re.findall(r"[-\w]{25,}", conf.get("견적 폴더", "")):
        kids = children(svc, root)
        subs = [k for k in kids if k["mimeType"] == FOLDER]
        done = next((s["id"] for s in subs if s["name"].strip() == "00.완료"), None)
        groups = [(root, kids, False)]
        for s in subs:
            nm = s["name"].strip()
            if nm not in skip and (nm in also or has(nm, dirs)):
                groups.append((s["id"], children(svc, s["id"]), has(nm, dirs)))
        for folder, files, take_all in groups:
            for f in files:
                if f["mimeType"] == FOLDER:
                    continue
                f.update(folder=folder, done=done, root=root, key=file_key(f["name"]))
                every.append(f)
                if f["name"].lower().endswith(XL_EXT) and quote_no(f["name"]) and (take_all or has(f["name"], names)):
                    picked[f["id"]] = f
    return every, picked


# ---------- 거래처 ----------
class Customers:
    def __init__(self, rows):
        self.items = [(str(r[0]), str(r[1])) for r in rows[1:] if r[0]]
        self.labels = {a for a, _ in self.items}

    def find(self, name):
        """(자동으로 정할 업체, 후보들). 이름이 같은 거래처가 하나뿐일 때만 자동으로 정한다"""
        k = cust_key(name)
        if not k:
            return "", []
        same = [a for a, b in self.items if b == k]
        near = [a for a, b in self.items if k in b and b != k]
        return (same[0] if len(same) == 1 and biz_of(same[0]) else ""), (same + near)[:20]


def sync_customers(svc, book, conf, state):
    """'사업자등록증 정리.xlsx'에서 이카운트에 새로 등록된 거래처를 '거래처목록' 탭에 더한다"""
    fid = conf.get("DRIVE_FILE_ID")
    if not fid:
        return False
    mt = svc.files().get(fileId=fid, fields="modifiedTime", supportsAllDrives=True).execute()["modifiedTime"]
    if state.get("cust_mtime") == mt:
        return False
    ws = load_workbook(io.BytesIO(drive_download(svc, fid)), data_only=True).worksheets[0]
    head = [squash(c.value) for c in ws[1]]

    def col(word):
        return next((i for i, h in enumerate(head) if word in h and "담당자" not in h), None)
    cn, cb, cr = col("상호"), col("사업자등록번호"), col("이카운트등록")
    rows = book.read(CUST, 3)
    have, n = {biz_of(r[0]) for r in rows}, 0
    for r in ws.iter_rows(min_row=2, values_only=True) if None not in (cn, cb, cr) else []:
        b = re.sub(r"\D", "", str(r[cb] or ""))
        if r[cr] and r[cn] and len(b) == 10 and b not in have:
            book.room(CUST, len(rows) + n)
            book.put(CUST, len(rows) + n, 0, f"{str(r[cn]).strip()} | {b[:3]}-{b[3:5]}-{b[5:]}", cust_key(r[cn]), "YES")
            have.add(b)
            n += 1
    book.flush()
    state["cust_mtime"] = mt
    if n:
        print(f"customers added: {n}")
    return n > 0


# ---------- 목록 줄 ----------
def memo_of(row):
    try:
        m = json.loads(row[MEMO])
        return m if isinstance(m, dict) else {}
    except (ValueError, TypeError):
        return {}


def request_of(row):
    def money(v):
        return str(int(v)) if isinstance(v, (int, float)) and v == int(v) else ""
    d = row[DATE]
    return {"quote": str(row[NO]).strip(), "biz": biz_of(row[PICK]), "name": str(row[PICK]).rsplit("|", 1)[0].strip(),
            "date": (EPOCH + timedelta(days=int(d))).strftime("%Y%m%d") if isinstance(d, (int, float)) and d > 0 else "",
            "supply": money(row[SUP]), "vat": money(row[VAT])}


def trouble(row, cust, ledger, now):
    """저장할 수 없는 이유. 없으면 빈 글자"""
    req = request_of(row)
    if not row[PICK] or row[PICK] == FIND_ALL:
        return "업체를 골라 주세요"
    if row[PICK] not in cust.labels:
        return "업체는 목록에서 골라 주세요"
    if not req["biz"]:
        return "사업자번호가 없는 임시등록 업체입니다"
    bad = inv.problem(req)
    if bad:
        return bad
    day = datetime.strptime(req["date"], "%Y%m%d").replace(tzinfo=KST)
    if not now - timedelta(days=366) < day < now + timedelta(days=31):
        return f"견적일자 확인 ({day:%Y-%m-%d})"
    q = req["quote"].replace(" ", "").upper()
    for k, e in ledger.items():
        no, biz = k.rsplit(":", 1)
        if no == q and biz != req["biz"] and str(e.get("supply", "")) == req["supply"]:
            return f"같은 견적번호·금액이 다른 업체로 이미 저장됨 (전표 {e.get('slip') or '확인 필요'})"
    return ""


def fingerprint(row):
    return "|".join(request_of(row).values())


def note_for(q, no):
    if not q["ok"]:
        return "금액이나 날짜를 읽지 못함. 직접 입력해 주세요"
    return f"파일 안 견적번호 {q['no']}" if q["no"] and q["no"].upper() != no else ""


def ship_of(name):
    return "퀵" if "퀵" in name else "택배" if "택배" in name else "완료"


def quote_cells(q):
    return {TOTAL: q["total"], DATE: serial(q["date"]) if q["date"] else "", SUP: q["supply"], VAT: q["vat"]}


def refresh(svc, book, conf, state, cust, now):
    """폴더와 견적서를 목록에 맞추고, 줄마다 상태를 적는다. 이번에 저장할 줄의 파일 ID 를 돌려준다"""
    every, picked = scan(svc, conf)
    before = {r[FID]: memo_of(r) for r in book.read(LIST)[FIRST:] if r[FID]}
    done = book.read(DONE)[1:]
    done_ids, done_keys = {r[D_FID] for r in done}, {file_key(str(r[D_FILE])) for r in done}

    # 같은 견적이 엑셀 여러 개로 있으면 이미 목록에 있는 것, xlsx 순서로 하나만 쓴다
    chosen = {}
    for f in sorted(picked.values(), key=lambda f: (f["id"] not in before, not f["name"].lower().endswith(".xlsx"), f["name"])):
        if f["id"] not in done_ids and f["key"] not in done_keys:
            chosen.setdefault(f["key"], f)
    files = {f["id"]: f for f in chosen.values()}

    # 시간이 걸리는 견적서 읽기를 먼저 끝내고, 시트는 적기 직전에 다시 읽는다
    quotes = {}
    for f in files.values():
        if before.get(f["id"], {}).get("m") != f["modifiedTime"]:
            try:
                quotes[f["id"]] = read_quote(drive_download(svc, f["id"]), quote_no(f["name"]))
            except Exception as e:  # 읽을 수 없는 파일 하나 때문에 나머지가 멈추지 않게
                print(f"cannot read {f['id']}: {type(e).__name__}")
                quotes[f["id"]] = dict(name="", who="", date=None, supply=None, vat=None, total=None, no="", ok=False)

    rows = book.read(LIST)
    ledger = inv.load_json(inv.LEDGER)
    past = {}  # 앞서 같은 업체명에 고른 업체. 서로 다르게 고른 적이 있으면 쓰지 않는다
    for nm, pick in [(r[NAME], r[PICK]) for r in rows[FIRST:]] + [(r[D_NAME], r[D_PICK]) for r in done]:
        if pick in cust.labels and biz_of(pick):
            past.setdefault(cust_key(nm), set()).add(pick)

    send, gone, seen = [], [], set()
    for i, old in enumerate(rows):
        if i < FIRST or not old[FID]:
            continue
        row, memo = list(old), memo_of(old)
        if memo.get("saved"):
            continue  # 저장은 끝났고 완료 탭으로 옮기는 중이던 줄
        fid = row[FID]
        if fid in seen or fid in done_ids:
            gone.append(i)
            continue
        f = files.get(fid)
        if not f:
            f = chosen.get(file_key(str(row[FILE])))
            if f and any(r[FID] == f["id"] for r in rows[FIRST:]):
                f = None
        if not f:
            if row[CHK] is True:
                row[ST] = "확인: 견적 폴더에 파일이 없습니다"
                memo.pop("p", None)
                write_row(book, i, old, row, memo)
            elif files or every:  # 폴더를 읽지 못한 때에는 지우지 않는다
                gone.append(i)
            seen.add(fid)
            continue
        q = quotes.get(f["id"])
        if f["id"] != fid and not q:
            continue  # 다음 확인 때 처리
        seen.update((fid, f["id"]))
        row[FID], row[FILE], row[SHIP] = f["id"], f["name"], ship_of(f["name"])
        if q and memo.get("m") != f["modifiedTime"]:
            if q["ok"]:
                for c, v in quote_cells(q).items():
                    row[c] = v
            row[NOTE] = note_for(q, quote_no(f["name"]))
            memo["m"] = f["modifiedTime"]
        judge(book, i, row, memo, cust, past, ledger, now, send)
        write_row(book, i, old, row, memo)

    n = len(rows)
    for fid, f in files.items():
        if fid in seen or fid not in quotes:
            continue
        q, row = quotes[fid], [""] * 15
        row[CHK], row[NAME], row[WHO], row[NO] = False, q["name"], q["who"], quote_no(f["name"])
        row[FID], row[FILE], row[SHIP], row[NOTE] = fid, f["name"], ship_of(f["name"]), note_for(q, quote_no(f["name"]))
        if q["ok"]:
            for c, v in quote_cells(q).items():
                row[c] = v
        n = max(n, FIRST)
        book.room(LIST, n)
        book.rule(n, CHK, {"type": "BOOLEAN"})
        book.fmt(LIST, n, (TOTAL, SUP, VAT), "NUMBER", "#,##0")
        book.fmt(LIST, n, (DATE,), "DATE", "m/d")
        memo = {"m": f["modifiedTime"]}
        judge(book, n, row, memo, cust, past, ledger, now, send)
        write_row(book, n, [None] * 15, row, memo)
        print(f"added {row[NO]}")
        n += 1
    for i in reversed(gone):
        book.delete(LIST, i)
    if book.reqs or now.minute % 5 == 0:
        book.put(LIST, 0, 0, f"마지막 확인 {now:%m/%d %H:%M}")
    book.flush()
    return send, every


def judge(book, i, row, memo, cust, past, ledger, now, send):
    """업체 자동 선택, 고를 목록, 상태를 정한다"""
    key = cust_key(row[NAME])
    auto, cands = cust.find(row[NAME])
    if row[PICK] == FIND_ALL:
        row[PICK], memo["all"] = "", key
    if not row[PICK] and memo.get("a") != key:
        old = past.get(key, set())
        row[PICK] = next(iter(old)) if len(old) == 1 else auto
        memo["a"] = key  # 한 번만 채운다. 사용자가 지운 업체를 다시 넣지 않는다
    want = "all" if memo.get("all") == key or not cands else "c:" + key
    if memo.get("v") != want:
        if want == "all":
            book.rule(i, PICK, {"type": "ONE_OF_RANGE", "values": [{"userEnteredValue": f"='{CUST}'!$A$2:$A"}]})
        else:
            opts = list(dict.fromkeys(cands + ([row[PICK]] if row[PICK] else []) + [FIND_ALL]))
            book.rule(i, PICK, {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": x} for x in opts]}, strict=False)
        memo["v"] = want
    bad = trouble(row, cust, ledger, now)
    fp = fingerprint(row)
    if memo.get("fp") != fp:
        memo.pop("fail", None)  # 업체나 금액을 고쳤으면 앞선 실패 안내는 지운다
        memo.pop("fp", None)
    if row[CHK] is not True:
        memo.pop("p", None)
        row[ST] = memo.get("fail") or (bad if bad else "체크하면 저장")
    elif bad:
        memo.pop("p", None)
        row[ST] = "확인: " + bad
    elif memo.get("p") == fp:
        send.append(row[FID])
    else:
        memo["p"] = fp
        memo.pop("fail", None)
        row[ST] = WAIT


def write_row(book, i, old, row, memo):
    row[MEMO] = json.dumps(memo, ensure_ascii=False, sort_keys=True)
    for c in range(15):
        v = "" if row[c] is None else row[c]
        if v != old[c] or type(v) is bool and type(old[c]) is not bool:
            book.put(LIST, i, c, v)


# ---------- 저장 ----------
def locate(book, fid):
    for i, r in enumerate(book.read(LIST)):
        if i >= FIRST and r[FID] == fid:
            return i, r
    return None, None


def save_checked(book, conf, state, cust, send, now):
    if not send:
        return
    if time.time() < state.get("login_after", 0):
        return
    mode, box = conf.get("INVOICE_MODE", "preview"), {}

    def make_api():
        if "api" not in box:
            box["api"] = inv.InvoiceApi(conf, mode)
        return box["api"]

    for fid in send[:inv.MAX_ROWS]:
        i, row = locate(book, fid)  # 그 사이 체크를 풀거나 고쳤으면 보내지 않는다
        if row is None:
            continue
        memo = memo_of(row)
        if row[CHK] is not True or memo.get("p") != fingerprint(row) or trouble(row, cust, inv.load_json(inv.LEDGER), now):
            continue
        req = request_of(row)
        res = inv.process({"rows": [req], "created": datetime.now(KST)}, mode, make_api)[0]
        print(f"sheet {req['quote']} ({mode}): {res['status']} {res.get('note', '')}"[:300])
        i, row = locate(book, fid)
        if row is None:
            continue  # 장부에 남아 있으므로 다시 저장되지 않는다
        old, memo = list(row), memo_of(row)
        if res["status"] in ("SAVED", "DUP"):
            memo["saved"] = res.get("slip") or "번호 확인"
            row[ST] = ("저장됨" if res["status"] == "SAVED" else "이미 저장된 건") + f" / 전표 {memo['saved']}"
            # 저장한 내용이 그대로 완료 탭에 남도록 보낸 값으로 적는다
            row[PICK] = next((a for a in cust.labels if a == row[PICK] and biz_of(a) == req["biz"]),
                             f"{req['name']} | {req['biz'][:3]}-{req['biz'][3:5]}-{req['biz'][5:]}")
        elif res.get("retry"):
            row[ST] = "이카운트 연결을 기다리는 중입니다. 자동으로 다시 시도합니다"
            state["login_after"] = time.time() + 10 * 60
        else:
            row[CHK] = False
            memo.pop("p", None)
            memo["fp"] = fingerprint(row)
            memo["fail"] = {"CHECK": "확인 필요: ", "PREVIEW": "미리보기 확인 (저장 안 함)"}.get(res["status"], "실패: ") + (res.get("note") or "")
            row[ST] = memo["fail"]
        write_row(book, i, old, row, memo)
        book.flush()
        if res.get("retry"):
            return


def finish_saved(book, now):
    """저장된 줄을 '완료' 탭으로 옮긴다"""
    rows, done = book.read(LIST), book.read(DONE)
    ids, n = {r[D_FID] for r in done}, len(done)
    saved = [(i, r, memo_of(r)["saved"]) for i, r in enumerate(rows) if i >= FIRST and r[FID] and memo_of(r).get("saved")]
    for i, r, slip in saved:
        if r[FID] not in ids:
            book.room(DONE, n)
            book.fmt(DONE, n, (3, 7, 8), "NUMBER", "#,##0")
            book.fmt(DONE, n, (0, 4), "DATE", "yyyy-mm-dd")
            book.put(DONE, n, 0, serial(now.replace(tzinfo=None)), slip, r[PICK], r[TOTAL], r[DATE], r[SHIP], r[NO], r[SUP], r[VAT],
                     r[NAME], r[WHO], r[NOTE], r[FILE], "옮기는 중", r[FID])
            n += 1
    for i, _, _ in reversed(saved):
        book.delete(LIST, i)
    book.flush()
    return bool(saved)


def move_files(svc, book, every):
    """완료 탭에 있는 건의 견적서와 같은 견적의 PDF 를 00.완료 폴더로 옮긴다. 같은 이름이 있으면 덮어쓰지 않는다"""
    here = {f["id"]: f for f in every}
    taken = {}
    for i, r in enumerate(book.read(DONE)):
        if i == 0 or not r[D_FID] or r[D_FSTATE] == MOVED:
            continue
        f = here.get(r[D_FID])
        if not f:
            note = r[D_FSTATE] if r[D_FSTATE] != "옮기는 중" else "견적 폴더에 파일이 없음"
        elif not f["done"]:
            note = "00.완료 폴더가 없음"
        else:
            if f["done"] not in taken:
                taken[f["done"]] = {x["name"] for x in children(svc, f["done"])}
            names, note = taken[f["done"]], MOVED
            # 견적서 자체는 맨 나중에 옮긴다. 중간에 끊기면 다음 확인 때 이어서 한다
            group = [x for x in every if x["root"] == f["root"] and x["key"] == f["key"] and x["id"] != f["id"]
                     and x["name"].lower().endswith(XL_EXT + (".pdf",))] + [f]
            for x in group:
                if x["name"] in names:
                    note = "00.완료에 같은 이름의 파일이 이미 있음"
                    continue
                svc.files().update(fileId=x["id"], addParents=x["done"], removeParents=x["folder"],
                                   body={}, supportsAllDrives=True).execute()
                names.add(x["name"])
        if note != r[D_FSTATE]:
            book.put(DONE, i, D_FSTATE, note)
    book.flush()


# ---------- 실행 ----------
def find_sheet(svc, conf):
    parent = conf.get("CERT_FOLDER_ID", inv.CERT_FOLDER_ID)
    hit = children(svc, parent, f" and name = '{SHEET_NAME}' and mimeType = 'application/vnd.google-apps.spreadsheet'")
    return hit[0]["id"] if hit else None


def sheets_service(svc):
    from googleapiclient.discovery import build
    return build("sheets", "v4", http=svc._http, cache_discovery=False)


def run(conf, svc, sheets, state, now=None):
    now = now or datetime.now(KST)
    sid = find_sheet(svc, conf)
    if not sid:
        return
    book = Book(sheets, sid)
    settings = {str(r[0]).strip(): str(r[1]) for r in book.read(CONF, 3)}
    sync_customers(svc, book, conf, state)
    cust = Customers(book.read(CUST, 3))
    finish_saved(book, now)  # 지난번에 중간에 끊긴 줄
    send, every = refresh(svc, book, settings, state, cust, now)
    save_checked(book, conf, state, cust, send, now)
    if send:
        finish_saved(book, now)
    move_files(svc, book, every)


def main():
    conf = json.loads((CONF_DIR / "ecount.json").read_text())
    if conf.get("INVOICE_MODE", "preview") not in ("preview", "test", "prod"):
        raise SystemExit("INVOICE_MODE 값이 잘못됨")
    state = inv.load_json(STATE)
    err = ""
    try:
        svc = drive_service()
        run(conf, svc, sheets_service(svc), state)
    except Exception as e:  # 1분마다 돌기 때문에 같은 오류는 처음 한 번만 기록한다
        err = f"{type(e).__name__}: {str(e)[:400]}"
        if err != state.get("err"):
            print("sheet error " + err)
    state["err"] = err
    inv.save_json(STATE, state)


if __name__ == "__main__":
    main()
