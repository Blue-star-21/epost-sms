"""구글 드라이브 '업체 사업자등록증' 폴더의 새 사업자등록증(jpg/png/pdf)을 Gemini 로 읽어
'사업자등록증 정리.xlsx'(거래처 시트)에 한 줄 추가.

규칙
- 이메일이 있으면(등록증 또는 파일 이름에 '-'/'_' 로 붙인 이메일): 줄 추가 → 파일을 '완료' 폴더로 이동
  (요청 txt 가 있으면 휴지통으로)
- 이메일이 없으면: 파일 이름 앞에 '[이메일 확인 요청] ' 을 붙여 둠.
  이름 끝에 '_이메일' (또는 '-이메일') 을 붙이면 다음 확인 때 처리하고 표시는 떼고 '완료'로 이동
- 사업자번호가 이미 시트에 있으면 줄은 추가하지 않고 '완료'로만 옮김

설정: ~/.ecount/ecount.json 에 GEMINI_API_KEY (필수), GEMINI_MODEL (선택),
      CERT_FOLDER_ID, DONE_FOLDER_ID (기본값은 아래)
사용: python cert_ingest.py           # 미리보기 (읽기만, 드라이브/엑셀 변경 없음)
      python cert_ingest.py --commit  # 실제 반영
"""
import argparse
import base64
import io
import json
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests
from openpyxl import load_workbook

from ecount_register import CONF_DIR, drive_download, drive_service, drive_upload

KST = timezone(timedelta(hours=9))
CERT_FOLDER_ID = "1CGTN3SZrQ5uANUnIoi2KcjndjqpNq-El"
DONE_FOLDER_ID = "1ieId0d_dsFtlrMwt-ES_5uyunE8KRGph"
STATE = CONF_DIR / "cert_state.json"
MIME_OK = {"image/jpeg", "image/png", "application/pdf"}
EMAIL_RE = re.compile(r"[A-Za-z0-9.%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}")


def find_email(text, is_filename=False):
    if is_filename:
        text = re.sub(r"\.(jpe?g|png|pdf)$", "", text, flags=re.I)
    m = EMAIL_RE.search(text or "")
    return m.group(0).strip(".-+") if m else ""
MARK = "[이메일 확인 요청] "
GEMINI = "https://generativelanguage.googleapis.com/v1beta"

# 엑셀 열 제목 -> 추출 필드
COLUMNS = {
    "상호": "상호", "사업자등록번호": "사업자등록번호", "대표자": "대표자", "구분": "구분",
    "법인등록번호": "법인등록번호", "개업일": "개업일", "사업장주소": "사업장주소", "본점주소": "본점주소",
    "업태": "업태", "종목": "종목", "이메일": "이메일", "전화번호": "전화번호",
    "발급일": "발급일", "관할세무서": "관할세무서",
}
FIELDS = list(COLUMNS.values())
PROMPT = (
    "이 이미지는 한국 사업자등록증입니다. 아래 항목을 문서에 적힌 그대로 읽어 JSON 하나로만 답하세요. "
    "없는 항목은 빈 문자열. 사업자등록번호는 000-00-00000 형식, 날짜는 YYYY-MM-DD. "
    "구분은 '법인' 또는 '개인'. 이메일은 '전자세금계산서 전용 전자우편주소' 등 문서에 있는 것만. "
    "업태·종목이 여러 개면 쉼표로 이어 쓰기. 항목: " + ", ".join(FIELDS)
)


def norm(h):
    return re.sub(r"[\s()（）]", "", str(h or ""))


# ---------- Gemini ----------
MODEL_CACHE = CONF_DIR / "gemini_model.txt"
SKIP = ("tts", "live", "image", "embedding", "audio", "native", "veo", "imagen", "aqa", "robotics", "computer")


def candidate_models(key, conf):
    """무료 한도가 있는 모델을 찾기 위해 후보를 여러 개 돌려줌 (성공한 모델은 기억)."""
    if conf.get("GEMINI_MODEL"):
        return [conf["GEMINI_MODEL"]]
    r = requests.get(f"{GEMINI}/models?pageSize=200", headers={"x-goog-api-key": key}, timeout=30)
    r.raise_for_status()
    names = [m["name"].split("/", 1)[1] for m in r.json().get("models", [])
             if "generateContent" in m.get("supportedGenerationMethods", [])]
    names = [n for n in names if not any(x in n for x in SKIP)]

    def rank(n):  # 가벼운(무료 한도가 넉넉한) 모델 먼저, 정식 버전 먼저
        return ("lite" not in n, "flash" not in n, "preview" in n or "exp" in n, n)
    names.sort(key=rank)
    if MODEL_CACHE.exists() and MODEL_CACHE.read_text().strip() in names:
        names.insert(0, names.pop(names.index(MODEL_CACHE.read_text().strip())))
    return names[:15]


def gemini_read_any(key, models, data, mime):
    errs = []
    import time
    for m in models:
        try:
            try:
                out = gemini_read(key, m, data, mime)
            except RuntimeError as e:
                if not any(c in str(e) for c in ("503", "500", "UNAVAILABLE")):
                    raise
                time.sleep(10)  # 일시적 과부하: 같은 모델로 한 번 더
                out = gemini_read(key, m, data, mime)
            MODEL_CACHE.write_text(m)
            if models[0] != m:
                models.insert(0, models.pop(models.index(m)))
            return out, m
        except RuntimeError as e:
            errs.append(f"{m}: {str(e)[:60]}")
            if not any(c in str(e) for c in ("429", "404", "403", "400", "503", "500")):
                break
    raise RuntimeError(" | ".join(errs))


def gemini_read(key, model, data: bytes, mime: str) -> dict:
    body = {
        "contents": [{"parts": [
            {"inline_data": {"mime_type": mime, "data": base64.b64encode(data).decode()}},
            {"text": PROMPT}]}],
        "generationConfig": {"response_mime_type": "application/json", "temperature": 0},
    }
    r = requests.post(f"{GEMINI}/models/{model}:generateContent", json=body,
                      headers={"x-goog-api-key": key}, timeout=120)
    if r.status_code != 200:
        raise RuntimeError(f"Gemini {r.status_code}: {r.text[:300]}")
    text = r.json()["candidates"][0]["content"]["parts"][0]["text"]
    j = json.loads(re.sub(r"^```(json)?|```$", "", text.strip()).strip())
    if isinstance(j, list):
        j = j[0]
    return {f: str(j.get(f, "") or "").strip() for f in FIELDS}


# ---------- 드라이브 ----------
def list_new_files(svc):
    q = f"'{CERT_FOLDER_ID}' in parents and trashed = false"
    res = svc.files().list(q=q, fields="files(id,name,mimeType)", pageSize=200,
                           supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
    return res.get("files", [])


def move_to_done(svc, fid, new_name=None):
    body = {"name": new_name} if new_name else {}
    svc.files().update(fileId=fid, addParents=DONE_FOLDER_ID, removeParents=CERT_FOLDER_ID,
                       body=body, supportsAllDrives=True).execute()


def make_request_txt(svc, name, fid, fname):
    from googleapiclient.http import MediaIoBaseUpload
    try:
        media = MediaIoBaseUpload(io.BytesIO(
            f"{fname}\n이메일 주소를 확인해 주세요.\n파일 이름 끝에 _이메일 을 붙이면 자동 처리됩니다.\n".encode()),
            mimetype="text/plain")
        svc.files().create(body={"name": name, "parents": [CERT_FOLDER_ID]}, media_body=media,
                           supportsAllDrives=True).execute()
        return "txt"
    except Exception as e:  # 서비스 계정은 개인 드라이브에 새 파일을 못 만들 수 있음
        if not fname.startswith(MARK):
            svc.files().update(fileId=fid, body={"name": MARK + fname}, supportsAllDrives=True).execute()
        return f"rename ({str(e)[:80]})"


def trash_request_txt(svc, files, company):
    for f in files:
        if f["name"].endswith("이메일 주소 확인 요청.txt") and company and company in f["name"]:
            try:
                svc.files().update(fileId=f["id"], body={"trashed": True}).execute()
            except Exception:
                pass


# ---------- 엑셀 ----------
def append_row(wb, info, email, fname):
    ws = wb["거래처"] if "거래처" in wb.sheetnames else wb.worksheets[0]
    header = [norm(c.value) for c in ws[1]]
    biz_col = next((i for i, h in enumerate(header) if "사업자등록번호" in h), None)
    biz = info["사업자등록번호"]
    if biz_col is not None and biz:
        for r in range(2, ws.max_row + 1):
            if re.sub(r"\D", "", str(ws.cell(r, biz_col + 1).value or "")) == re.sub(r"\D", "", biz):
                return "duplicate"
    row = ws.max_row + 1
    while row > 2 and not any(ws.cell(row - 1, c + 1).value for c in range(len(header))):
        row -= 1
    vals = dict(info, 이메일=email)
    for i, h in enumerate(header):
        v = ""
        if "원본파일" in h:
            v = fname
        elif "이카운트" in h:
            v = None
        else:
            for k, f in COLUMNS.items():
                if k in h and not ("담당자" in h):
                    v = vals.get(f, "")
                    break
        if v is not None:
            ws.cell(row, i + 1).value = v
    return "added"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--commit", action="store_true")
    ap.add_argument("--quiet", action="store_true")
    args = ap.parse_args()
    conf = json.loads((CONF_DIR / "ecount.json").read_text())
    global CERT_FOLDER_ID, DONE_FOLDER_ID
    CERT_FOLDER_ID = conf.get("CERT_FOLDER_ID", CERT_FOLDER_ID)
    DONE_FOLDER_ID = conf.get("DONE_FOLDER_ID", DONE_FOLDER_ID)
    state = json.loads(STATE.read_text()) if STATE.exists() else {}

    svc = drive_service()
    files = list_new_files(svc)
    todo = []
    for f in files:
        if f["mimeType"] not in MIME_OK:
            continue
        st = state.get(f["id"])
        if st and st.get("name") == f["name"]:
            continue  # 이미 이메일 요청 상태이고 이름이 안 바뀜
        todo.append(f)
    if not todo and args.quiet:
        return
    print(f"new certificates: {len(todo)} ({'COMMIT' if args.commit else 'PREVIEW only'})")
    if not todo:
        return

    key = conf["GEMINI_API_KEY"]
    models = candidate_models(key, conf)
    print("gemini candidates: " + ", ".join(models))
    xlsx_id = conf["DRIVE_FILE_ID"]
    wb = load_workbook(io.BytesIO(drive_download(svc, xlsx_id)))
    changed = False

    for f in todo:
        fid, fname = f["id"], f["name"]
        try:
            info = (state.get(fid) or {}).get("ocr")
            if not info:
                info, used = gemini_read_any(key, models, drive_download(svc, fid), f["mimeType"])
                print(f"  read with {used}")
        except Exception as e:
            print(f"- [FAIL] read {fid}: {e}")
            continue
        email = find_email(fname, True) or find_email(info["이메일"])
        company = info["상호"]
        tag = f"biz={info['사업자등록번호']} email={email or '-'}"
        if not email:
            print(f"- [NEED EMAIL] {tag} file={fid}")
            if args.commit:
                new_name = fname if fname.startswith(MARK) else MARK + fname
                if new_name != fname:
                    svc.files().update(fileId=fid, body={"name": new_name}, supportsAllDrives=True).execute()
                state[fid] = {"name": new_name, "ocr": info}
                print("  renamed with [이메일 확인 요청]")
            continue
        res = append_row(wb, info, email, fname.replace(MARK, ""))
        print(f"- [{res.upper()}] {tag} file={fid}")
        if args.commit:
            changed |= res == "added"
            move_to_done(svc, fid, fname.replace(MARK, "") if fname.startswith(MARK) else None)
            state.pop(fid, None)

    if args.commit:
        if changed:
            buf = io.BytesIO(); wb.save(buf)
            drive_upload(svc, xlsx_id, buf.getvalue())
            print("excel updated")
        STATE.write_text(json.dumps(state, ensure_ascii=False))


if __name__ == "__main__":
    main()
