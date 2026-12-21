"""서버가 사용자 본인 구글 계정으로 드라이브를 쓰도록 한 번 로그인 (txt 파일 생성 등에 필요).

준비: ~/.ecount/oauth-client.json  (Google Cloud > 사용자 인증 정보 > OAuth 클라이언트 ID(데스크톱 앱) JSON)
실행: .venv/bin/python gdrive_login.py
  1) 출력된 주소를 PC 브라우저에서 열고 로그인·허용
  2) 마지막에 '사이트에 연결할 수 없음' 화면이 나오면, 주소창의 주소 전체를 복사해 여기에 붙여넣기
"""
from pathlib import Path

from google_auth_oauthlib.flow import InstalledAppFlow

CONF = Path.home() / ".ecount"
flow = InstalledAppFlow.from_client_secrets_file(
    str(CONF / "oauth-client.json"), scopes=["https://www.googleapis.com/auth/drive"],
    redirect_uri="http://localhost:8765/")
url, _ = flow.authorization_url(access_type="offline", prompt="consent")
print("\n1) Open this URL on your PC browser and allow:\n\n" + url + "\n")
resp = input("2) Paste the full address from the browser bar (starts with http://localhost:8765/): ").strip()
flow.fetch_token(authorization_response=resp.replace("http://", "https://", 1))
(CONF / "gdrive-user.json").write_text(flow.credentials.to_json())
(CONF / "gdrive-user.json").chmod(0o600)
print(">> GOOGLE LOGIN SAVED")
