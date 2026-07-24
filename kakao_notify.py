import json
import threading
import time
import urllib.parse
import urllib.request
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path

AUTH_URL = "https://kauth.kakao.com/oauth/authorize"
TOKEN_URL = "https://kauth.kakao.com/oauth/token"
SEND_URL = "https://kapi.kakao.com/v2/api/talk/memo/default/send"

class KakaoNotifier:
    def __init__(self, settings_path: Path):
        self.settings_path = Path(settings_path)

    def load_settings(self):
        if not self.settings_path.exists():
            return {}
        try:
            return json.loads(self.settings_path.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def _write(self, data):
        self.settings_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")

    def save_settings(self, rest_api_key, redirect_uri):
        data=self.load_settings(); data.update({"rest_api_key":rest_api_key,"redirect_uri":redirect_uri})
        self._write(data)

    def status_text(self):
        s=self.load_settings()
        if s.get("access_token"):
            return "카카오 로그인 완료 · 자동 알림 사용 가능"
        if s.get("rest_api_key"):
            return "API 키 저장됨 · 카카오 로그인이 필요합니다."
        return "카카오 설정 안 됨 · 업무는 정상 실행되며 알림만 건너뜁니다."

    def login(self, timeout=180):
        s=self.load_settings(); key=s.get("rest_api_key","").strip(); redirect=s.get("redirect_uri","").strip()
        if not key or not redirect:
            raise RuntimeError("REST API 키와 Redirect URI를 먼저 저장하세요.")
        parsed=urllib.parse.urlparse(redirect)
        if parsed.hostname not in ("localhost","127.0.0.1"):
            raise RuntimeError("현재 버전은 localhost Redirect URI만 지원합니다.")
        code_box={}; event=threading.Event()
        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                q=urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
                code_box["code"]=(q.get("code") or [""])[0]
                code_box["error"]=(q.get("error_description") or q.get("error") or [""])[0]
                body="<html><body style='font-family:sans-serif'><h2>RAVEBOT 카카오 인증 완료</h2><p>이 창을 닫고 프로그램으로 돌아가세요.</p></body></html>".encode("utf-8")
                self.send_response(200); self.send_header("Content-Type","text/html; charset=utf-8"); self.send_header("Content-Length",str(len(body))); self.end_headers(); self.wfile.write(body); event.set()
            def log_message(self, *args): pass
        server=HTTPServer((parsed.hostname, parsed.port or 80),Handler)
        threading.Thread(target=server.handle_request,daemon=True).start()
        params={"client_id":key,"redirect_uri":redirect,"response_type":"code","scope":"talk_message"}
        webbrowser.open(AUTH_URL+"?"+urllib.parse.urlencode(params))
        if not event.wait(timeout):
            server.server_close(); raise RuntimeError("카카오 로그인 시간이 초과되었습니다.")
        server.server_close()
        if code_box.get("error"): raise RuntimeError(code_box["error"])
        code=code_box.get("code")
        if not code: raise RuntimeError("인증 코드를 받지 못했습니다.")
        token=self._post_form(TOKEN_URL,{"grant_type":"authorization_code","client_id":key,"redirect_uri":redirect,"code":code})
        s.update(token); s["token_saved_at"]=int(time.time()); self._write(s)
        return {"ok":True,"message":"카카오 로그인 완료 · 자동 알림을 사용할 수 있습니다."}

    def _post_form(self,url,data,headers=None):
        req=urllib.request.Request(url,data=urllib.parse.urlencode(data).encode(),headers=headers or {})
        try:
            with urllib.request.urlopen(req,timeout=30) as r:
                return json.loads(r.read().decode())
        except Exception as exc:
            detail=getattr(exc,"read",lambda:b"")().decode(errors="replace")
            raise RuntimeError(detail or str(exc))

    def _refresh(self,s):
        refresh=s.get("refresh_token"); key=s.get("rest_api_key")
        if not refresh: raise RuntimeError("카카오 재로그인이 필요합니다.")
        token=self._post_form(TOKEN_URL,{"grant_type":"refresh_token","client_id":key,"refresh_token":refresh})
        s.update(token); s["token_saved_at"]=int(time.time()); self._write(s); return s

    def send_text(self,text):
        s=self.load_settings()
        if not s.get("access_token"):
            return {"ok":False,"skipped":True,"message":"설정 안 됨 (알림 건너뜀)"}
        template={"object_type":"text","text":text,"link":{"web_url":"https://hyuntaein.github.io","mobile_web_url":"https://hyuntaein.github.io"},"button_title":"확인"}
        for attempt in range(2):
            req=urllib.request.Request(SEND_URL,data=urllib.parse.urlencode({"template_object":json.dumps(template,ensure_ascii=False)}).encode(),headers={"Authorization":"Bearer "+s["access_token"],"Content-Type":"application/x-www-form-urlencoded;charset=utf-8"})
            try:
                with urllib.request.urlopen(req,timeout=30) as r:
                    result=json.loads(r.read().decode())
                return {"ok":result.get("result_code")==0,"message":"전송 완료" if result.get("result_code")==0 else str(result)}
            except Exception as exc:
                if attempt==0:
                    try: s=self._refresh(s); continue
                    except Exception: pass
                detail=getattr(exc,"read",lambda:b"")().decode(errors="replace")
                return {"ok":False,"message":"전송 실패: "+(detail or str(exc))}
        return {"ok":False,"message":"전송 실패"}
