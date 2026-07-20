import email
import imaplib
import json
import os
import re
import threading
import tkinter as tk
from datetime import datetime, timedelta
from email.header import decode_header, make_header
from email.utils import parseaddr
from pathlib import Path
from tkinter import messagebox, scrolledtext, ttk

APP_NAME = "RAVEBOT"
VERSION = "0.2"
IMAP_HOST = "imap.naver.com"
IMAP_PORT = 993
ALLOWED_SENDERS = {"busycall@sk.com", "kbhwee@sk.com"}
REQUIRED_SUBJECT_WORDS = ("오픈", "일정")
EXCLUDED_SUBJECT_WORDS = ("예정", "자료")
ALLOWED_EXTENSIONS = {".xlsx", ".xls"}
SEARCH_DAYS = 7


def app_dir() -> Path:
    return Path(__file__).resolve().parent


def config_path() -> Path:
    return app_dir() / "config.local.json"


def processed_path() -> Path:
    return app_dir() / "processed.json"


def default_base_dir() -> Path:
    desktop = Path.home() / "Desktop"
    return desktop / "개점일정"


def default_download_dir() -> Path:
    return default_base_dir() / "다운로드"


def log_dir() -> Path:
    return default_base_dir() / "로그"


def ensure_folders() -> None:
    for folder in (default_download_dir(), log_dir(), default_base_dir() / "처리완료", default_base_dir() / "오류"):
        folder.mkdir(parents=True, exist_ok=True)


def load_json(path: Path, default):
    if not path.exists():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def load_config() -> dict:
    return load_json(config_path(), {})


def save_config(email_address: str, app_password: str) -> None:
    ensure_folders()
    data = {
        "email": email_address.strip(),
        "app_password": app_password.strip(),
        "imap_host": IMAP_HOST,
        "imap_port": IMAP_PORT,
        "download_dir": str(default_download_dir()),
        "search_days": SEARCH_DAYS,
    }
    config_path().write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def load_processed() -> dict:
    data = load_json(processed_path(), {"items": {}})
    if not isinstance(data, dict) or not isinstance(data.get("items"), dict):
        return {"items": {}}
    return data


def save_processed(data: dict) -> None:
    processed_path().write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def decode_mime(value: str | None) -> str:
    if not value:
        return ""
    try:
        return str(make_header(decode_header(value)))
    except Exception:
        return value


def clean_filename(name: str) -> str:
    name = decode_mime(name).strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
    name = name.rstrip(" .")
    return name or "첨부파일"


def unique_path(folder: Path, filename: str) -> Path:
    candidate = folder / filename
    if not candidate.exists():
        return candidate
    stem = candidate.stem
    suffix = candidate.suffix
    index = 2
    while True:
        candidate = folder / f"{stem} ({index}){suffix}"
        if not candidate.exists():
            return candidate
        index += 1


def append_file_log(message: str) -> None:
    ensure_folders()
    path = log_dir() / f"{datetime.now():%Y%m%d}.log"
    with path.open("a", encoding="utf-8") as fp:
        fp.write(f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {message}\n")


def test_imap_connection(email_address: str, app_password: str) -> tuple[bool, str]:
    email_address = email_address.strip()
    app_password = app_password.strip()
    if not email_address or "@" not in email_address:
        return False, "올바른 네이버 메일 주소를 입력하세요."
    if not app_password:
        return False, "애플리케이션 비밀번호를 입력하세요."

    client = None
    try:
        client = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=20)
        status, _ = client.login(email_address, app_password)
        if status != "OK":
            return False, "로그인에 실패했습니다."
        status, _ = client.select("INBOX", readonly=True)
        if status != "OK":
            return False, "받은메일함에 접근하지 못했습니다."
        return True, "네이버 메일 연결에 성공했습니다."
    except imaplib.IMAP4.error as exc:
        return False, f"로그인 실패: {exc}"
    except Exception as exc:
        return False, f"연결 오류: {exc}"
    finally:
        if client is not None:
            try:
                client.logout()
            except Exception:
                pass


def download_matching_attachments(email_address: str, app_password: str, log_callback) -> dict:
    ensure_folders()
    stats = {
        "searched": 0,
        "matched": 0,
        "downloaded": 0,
        "duplicates": 0,
        "failed": 0,
        "files": [],
    }
    client = None
    processed = load_processed()

    try:
        log_callback("네이버 메일에 연결 중...")
        client = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=30)
        client.login(email_address.strip(), app_password.strip())
        status, select_data = client.select("INBOX", readonly=True)
        if status != "OK":
            raise RuntimeError("받은메일함을 열 수 없습니다.")

        uid_validity = "unknown"
        status_uv, uv_data = client.response("UIDVALIDITY")
        if status_uv == "UIDVALIDITY" and uv_data and uv_data[0]:
            raw_uv = uv_data[0]
            uid_validity = raw_uv.decode(errors="ignore") if isinstance(raw_uv, bytes) else str(raw_uv)

        since_date = (datetime.now() - timedelta(days=SEARCH_DAYS - 1)).strftime("%d-%b-%Y")
        log_callback(f"최근 {SEARCH_DAYS}일 메일 검색 중... ({since_date} 이후)")
        status, data = client.uid("search", None, "SINCE", since_date)
        if status != "OK":
            raise RuntimeError("메일 검색에 실패했습니다.")

        uids = data[0].split() if data and data[0] else []
        stats["searched"] = len(uids)
        log_callback(f"검색된 메일: {len(uids)}건")

        for uid_bytes in uids:
            uid = uid_bytes.decode(errors="ignore")
            message_key = f"{uid_validity}:{uid}"
            if message_key in processed["items"]:
                stats["duplicates"] += 1
                continue

            try:
                status, msg_data = client.uid("fetch", uid, "(RFC822)")
                if status != "OK" or not msg_data:
                    raise RuntimeError("메일 내용을 불러오지 못했습니다.")

                raw_message = None
                for item in msg_data:
                    if isinstance(item, tuple) and len(item) > 1:
                        raw_message = item[1]
                        break
                if raw_message is None:
                    raise RuntimeError("메일 원문이 없습니다.")

                msg = email.message_from_bytes(raw_message)
                sender = parseaddr(decode_mime(msg.get("From")))[1].lower().strip()
                subject = decode_mime(msg.get("Subject")).strip()

                if sender not in ALLOWED_SENDERS:
                    continue
                if not all(word in subject for word in REQUIRED_SUBJECT_WORDS):
                    continue
                if any(word in subject for word in EXCLUDED_SUBJECT_WORDS):
                    continue

                excel_parts = []
                for part in msg.walk():
                    if part.get_content_maintype() == "multipart":
                        continue
                    filename = part.get_filename()
                    if not filename:
                        continue
                    decoded_name = clean_filename(filename)
                    if Path(decoded_name).suffix.lower() in ALLOWED_EXTENSIONS:
                        excel_parts.append((part, decoded_name))

                if not excel_parts:
                    continue

                stats["matched"] += 1
                saved_files = []
                today_prefix = datetime.now().strftime("%Y%m%d")
                for part, original_name in excel_parts:
                    payload = part.get_payload(decode=True)
                    if payload is None:
                        raise RuntimeError(f"첨부파일을 읽지 못했습니다: {original_name}")
                    target_name = f"{today_prefix}_{original_name}"
                    target = unique_path(default_download_dir(), target_name)
                    target.write_bytes(payload)
                    saved_files.append(target.name)
                    stats["downloaded"] += 1
                    stats["files"].append(target.name)
                    log_callback(f"다운로드 완료: {target.name}")
                    append_file_log(f"DOWNLOAD uid={uid} sender={sender} subject={subject} file={target.name}")

                processed["items"][message_key] = {
                    "uid": uid,
                    "sender": sender,
                    "subject": subject,
                    "downloaded_at": datetime.now().isoformat(timespec="seconds"),
                    "files": saved_files,
                }
                save_processed(processed)

            except Exception as exc:
                stats["failed"] += 1
                log_callback(f"처리 실패 UID {uid}: {exc}")
                append_file_log(f"ERROR uid={uid} error={exc}")

        log_callback("메일 확인이 끝났습니다.")
        return stats

    finally:
        if client is not None:
            try:
                client.logout()
            except Exception:
                pass


class RavebotApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"RAVEBOT v{VERSION}")
        self.geometry("700x650")
        self.minsize(700, 650)
        self.configure(bg="#f4f6f8")

        self.email_var = tk.StringVar()
        self.password_var = tk.StringVar()
        self.show_password_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="설정을 확인한 뒤 '메일 확인'을 누르세요.")
        self.summary_var = tk.StringVar(value="최근 7일 · 중복 다운로드 방지 · 파일명 날짜 추가")

        self._build_ui()
        self._load_saved_config()

    def _build_ui(self) -> None:
        tk.Label(self, text="RAVEBOT", font=("맑은 고딕", 24, "bold"), bg="#f4f6f8", fg="#1f2937").pack(pady=(18, 0))
        tk.Label(self, text="개점업무 메일 자동 다운로드", font=("맑은 고딕", 11), bg="#f4f6f8", fg="#6b7280").pack(pady=(0, 14))

        card = tk.Frame(self, bg="white", bd=1, relief="solid")
        card.pack(fill="x", padx=28)
        form = tk.Frame(card, bg="white")
        form.pack(fill="x", padx=22, pady=18)

        tk.Label(form, text="네이버 메일 주소", font=("맑은 고딕", 10, "bold"), bg="white").grid(row=0, column=0, sticky="w")
        self.email_entry = ttk.Entry(form, textvariable=self.email_var, font=("맑은 고딕", 10))
        self.email_entry.grid(row=1, column=0, sticky="ew", padx=(0, 10), pady=(5, 12), ipady=4)

        tk.Label(form, text="애플리케이션 비밀번호", font=("맑은 고딕", 10, "bold"), bg="white").grid(row=0, column=1, sticky="w")
        self.password_entry = ttk.Entry(form, textvariable=self.password_var, show="●", font=("맑은 고딕", 10))
        self.password_entry.grid(row=1, column=1, sticky="ew", pady=(5, 12), ipady=4)

        ttk.Checkbutton(form, text="비밀번호 표시", variable=self.show_password_var, command=self._toggle_password).grid(row=2, column=1, sticky="w")
        form.columnconfigure(0, weight=1)
        form.columnconfigure(1, weight=1)

        buttons = tk.Frame(form, bg="white")
        buttons.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(14, 0))
        self.test_button = ttk.Button(buttons, text="연결 테스트", command=self._start_connection_test)
        self.test_button.pack(side="left", expand=True, fill="x", padx=(0, 5), ipady=6)
        self.save_button = ttk.Button(buttons, text="설정 저장", command=self._save_only)
        self.save_button.pack(side="left", expand=True, fill="x", padx=5, ipady=6)
        self.check_button = ttk.Button(buttons, text="메일 확인", command=self._start_mail_check)
        self.check_button.pack(side="left", expand=True, fill="x", padx=5, ipady=6)
        self.open_button = ttk.Button(buttons, text="다운로드 폴더", command=self._open_download_folder)
        self.open_button.pack(side="left", expand=True, fill="x", padx=(5, 0), ipady=6)

        status_frame = tk.Frame(self, bg="#f4f6f8")
        status_frame.pack(fill="x", padx=30, pady=(12, 8))
        self.status_label = tk.Label(status_frame, textvariable=self.status_var, font=("맑은 고딕", 10, "bold"), bg="#f4f6f8", fg="#374151", anchor="w")
        self.status_label.pack(fill="x")
        tk.Label(status_frame, textvariable=self.summary_var, font=("맑은 고딕", 9), bg="#f4f6f8", fg="#6b7280", anchor="w").pack(fill="x", pady=(3, 0))

        log_card = tk.Frame(self, bg="white", bd=1, relief="solid")
        log_card.pack(fill="both", expand=True, padx=28, pady=(0, 14))
        tk.Label(log_card, text="실행 로그", font=("맑은 고딕", 10, "bold"), bg="white", anchor="w").pack(fill="x", padx=14, pady=(12, 6))
        self.log_text = scrolledtext.ScrolledText(log_card, height=17, font=("맑은 고딕", 9), wrap="word", state="disabled")
        self.log_text.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        self._log(f"저장 위치: {default_download_dir()}")
        self._log("검색 조건: 최근 7일 / 지정 발신자 / 제목 '오픈'+'일정' / '예정','자료' 제외")

    def _load_saved_config(self) -> None:
        cfg = load_config()
        self.email_var.set(cfg.get("email", ""))
        self.password_var.set(cfg.get("app_password", ""))
        if self.email_var.get() and self.password_var.get():
            self.status_var.set("저장된 설정을 불러왔습니다. '메일 확인'을 누르세요.")

    def _toggle_password(self) -> None:
        self.password_entry.configure(show="" if self.show_password_var.get() else "●")

    def _set_busy(self, busy: bool) -> None:
        state = "disabled" if busy else "normal"
        for button in (self.test_button, self.save_button, self.check_button, self.open_button):
            button.configure(state=state)

    def _validate_inputs(self) -> tuple[str, str] | None:
        email_address = self.email_var.get().strip()
        password = self.password_var.get().strip()
        if not email_address or not password:
            messagebox.showwarning(APP_NAME, "메일 주소와 애플리케이션 비밀번호를 모두 입력하세요.")
            return None
        return email_address, password

    def _save_only(self) -> None:
        values = self._validate_inputs()
        if not values:
            return
        save_config(*values)
        self.status_var.set("설정을 저장했습니다.")
        self.status_label.configure(fg="#047857")
        self._log("설정 저장 완료")

    def _start_connection_test(self) -> None:
        values = self._validate_inputs()
        if not values:
            return
        self._set_busy(True)
        self.status_var.set("네이버 메일 연결 테스트 중...")
        threading.Thread(target=self._run_connection_test, args=values, daemon=True).start()

    def _run_connection_test(self, email_address: str, password: str) -> None:
        result = test_imap_connection(email_address, password)
        self.after(0, self._finish_connection_test, result, email_address, password)

    def _finish_connection_test(self, result, email_address: str, password: str) -> None:
        self._set_busy(False)
        success, message = result
        self.status_var.set(message)
        self.status_label.configure(fg="#047857" if success else "#b91c1c")
        self._log(message)
        if success:
            save_config(email_address, password)
            messagebox.showinfo(APP_NAME, "연결 성공\n\n설정도 함께 저장했습니다.")
        else:
            messagebox.showerror(APP_NAME, message)

    def _start_mail_check(self) -> None:
        values = self._validate_inputs()
        if not values:
            return
        save_config(*values)
        self._set_busy(True)
        self.status_var.set("최근 7일 메일을 확인하고 있습니다...")
        self.status_label.configure(fg="#374151")
        self._log("-" * 52)
        self._log("메일 확인 시작")
        threading.Thread(target=self._run_mail_check, args=values, daemon=True).start()

    def _thread_log(self, message: str) -> None:
        self.after(0, self._log, message)

    def _run_mail_check(self, email_address: str, password: str) -> None:
        try:
            stats = download_matching_attachments(email_address, password, self._thread_log)
            self.after(0, self._finish_mail_check, stats, None)
        except Exception as exc:
            append_file_log(f"FATAL {exc}")
            self.after(0, self._finish_mail_check, None, str(exc))

    def _finish_mail_check(self, stats, error: str | None) -> None:
        self._set_busy(False)
        if error:
            self.status_var.set(f"메일 확인 실패: {error}")
            self.status_label.configure(fg="#b91c1c")
            self._log(f"메일 확인 실패: {error}")
            messagebox.showerror(APP_NAME, f"메일 확인 중 오류가 발생했습니다.\n\n{error}")
            return

        summary = (
            f"검색 {stats['searched']}건 · 조건 일치 {stats['matched']}건 · "
            f"다운로드 {stats['downloaded']}개 · 중복 건너뜀 {stats['duplicates']}건 · 실패 {stats['failed']}건"
        )
        self.status_var.set("메일 확인 완료")
        self.summary_var.set(summary)
        self.status_label.configure(fg="#047857")
        self._log(summary)
        if stats["files"]:
            messagebox.showinfo(APP_NAME, "다운로드 완료\n\n" + "\n".join(stats["files"]))
        else:
            messagebox.showinfo(APP_NAME, "메일 확인 완료\n\n새로 다운로드할 엑셀 첨부파일이 없습니다.")

    def _open_download_folder(self) -> None:
        ensure_folders()
        try:
            os.startfile(default_download_dir())
        except Exception as exc:
            messagebox.showerror(APP_NAME, f"폴더를 열지 못했습니다.\n{exc}")

    def _log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{timestamp}] {message}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")


if __name__ == "__main__":
    RavebotApp().mainloop()
