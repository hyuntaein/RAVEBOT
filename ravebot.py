import base64
import email
import hashlib
import imaplib
import json
import os
import re
import shutil
import sqlite3
import threading
import time
import tkinter as tk
from datetime import datetime
from email.header import decode_header, make_header
from email.utils import parseaddr, parsedate_to_datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

from parser_engine import analyze_excel_files, init_parser_database
from google_sync import HEADERS, apply_sync, extract_sheet_id, load_settings, preview_sync, save_settings, test_connection
from kakao_notify import KakaoNotifier

APP_NAME = "RAVEBOT"
VERSION = "0.6.2"
IMAP_HOST = "imap.naver.com"
IMAP_PORT = 993
ALLOWED_SENDERS = {"busycall@sk.com", "kbhwee@sk.com"}
REQUIRED_SUBJECT_WORDS = ("오픈", "일정")
EXCLUDED_SUBJECT_WORDS = ("예정", "자료")
ALLOWED_EXTENSIONS = {".xlsx", ".xls"}
TARGET_FOLDERS = [
    "INBOX",
    "세븐일레븐 윤영철,김병휘,정준기,박은진,이지호,조명재,윤상훈,김종훈",
]


def app_dir() -> Path:
    return Path(__file__).resolve().parent


def config_path() -> Path:
    return app_dir() / "config.local.json"


def processed_path() -> Path:
    return app_dir() / "processed.json"


def sheet_settings_path() -> Path:
    return app_dir() / "settings.json"


def database_path() -> Path:
    return default_base_dir() / "ravebot.db"


def history_path() -> Path:
    return app_dir() / "work_history.json"


def kakao_settings_path() -> Path:
    return app_dir() / "kakao_settings.json"


def run_state_path() -> Path:
    return app_dir() / "run_state.json"


def settings_backup_dir() -> Path:
    return app_dir() / "settings_backup"


def write_run_state(stage: str, status: str = "running", error: str = "") -> None:
    data = {
        "stage": stage,
        "status": status,
        "error": error,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }
    run_state_path().write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def clear_run_state() -> None:
    try:
        run_state_path().unlink(missing_ok=True)
    except TypeError:
        if run_state_path().exists():
            run_state_path().unlink()


def default_base_dir() -> Path:
    return Path.home() / "Desktop" / "개점일정"


def default_download_dir() -> Path:
    return default_base_dir() / "다운로드"


def archive_dir() -> Path:
    return default_base_dir() / "월별보관"


def log_dir() -> Path:
    return default_base_dir() / "로그"


def ensure_folders() -> None:
    for folder in (
        default_download_dir(), archive_dir(), log_dir(),
        default_base_dir() / "처리완료", default_base_dir() / "오류", settings_backup_dir()
    ):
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


def save_config(accounts: list[dict]) -> None:
    ensure_folders()
    cleaned = []
    for item in accounts:
        email_address = str(item.get("email", "")).strip()
        app_password = str(item.get("app_password", "")).strip()
        if email_address and app_password:
            cleaned.append({"email": email_address, "app_password": app_password})
    data = {
        "accounts": cleaned,
        "imap_host": IMAP_HOST,
        "imap_port": IMAP_PORT,
        "download_dir": str(default_download_dir()),
    }
    # 이전 v0.3.0 설정과의 호환성을 위해 첫 계정도 함께 기록합니다.
    if cleaned:
        data["email"] = cleaned[0]["email"]
        data["app_password"] = cleaned[0]["app_password"]
    config_path().write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def config_accounts() -> list[dict]:
    cfg = load_config()
    accounts = cfg.get("accounts")
    if isinstance(accounts, list):
        result = []
        for item in accounts:
            if not isinstance(item, dict):
                continue
            email_address = str(item.get("email", "")).strip()
            app_password = str(item.get("app_password", "")).strip()
            if email_address or app_password:
                result.append({"email": email_address, "app_password": app_password})
        if result:
            return result
    # v0.3.0 설정 자동 이관
    email_address = str(cfg.get("email", "")).strip()
    app_password = str(cfg.get("app_password", "")).strip()
    return [{"email": email_address, "app_password": app_password}] if (email_address or app_password) else []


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
    return name.rstrip(" .") or "첨부파일"


def unique_path(folder: Path, filename: str) -> Path:
    candidate = folder / filename
    if not candidate.exists():
        return candidate
    stem, suffix = candidate.stem, candidate.suffix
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


def init_database() -> None:
    ensure_folders()
    with sqlite3.connect(database_path()) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS attachments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                message_key TEXT NOT NULL,
                folder_name TEXT NOT NULL,
                uid TEXT NOT NULL,
                uid_validity TEXT,
                sender TEXT,
                subject TEXT,
                mail_date TEXT,
                downloaded_at TEXT NOT NULL,
                original_filename TEXT,
                saved_filename TEXT NOT NULL,
                current_path TEXT NOT NULL,
                archive_month TEXT,
                file_size INTEGER,
                account_email TEXT,
                file_hash TEXT,
                UNIQUE(message_key, saved_filename)
            )
        """)
        columns = {row[1] for row in conn.execute("PRAGMA table_info(attachments)")}
        if "account_email" not in columns:
            conn.execute("ALTER TABLE attachments ADD COLUMN account_email TEXT")
        if "file_hash" not in columns:
            conn.execute("ALTER TABLE attachments ADD COLUMN file_hash TEXT")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_attachments_mail_date ON attachments(mail_date)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_attachments_archive_month ON attachments(archive_month)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_attachments_file_hash ON attachments(file_hash)")
        # 기존 v0.3.0 DB 파일에도 해시를 채워 두 계정 간 동일 첨부를 다시 받지 않습니다.
        rows = conn.execute(
            "SELECT id, current_path FROM attachments WHERE file_hash IS NULL OR file_hash=''"
        ).fetchall()
        for row_id, current_path in rows:
            try:
                path = Path(current_path)
                if path.is_file():
                    digest = hashlib.sha256(path.read_bytes()).hexdigest()
                    conn.execute("UPDATE attachments SET file_hash=? WHERE id=?", (digest, row_id))
            except Exception:
                pass
        conn.commit()


def db_has_file_hash(file_hash: str) -> bool:
    if not file_hash:
        return False
    init_database()
    with sqlite3.connect(database_path()) as conn:
        return conn.execute(
            "SELECT 1 FROM attachments WHERE file_hash=? LIMIT 1", (file_hash,)
        ).fetchone() is not None


def db_insert_attachment(**row) -> None:
    init_database()
    with sqlite3.connect(database_path()) as conn:
        conn.execute("""
            INSERT OR IGNORE INTO attachments (
                message_key, folder_name, uid, uid_validity, sender, subject,
                mail_date, downloaded_at, original_filename, saved_filename,
                current_path, archive_month, file_size, account_email, file_hash
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            row["message_key"], row["folder_name"], row["uid"], row.get("uid_validity"),
            row.get("sender"), row.get("subject"), row.get("mail_date"),
            row["downloaded_at"], row.get("original_filename"), row["saved_filename"],
            row["current_path"], row.get("archive_month"), row.get("file_size", 0),
            row.get("account_email"), row.get("file_hash"),
        ))
        conn.commit()


def db_update_path(old_path: Path, new_path: Path, archive_month: str) -> None:
    init_database()
    with sqlite3.connect(database_path()) as conn:
        conn.execute(
            "UPDATE attachments SET current_path=?, archive_month=? WHERE current_path=? OR saved_filename=?",
            (str(new_path), archive_month, str(old_path), old_path.name),
        )
        conn.commit()


def file_month(path: Path) -> str:
    match = re.match(r"^(20\d{2})(0[1-9]|1[0-2])\d{2}(?:_|-)", path.name)
    if match:
        return f"{match.group(1)}-{match.group(2)}"
    modified = datetime.fromtimestamp(path.stat().st_mtime)
    return modified.strftime("%Y-%m")


def archive_old_files(log_callback=lambda _message: None) -> dict:
    ensure_folders()
    current_month = datetime.now().strftime("%Y-%m")
    result = {"moved": 0, "failed": 0, "files": []}
    for path in default_download_dir().iterdir():
        if not path.is_file() or path.suffix.lower() not in ALLOWED_EXTENSIONS:
            continue
        try:
            month = file_month(path)
            if month >= current_month:
                continue
            target_folder = archive_dir() / month
            target_folder.mkdir(parents=True, exist_ok=True)
            target = unique_path(target_folder, path.name)
            shutil.move(str(path), str(target))
            db_update_path(path, target, month)
            result["moved"] += 1
            result["files"].append(target.name)
            log_callback(f"월별보관 이동: {path.name} → {month}")
            append_file_log(f"ARCHIVE source={path} target={target}")
        except Exception as exc:
            result["failed"] += 1
            log_callback(f"월별보관 실패: {path.name} ({exc})")
            append_file_log(f"ARCHIVE_ERROR file={path} error={exc}")
    return result


def modified_utf7(text: str) -> str:
    output, buffer = [], []

    def flush() -> None:
        if not buffer:
            return
        raw = "".join(buffer).encode("utf-16-be")
        encoded = base64.b64encode(raw).decode("ascii").rstrip("=").replace("/", ",")
        output.append("&" + encoded + "-")
        buffer.clear()

    for ch in text:
        code = ord(ch)
        if 0x20 <= code <= 0x7E:
            flush()
            output.append("&-" if ch == "&" else ch)
        else:
            buffer.append(ch)
    flush()
    return "".join(output)


def quote_mailbox(mailbox: str) -> str:
    encoded = mailbox if mailbox == "INBOX" else modified_utf7(mailbox)
    return '"' + encoded.replace("\\", "\\\\").replace('"', '\\"') + '"'


def mail_datetime(msg) -> datetime:
    try:
        parsed = parsedate_to_datetime(msg.get("Date"))
        if parsed is not None:
            return parsed.astimezone().replace(tzinfo=None) if parsed.tzinfo else parsed
    except Exception:
        pass
    return datetime.now()


def test_imap_connection(email_address: str, app_password: str) -> tuple[bool, str]:
    if not email_address.strip() or "@" not in email_address:
        return False, "올바른 네이버 메일 주소를 입력하세요."
    if not app_password.strip():
        return False, "애플리케이션 비밀번호를 입력하세요."
    client = None
    try:
        client = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=20)
        status, _ = client.login(email_address.strip().split("@")[0], app_password.strip())
        if status != "OK":
            return False, "로그인에 실패했습니다."
        status, _ = client.select(quote_mailbox("INBOX"), readonly=True)
        return (True, "네이버 메일 연결에 성공했습니다.") if status == "OK" else (False, "받은메일함에 접근하지 못했습니다.")
    except Exception as exc:
        return False, f"연결 오류: {exc}"
    finally:
        if client:
            try: client.logout()
            except Exception: pass


def download_matching_attachments(email_address: str, app_password: str, log_callback, allow_legacy_keys: bool = False) -> dict:
    ensure_folders()
    init_database()
    stats = {
        "account": email_address, "folders": 0, "searched": 0, "matched": 0,
        "downloaded": 0, "duplicates": 0, "failed": 0, "files": [],
    }
    processed = load_processed()
    client = None
    account_id = email_address.strip().lower()
    try:
        log_callback(f"[{account_id}] 네이버 메일에 연결 중...")
        client = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=30)
        client.login(account_id.split("@")[0], app_password.strip())

        for folder_name in TARGET_FOLDERS:
            log_callback(f"[{account_id}] 메일함 열기: {folder_name}")
            status, _ = client.select(quote_mailbox(folder_name), readonly=True)
            if status != "OK":
                stats["failed"] += 1
                log_callback(f"[{account_id}] 메일함 열기 실패: {folder_name}")
                continue
            stats["folders"] += 1

            uid_validity = "unknown"
            status_uv, uv_data = client.response("UIDVALIDITY")
            if status_uv == "UIDVALIDITY" and uv_data and uv_data[0]:
                raw_uv = uv_data[0]
                uid_validity = raw_uv.decode(errors="ignore") if isinstance(raw_uv, bytes) else str(raw_uv)

            status, data = client.uid("search", None, "ALL")
            if status != "OK":
                stats["failed"] += 1
                continue
            uids = data[0].split() if data and data[0] else []
            stats["searched"] += len(uids)
            log_callback(f"[{account_id}] 검색된 메일: {len(uids)}건")

            for uid_bytes in uids:
                uid = uid_bytes.decode(errors="ignore")
                new_key = f"{account_id}|{folder_name}|{uid_validity}:{uid}"
                legacy_folder_key = f"{folder_name}|{uid_validity}:{uid}"
                legacy_inbox_key = f"{uid_validity}:{uid}"
                already = new_key in processed["items"]
                if allow_legacy_keys:
                    already = already or legacy_folder_key in processed["items"]
                    if folder_name == "INBOX":
                        already = already or legacy_inbox_key in processed["items"]
                if already:
                    stats["duplicates"] += 1
                    continue
                try:
                    status, msg_data = client.uid("fetch", uid, "(RFC822)")
                    if status != "OK" or not msg_data:
                        raise RuntimeError("메일 내용을 불러오지 못했습니다.")
                    raw_message = next((item[1] for item in msg_data if isinstance(item, tuple) and len(item) > 1), None)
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

                    parts = []
                    for part in msg.walk():
                        filename = part.get_filename()
                        if filename:
                            name = clean_filename(filename)
                            if Path(name).suffix.lower() in ALLOWED_EXTENSIONS:
                                parts.append((part, name))
                    if not parts:
                        continue

                    stats["matched"] += 1
                    saved_files = []
                    received = mail_datetime(msg)
                    prefix = received.strftime("%Y%m%d")
                    for part, original_name in parts:
                        payload = part.get_payload(decode=True)
                        if payload is None:
                            raise RuntimeError(f"첨부파일을 읽지 못했습니다: {original_name}")
                        file_hash = hashlib.sha256(payload).hexdigest()
                        if db_has_file_hash(file_hash):
                            stats["duplicates"] += 1
                            log_callback(f"[{account_id}] 동일 파일 건너뜀: {original_name}")
                            continue
                        target = unique_path(default_download_dir(), f"{prefix}_{original_name}")
                        target.write_bytes(payload)
                        saved_files.append(target.name)
                        stats["downloaded"] += 1
                        stats["files"].append(target.name)
                        log_callback(f"[{account_id}] 다운로드 완료: {target.name}")
                        db_insert_attachment(
                            message_key=new_key, folder_name=folder_name, uid=uid,
                            uid_validity=uid_validity, sender=sender, subject=subject,
                            mail_date=received.strftime("%Y-%m-%d %H:%M:%S"),
                            downloaded_at=datetime.now().isoformat(timespec="seconds"),
                            original_filename=original_name, saved_filename=target.name,
                            current_path=str(target), archive_month=None, file_size=len(payload),
                            account_email=account_id, file_hash=file_hash,
                        )
                        append_file_log(
                            f"DOWNLOAD account={account_id} folder={folder_name} uid={uid} "
                            f"sender={sender} subject={subject} file={target.name} hash={file_hash}"
                        )

                    processed["items"][new_key] = {
                        "account": account_id, "folder": folder_name, "uid": uid,
                        "sender": sender, "subject": subject,
                        "mail_date": received.isoformat(timespec="seconds"),
                        "downloaded_at": datetime.now().isoformat(timespec="seconds"),
                        "files": saved_files,
                    }
                    save_processed(processed)
                except Exception as exc:
                    stats["failed"] += 1
                    log_callback(f"[{account_id}] 처리 실패 UID {uid}: {exc}")
                    append_file_log(f"ERROR account={account_id} folder={folder_name} uid={uid} error={exc}")

        log_callback(f"[{account_id}] 메일 확인 완료")
        return stats
    finally:
        if client:
            try:
                client.logout()
            except Exception:
                pass


def download_all_accounts(accounts: list[dict], log_callback) -> dict:
    archive_stats = archive_old_files(log_callback)
    total = {
        "accounts": 0, "account_results": [], "folders": 0, "searched": 0,
        "matched": 0, "downloaded": 0, "duplicates": 0, "failed": 0,
        "archived": archive_stats["moved"], "archive_failed": archive_stats["failed"],
    }
    for index, account in enumerate(accounts):
        try:
            result = download_matching_attachments(
                account["email"], account["app_password"], log_callback,
                allow_legacy_keys=(index == 0),
            )
        except Exception as exc:
            result = {
                "account": account["email"], "folders": 0, "searched": 0,
                "matched": 0, "downloaded": 0, "duplicates": 0, "failed": 1,
                "files": [], "error": str(exc),
            }
            log_callback(f"[{account['email']}] 계정 처리 실패: {exc}")
            append_file_log(f"ACCOUNT_ERROR account={account['email']} error={exc}")
        total["accounts"] += 1
        total["account_results"].append(result)
        for key in ("folders", "searched", "matched", "downloaded", "duplicates", "failed"):
            total[key] += result[key]
    after_archive = archive_old_files(log_callback)
    total["archived"] += after_archive["moved"]
    total["archive_failed"] += after_archive["failed"]
    return total


class RavebotApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"RAVEBOT v{VERSION}")
        self.geometry("940x760")
        self.minsize(900, 680)
        self.configure(bg="#f4f6f8")
        self.email1_var = tk.StringVar()
        self.password1_var = tk.StringVar()
        self.email2_var = tk.StringVar()
        self.password2_var = tk.StringVar()
        self.show_password_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="준비 완료")
        self.summary_var = tk.StringVar(value="오늘 업무 시작 버튼 하나로 메일부터 구글시트까지 처리합니다.")
        self.progress_var = tk.DoubleVar(value=0)
        self.progress_text_var = tk.StringVar(value="0%")
        self.dashboard_var = tk.StringVar(value="오늘 처리  -  아직 실행 전")
        self.metric_vars = {
            "mail": tk.StringVar(value="0"),
            "downloaded": tk.StringVar(value="0"),
            "new": tk.StringVar(value="0"),
            "updated": tk.StringVar(value="0"),
            "unchanged": tk.StringVar(value="0"),
            "last_run": tk.StringVar(value="-"),
        }
        self.step_names = ["메일 확인", "다운로드", "엑셀 분석", "변경 비교", "Google 업로드", "완료"]
        self.step_vars = [tk.StringVar(value=f"□ {name}") for name in self.step_names]
        self.is_working = False
        self.tools_visible = False
        self.kakao = KakaoNotifier(kakao_settings_path())
        self.last_change_result = None
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._load_saved_config()
        ensure_folders()
        init_database()
        init_parser_database(database_path())
        self.after(350, self._check_interrupted_run)

    def _build_ui(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Primary.TButton", font=("맑은 고딕", 16, "bold"), padding=16)
        style.configure("Action.TButton", font=("맑은 고딕", 10), padding=8)
        style.configure("Toggle.TButton", font=("맑은 고딕", 10, "bold"), padding=7)

        tk.Label(self, text="RAVEBOT", font=("맑은 고딕", 30, "bold"), bg="#f4f6f8", fg="#111827").pack(pady=(16, 0))
        tk.Label(self, text=f"개점업무 자동화 시스템  v{VERSION}", font=("맑은 고딕", 11), bg="#f4f6f8", fg="#6b7280").pack(pady=(0, 12))

        main_card = tk.Frame(self, bg="white", bd=1, relief="solid")
        main_card.pack(fill="x", padx=28)
        main_inner = tk.Frame(main_card, bg="white")
        main_inner.pack(fill="x", padx=22, pady=18)

        self.today_button = ttk.Button(main_inner, text="▶  오늘 업무 시작", style="Primary.TButton", command=self._start_today_work)
        self.today_button.pack(fill="x")

        quick = tk.Frame(main_inner, bg="white")
        quick.pack(fill="x", pady=(12, 0))
        self.backup_button = ttk.Button(quick, text="📂 백업 열기", style="Action.TButton", command=self._open_backup_folder)
        self.backup_button.pack(side="left", expand=True, fill="x", padx=(0, 5))
        self.history_button = ttk.Button(quick, text="📋 작업 이력", style="Action.TButton", command=self._open_history)
        self.history_button.pack(side="left", expand=True, fill="x", padx=5)
        self.changes_button = ttk.Button(quick, text="🔎 변경 내역", style="Action.TButton", command=self._open_last_changes)
        self.changes_button.pack(side="left", expand=True, fill="x", padx=5)
        self.kakao_button = ttk.Button(quick, text="💬 카카오 설정", style="Action.TButton", command=self._open_kakao_settings)
        self.kakao_button.pack(side="left", expand=True, fill="x", padx=5)
        self.open_button = ttk.Button(quick, text="📁 개점일정 폴더", style="Action.TButton", command=self._open_base_folder)
        self.open_button.pack(side="left", expand=True, fill="x", padx=(5, 0))

        status_card = tk.Frame(self, bg="#eef2ff", bd=1, relief="solid")
        status_card.pack(fill="x", padx=28, pady=(12, 8))
        self.status_label = tk.Label(status_card, textvariable=self.status_var, font=("맑은 고딕", 16, "bold"), bg="#eef2ff", fg="#1e3a8a", anchor="center")
        self.status_label.pack(fill="x", padx=16, pady=(12, 2))
        tk.Label(status_card, textvariable=self.summary_var, font=("맑은 고딕", 9), bg="#eef2ff", fg="#4b5563", anchor="center").pack(fill="x", padx=16)
        progress_row = tk.Frame(status_card, bg="#eef2ff")
        progress_row.pack(fill="x", padx=18, pady=(10, 10))
        self.progress = ttk.Progressbar(progress_row, mode="determinate", maximum=100, variable=self.progress_var)
        self.progress.pack(side="left", fill="x", expand=True, ipady=4)
        tk.Label(progress_row, textvariable=self.progress_text_var, width=5, bg="#eef2ff", fg="#374151", font=("맑은 고딕", 10, "bold")).pack(side="left", padx=(8, 0))
        dashboard = tk.Frame(status_card, bg="#eef2ff")
        dashboard.pack(fill="x", padx=18, pady=(0, 10))
        metrics = [
            ("메일", "mail", "건"), ("다운로드", "downloaded", "개"),
            ("신규", "new", "건"), ("변경", "updated", "건"), ("유지", "unchanged", "건"),
        ]
        for col, (label, key, unit) in enumerate(metrics):
            box = tk.Frame(dashboard, bg="white", bd=1, relief="solid")
            box.grid(row=0, column=col, sticky="nsew", padx=3)
            tk.Label(box, text=label, bg="white", fg="#6b7280", font=("맑은 고딕", 9)).pack(pady=(7, 0))
            value_row = tk.Frame(box, bg="white")
            value_row.pack(pady=(0, 7))
            tk.Label(value_row, textvariable=self.metric_vars[key], bg="white", fg="#111827", font=("맑은 고딕", 17, "bold")).pack(side="left")
            tk.Label(value_row, text=unit, bg="white", fg="#6b7280", font=("맑은 고딕", 9)).pack(side="left", padx=(2, 0), pady=(7, 0))
            dashboard.columnconfigure(col, weight=1)
        last_box = tk.Frame(dashboard, bg="white", bd=1, relief="solid")
        last_box.grid(row=1, column=0, columnspan=5, sticky="ew", padx=3, pady=(6, 0))
        tk.Label(last_box, text="마지막 실행", bg="white", fg="#6b7280", font=("맑은 고딕", 9)).pack(side="left", padx=(10, 4), pady=6)
        tk.Label(last_box, textvariable=self.metric_vars["last_run"], bg="white", fg="#111827", font=("맑은 고딕", 10, "bold")).pack(side="left", pady=6)

        steps_frame = tk.Frame(status_card, bg="#eef2ff")
        steps_frame.pack(fill="x", padx=18, pady=(0, 12))
        for i, var in enumerate(self.step_vars):
            tk.Label(steps_frame, textvariable=var, bg="#eef2ff", fg="#4b5563", font=("맑은 고딕", 9, "bold"), anchor="w").grid(row=i//3, column=i%3, sticky="w", padx=10, pady=2)
            steps_frame.columnconfigure(i % 3, weight=1)

        self.settings_toggle_button = ttk.Button(self, text="▼ 설정 및 수동 도구 펼치기", style="Toggle.TButton", command=self._toggle_tools)
        self.settings_toggle_button.pack(fill="x", padx=28, pady=(2, 6))

        self.tools = ttk.LabelFrame(self, text="설정 및 수동 도구", padding=12)
        form = tk.Frame(self.tools, bg="#f4f6f8")
        form.pack(fill="x")
        tk.Label(form, text="계정 1", bg="#f4f6f8").grid(row=0, column=0, sticky="w")
        self.email1_entry = ttk.Entry(form, textvariable=self.email1_var)
        self.email1_entry.grid(row=1, column=0, sticky="ew", padx=(0, 6), ipady=3)
        self.password1_entry = ttk.Entry(form, textvariable=self.password1_var, show="●")
        self.password1_entry.grid(row=1, column=1, sticky="ew", padx=(0, 6), ipady=3)
        tk.Label(form, text="계정 2 (선택)", bg="#f4f6f8").grid(row=2, column=0, sticky="w", pady=(8,0))
        self.email2_entry = ttk.Entry(form, textvariable=self.email2_var)
        self.email2_entry.grid(row=3, column=0, sticky="ew", padx=(0, 6), ipady=3)
        self.password2_entry = ttk.Entry(form, textvariable=self.password2_var, show="●")
        self.password2_entry.grid(row=3, column=1, sticky="ew", padx=(0, 6), ipady=3)
        ttk.Checkbutton(form, text="비밀번호 표시", variable=self.show_password_var, command=self._toggle_password).grid(row=4, column=1, sticky="w", pady=(5,0))
        form.columnconfigure(0, weight=1); form.columnconfigure(1, weight=1)

        buttons = tk.Frame(self.tools, bg="#f4f6f8")
        buttons.pack(fill="x", pady=(10,0))
        specs = [
            ("연결 테스트", self._start_connection_test, "test_button"),
            ("설정 저장", self._save_only, "save_button"),
            ("메일 확인", self._start_mail_check, "check_button"),
            ("월별 정리", self._manual_archive, "archive_button"),
            ("엑셀 분석", self._start_excel_analysis, "analyze_button"),
            ("시트 설정", self._open_sheet_settings, "sheet_settings_button"),
            ("시트 미리보기", self._start_sheet_preview, "sheet_preview_button"),
            ("시트 반영", self._start_sheet_sync, "sheet_sync_button"),
            ("설정 백업", self._backup_settings, "settings_backup_button"),
            ("설정 복원", self._restore_settings, "settings_restore_button"),
        ]
        for i, (text, cmd, attr) in enumerate(specs):
            b=ttk.Button(buttons, text=text, command=cmd)
            b.grid(row=i//5, column=i%5, sticky="ew", padx=3, pady=3)
            setattr(self, attr, b)
        for i in range(5): buttons.columnconfigure(i, weight=1)

        self.log_card = tk.Frame(self, bg="white", bd=1, relief="solid")
        log_card = self.log_card
        log_card.pack(fill="both", expand=True, padx=28, pady=(2, 14))
        tk.Label(log_card, text="실행 로그", font=("맑은 고딕", 10, "bold"), bg="white", anchor="w").pack(fill="x", padx=14, pady=(10, 5))
        self.log_text = scrolledtext.ScrolledText(log_card, height=10, font=("맑은 고딕", 9), wrap="word", state="disabled")
        self.log_text.pack(fill="both", expand=True, padx=14, pady=(0, 12))
        self.log_text.tag_configure("success", foreground="#15803d")
        self.log_text.tag_configure("info", foreground="#1d4ed8")
        self.log_text.tag_configure("warning", foreground="#b45309")
        self.log_text.tag_configure("error", foreground="#b91c1c")
        self._log(f"다운로드: {default_download_dir()}", "info")
        self._log(f"월별보관: {archive_dir()}", "info")
        self._log("평소에는 '오늘 업무 시작' 버튼만 누르면 됩니다.", "success")

    def _check_interrupted_run(self):
        state = load_json(run_state_path(), {})
        if not isinstance(state, dict) or state.get("status") != "running":
            return
        stage = state.get("stage", "알 수 없는 단계")
        updated = state.get("updated_at", "")
        self.status_var.set("이전 작업 비정상 종료 감지")
        self.summary_var.set(f"중단 단계: {stage}")
        self._log(f"이전 작업이 '{stage}' 단계에서 종료되었습니다. ({updated})", "warning")
        messagebox.showwarning(
            APP_NAME,
            f"이전 작업이 정상적으로 끝나지 않았습니다.\n\n중단 단계: {stage}\n기록 시각: {updated}\n\n오늘 업무를 다시 실행하면 처음부터 안전하게 처리합니다.",
        )
        clear_run_state()

    def _backup_settings(self):
        ensure_folders()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        target = settings_backup_dir() / stamp
        target.mkdir(parents=True, exist_ok=True)
        copied = []
        for source in (config_path(), sheet_settings_path(), kakao_settings_path(), processed_path()):
            if source.exists():
                shutil.copy2(source, target / source.name)
                copied.append(source.name)
        self._log(f"환경설정 백업 완료: {target}", "success")
        messagebox.showinfo(APP_NAME, f"환경설정을 백업했습니다.\n\n{target}\n\n파일 {len(copied)}개")

    def _restore_settings(self):
        ensure_folders()
        selected = filedialog.askdirectory(parent=self, title="복원할 설정 백업 폴더 선택", initialdir=str(settings_backup_dir()))
        if not selected:
            return
        source_dir = Path(selected)
        candidates = {
            "config.local.json": config_path(),
            "settings.json": sheet_settings_path(),
            "kakao_settings.json": kakao_settings_path(),
            "processed.json": processed_path(),
        }
        found = [name for name in candidates if (source_dir / name).exists()]
        if not found:
            messagebox.showwarning(APP_NAME, "선택한 폴더에 복원할 설정 파일이 없습니다.")
            return
        if not messagebox.askyesno(APP_NAME, f"현재 설정을 덮어쓰고 복원할까요?\n\n복원 파일: {len(found)}개"):
            return
        for name in found:
            shutil.copy2(source_dir / name, candidates[name])
        self._load_saved_config()
        self.kakao = KakaoNotifier(kakao_settings_path())
        self._log(f"환경설정 복원 완료: {source_dir}", "success")
        messagebox.showinfo(APP_NAME, "환경설정을 복원했습니다.\n프로그램을 다시 실행하면 모든 설정이 확실하게 반영됩니다.")

    def _apply_sync_with_retry(self, settings, max_attempts=3):
        last_error = None
        for attempt in range(1, max_attempts + 1):
            try:
                if attempt > 1:
                    self._thread_log(f"Google Sheets 재시도 {attempt}/{max_attempts}")
                return apply_sync(database_path(), settings, app_dir(), self._thread_log)
            except Exception as exc:
                last_error = exc
                append_file_log(f"SHEET_RETRY attempt={attempt}/{max_attempts} error={exc}")
                if attempt >= max_attempts:
                    break
                wait_seconds = attempt * 3
                self._thread_log(f"Google Sheets 연결 실패: {exc}")
                self._thread_log(f"{wait_seconds}초 후 자동 재시도합니다.")
                time.sleep(wait_seconds)
        raise RuntimeError(f"Google Sheets {max_attempts}회 재시도 실패: {last_error}")

    def _toggle_tools(self):
        if self.tools_visible:
            self.tools.pack_forget()
            self.settings_toggle_button.configure(text="▼ 설정 및 수동 도구 펼치기")
            self.tools_visible = False
        else:
            self.tools.pack(fill="x", padx=28, pady=(0, 8), before=self.log_card)
            self.settings_toggle_button.configure(text="▲ 설정 및 수동 도구 접기")
            self.tools_visible = True

    def _load_saved_config(self):
        accounts = config_accounts()
        if accounts:
            self.email1_var.set(accounts[0].get("email", ""))
            self.password1_var.set(accounts[0].get("app_password", ""))
        if len(accounts) > 1:
            self.email2_var.set(accounts[1].get("email", ""))
            self.password2_var.set(accounts[1].get("app_password", ""))

    def _toggle_password(self):
        show = "" if self.show_password_var.get() else "●"
        self.password1_entry.configure(show=show)
        self.password2_entry.configure(show=show)

    def _collect_accounts(self):
        raw = [
            (self.email1_var.get().strip(), self.password1_var.get().strip(), "계정 1"),
            (self.email2_var.get().strip(), self.password2_var.get().strip(), "계정 2"),
        ]
        accounts = []
        for email_address, password, label in raw:
            if not email_address and not password:
                continue
            if not email_address or not password:
                messagebox.showwarning(APP_NAME, f"{label}의 메일 주소와 앱 비밀번호를 모두 입력하세요.")
                return None
            if "@" not in email_address:
                messagebox.showwarning(APP_NAME, f"{label}의 메일 주소를 확인하세요.")
                return None
            accounts.append({"email": email_address, "app_password": password})
        if not accounts:
            messagebox.showwarning(APP_NAME, "최소 한 개의 메일 계정을 입력하세요.")
            return None
        return accounts

    def _set_busy(self, busy):
        self.is_working = bool(busy)
        state = "disabled" if busy else "normal"
        buttons = (self.today_button, self.test_button, self.save_button, self.check_button,
                   self.archive_button, self.analyze_button, self.sheet_settings_button,
                   self.sheet_preview_button, self.sheet_sync_button, self.backup_button,
                   self.history_button, self.kakao_button, self.open_button, self.settings_toggle_button,
                   self.settings_backup_button, self.settings_restore_button)
        for button in buttons:
            button.configure(state=state)
        self.today_button.configure(text="⏳  업무 진행중..." if busy else ("✔  업무 완료" if self.progress_var.get() >= 100 else "▶  오늘 업무 시작"))
        if not busy and self.progress_var.get() >= 100:
            self.progress_text_var.set("100%")

    def _set_progress(self, value, status=None):
        value = max(0, min(100, float(value)))
        self.progress_var.set(value)
        self.progress_text_var.set(f"{int(value)}%")
        if status:
            self.status_var.set(status)
        self.update_idletasks()

    def _reset_work_display(self):
        for key in ("mail", "downloaded", "new", "updated", "unchanged"):
            self.metric_vars[key].set("0")
        for i, name in enumerate(self.step_names):
            self.step_vars[i].set(f"□ {name}")

    def _set_step(self, active_index):
        for i, name in enumerate(self.step_names):
            if i < active_index:
                mark = "✔"
            elif i == active_index:
                mark = "▶"
            else:
                mark = "□"
            self.step_vars[i].set(f"{mark} {name}")

    def _complete_steps(self):
        for i, name in enumerate(self.step_names):
            self.step_vars[i].set(f"✔ {name}")

    def _on_close(self):
        if self.is_working:
            if not messagebox.askyesno(APP_NAME, "업무가 진행 중입니다.\n\n정말 종료하시겠습니까?"):
                return
        self.destroy()

    def _save_only(self):
        accounts = self._collect_accounts()
        if accounts:
            save_config(accounts)
            self._log("설정 저장 완료")
            self.status_var.set("설정을 저장했습니다.")

    def _start_connection_test(self):
        accounts = self._collect_accounts()
        if not accounts:
            return
        self._set_busy(True)
        threading.Thread(target=self._run_connection_test, args=(accounts,), daemon=True).start()

    def _run_connection_test(self, accounts):
        results = []
        for account in accounts:
            success, message = test_imap_connection(account["email"], account["app_password"])
            results.append((account["email"], success, message))
        self.after(0, self._finish_connection_test, accounts, results)

    def _finish_connection_test(self, accounts, results):
        self._set_busy(False)
        success_count = 0
        lines = []
        for email_address, success, message in results:
            mark = "성공" if success else "실패"
            lines.append(f"{mark}: {email_address}\n{message}")
            self._log(f"{mark}: {email_address} - {message}")
            success_count += int(success)
        if success_count == len(results):
            save_config(accounts)
            self.status_var.set(f"메일계정 {success_count}개 연결에 성공했습니다.")
            messagebox.showinfo(APP_NAME, "모든 메일계정 연결에 성공했습니다.\n\n" + "\n\n".join(lines))
        else:
            self.status_var.set(f"메일계정 {success_count}/{len(results)}개 연결 성공")
            messagebox.showerror(APP_NAME, "일부 메일계정 연결에 실패했습니다.\n\n" + "\n\n".join(lines))

    def _start_mail_check(self):
        accounts = self._collect_accounts()
        if not accounts:
            return
        save_config(accounts)
        self._set_busy(True)
        self.status_var.set("메일 확인 및 월별 정리 중...")
        self._log("-" * 56)
        self._log(f"메일 확인 시작: 계정 {len(accounts)}개")
        threading.Thread(target=self._run_mail_check, args=(accounts,), daemon=True).start()

    def _thread_log(self, message):
        self.after(0, self._log, message)

    def _run_mail_check(self, accounts):
        try:
            stats = download_all_accounts(accounts, self._thread_log)
            self.after(0, self._finish_mail_check, stats, None)
        except Exception as exc:
            append_file_log(f"FATAL {exc}")
            self.after(0, self._finish_mail_check, None, str(exc))

    def _finish_mail_check(self, stats, error):
        self._set_busy(False)
        if error:
            self.status_var.set(f"실패: {error}")
            self._log(f"실패: {error}")
            messagebox.showerror(APP_NAME, error)
            return
        summary = (
            f"계정 {stats['accounts']}개 · 폴더 {stats['folders']}개 · 메일 {stats['searched']}건 · "
            f"조건 일치 {stats['matched']}건 · 다운로드 {stats['downloaded']}개 · "
            f"중복 {stats['duplicates']}개 · 월별보관 {stats['archived']}개 · "
            f"실패 {stats['failed'] + stats['archive_failed']}개"
        )
        details = "\n".join(
            f"{item['account']}: 검색 {item['searched']} / 다운로드 {item['downloaded']} / 중복 {item['duplicates']} / 실패 {item['failed']}"
            for item in stats["account_results"]
        )
        self.status_var.set("메일 확인 완료")
        self.summary_var.set(summary)
        self._log(summary)
        if details:
            self._log(details.replace("\n", " | "))
        messagebox.showinfo(APP_NAME, summary + ("\n\n" + details if details else ""))

    def _manual_archive(self):
        result = archive_old_files(self._log)
        messagebox.showinfo(APP_NAME, f"월별 정리 완료\n\n이동 {result['moved']}개\n실패 {result['failed']}개")

    def _start_excel_analysis(self):
        self._set_busy(True)
        self.status_var.set("개점 엑셀 분석 중...")
        self._log("-" * 56)
        self._log("엑셀 분석 시작")
        roots = [default_download_dir(), archive_dir()]
        threading.Thread(target=self._run_excel_analysis, args=(roots,), daemon=True).start()

    def _run_excel_analysis(self, roots):
        try:
            stats = analyze_excel_files(database_path(), roots, self._thread_log)
            self.after(0, self._finish_excel_analysis, stats, None)
        except Exception as exc:
            append_file_log(f"PARSER_FATAL {exc}")
            self.after(0, self._finish_excel_analysis, None, str(exc))

    def _finish_excel_analysis(self, stats, error):
        self._set_busy(False)
        if error:
            self.status_var.set(f"엑셀 분석 실패: {error}")
            self._log(f"엑셀 분석 실패: {error}")
            messagebox.showerror(APP_NAME, error)
            return
        summary = (
            f"파일 발견 {stats['files_found']}개 · 새 분석 {stats['files_parsed']}개 · "
            f"기분석 {stats['files_skipped']}개 · 점포행 {stats['rows']}건 · "
            f"신규 {stats['new']}건 · 수정 {stats['updated']}건 · "
            f"변동없음 {stats['unchanged']}건 · 실패 {stats['files_failed']}개"
        )
        self.status_var.set("엑셀 분석 완료")
        self.summary_var.set(summary)
        self._log(summary)
        detail = ""
        if stats.get("errors"):
            detail = "\n\n실패 파일:\n" + "\n".join(stats["errors"][:10])
        messagebox.showinfo(APP_NAME, summary + detail)


    def _start_today_work(self):
        accounts = self._collect_accounts()
        if not accounts:
            return
        settings = load_settings(sheet_settings_path())
        if not settings.get("google_sheet_id"):
            messagebox.showwarning(APP_NAME, "먼저 '시트 설정'에서 구글시트 연결을 저장하세요.")
            return
        prompt = "메일 확인 → 월별 정리 → 엑셀 분석 → 백업 → 구글시트 반영을 순서대로 실행합니다.\n\n시작할까요?"
        if not messagebox.askyesno(APP_NAME, prompt):
            return
        save_config(accounts)
        self._reset_work_display()
        self._set_step(0)
        self._set_busy(True)
        self._set_progress(2, "오늘 업무를 시작합니다...")
        self._log("-" * 56)
        self._log("오늘 업무 자동 실행 시작")
        started = datetime.now()
        threading.Thread(target=self._run_today_work, args=(accounts, started), daemon=True).start()

    def _run_today_work(self, accounts, started):
        result = {"started_at": started.isoformat(timespec="seconds"), "success": False}
        current_stage = "시작 준비"
        try:
            write_run_state(current_stage)
            self.after(0, self._set_step, 0)
            current_stage = "메일 확인"
            write_run_state(current_stage)
            self.after(0, self._set_progress, 10, "1/6 메일 확인 중...")
            mail_stats = download_all_accounts(accounts, self._thread_log)
            result["mail"] = mail_stats
            self.after(0, self.metric_vars["mail"].set, str(mail_stats.get("searched", 0)))
            self.after(0, self.metric_vars["downloaded"].set, str(mail_stats.get("downloaded", 0)))
            self.after(0, self._set_step, 2)

            current_stage = "엑셀 분석"
            write_run_state(current_stage)
            self.after(0, self._set_progress, 40, "3/6 엑셀 분석 중...")
            parser_stats = analyze_excel_files(database_path(), [default_download_dir(), archive_dir()], self._thread_log)
            result["parser"] = parser_stats
            self.after(0, self._set_step, 3)

            current_stage = "Google Sheets 반영"
            write_run_state(current_stage)
            self.after(0, self._set_progress, 65, "4/6 변경 비교 및 Google 반영 중...")
            settings = load_settings(sheet_settings_path())
            sheet_result = self._apply_sync_with_retry(settings, max_attempts=3)
            result["sheet"] = sheet_result
            self.after(0, self.metric_vars["new"].set, str(sheet_result.get("new", 0)))
            self.after(0, self.metric_vars["updated"].set, str(sheet_result.get("updated", 0)))
            self.after(0, self.metric_vars["unchanged"].set, str(sheet_result.get("unchanged", 0)))
            self.after(0, self._set_step, 5)

            current_stage = "카카오 완료 알림"
            write_run_state(current_stage)
            self.after(0, self._set_progress, 90, "6/6 완료 알림 처리 중...")
            elapsed = int((datetime.now() - started).total_seconds())
            message = self._build_kakao_message(mail_stats, parser_stats, sheet_result, elapsed)
            kakao_status = self.kakao.send_text(message)
            result["kakao"] = kakao_status
            result["success"] = True
            result["elapsed_seconds"] = elapsed
            write_run_state("완료", status="completed")
            result["finished_at"] = datetime.now().isoformat(timespec="seconds")
            self._save_history(result)
            self.after(0, self._finish_today_work, result, None)
        except Exception as exc:
            result["error"] = str(exc)
            result["failed_stage"] = current_stage
            write_run_state(current_stage, status="failed", error=str(exc))
            result["finished_at"] = datetime.now().isoformat(timespec="seconds")
            result["elapsed_seconds"] = int((datetime.now() - started).total_seconds())
            self._save_history(result)
            append_file_log(f"TODAY_WORK_ERROR stage={current_stage} error={exc}")
            try:
                self.kakao.send_text(f"[RAVEBOT]\n❌ 개점업무 처리 실패\n\n오류: {exc}")
            except Exception:
                pass
            self.after(0, self._finish_today_work, result, str(exc))

    def _build_kakao_message(self, mail_stats, parser_stats, sheet_result, elapsed):
        return (
            "[RAVEBOT]\n✅ 오늘 개점업무 완료\n\n"
            f"메일 검색: {mail_stats.get('searched', 0)}건\n"
            f"다운로드: {mail_stats.get('downloaded', 0)}개\n"
            f"신규: {sheet_result.get('new', 0)}건\n"
            f"수정: {sheet_result.get('updated', 0)}건\n"
            f"유지: {sheet_result.get('unchanged', 0)}건\n"
            f"완료시간: {datetime.now():%H:%M}\n"
            f"소요시간: {elapsed}초"
        )

    def _finish_today_work(self, result, error):
        self._set_busy(False)
        if error:
            self.today_button.configure(text="▶  오늘 업무 시작")
            self._set_progress(0, "오늘 업무 처리 실패")
            failed_stage = result.get("failed_stage", "알 수 없는 단계")
            self.summary_var.set(f"실패 단계: {failed_stage} · {error}")
            self._log(f"자동 실행 실패 [{failed_stage}]: {error}", "error")
            messagebox.showerror(APP_NAME, f"오늘 업무 처리 중 오류가 발생했습니다.\n\n실패 단계: {failed_stage}\n오류: {error}")
            return
        sheet = result.get("sheet", {})
        mail = result.get("mail", {})
        kakao = result.get("kakao", {})
        self.last_change_result = sheet
        clear_run_state()
        self._set_progress(100, "오늘 업무 완료")
        self.today_button.configure(text="✔  업무 완료")
        self._complete_steps()
        self.metric_vars["last_run"].set(datetime.now().strftime("%Y-%m-%d %H:%M"))
        summary = (f"다운로드 {mail.get('downloaded',0)}개 · 신규 {sheet.get('new',0)}건 · "
                   f"수정 {sheet.get('updated',0)}건 · 유지 {sheet.get('unchanged',0)}건 · "
                   f"{result.get('elapsed_seconds',0)}초")
        self.summary_var.set(summary)
        self.dashboard_var.set(f"오늘 처리  |  신규 {sheet.get('new',0)}  수정 {sheet.get('updated',0)}  유지 {sheet.get('unchanged',0)}  |  마지막 실행 {datetime.now():%H:%M}")
        self._log("자동 실행 완료: " + summary, "success")
        self._play_complete_sound()
        kakao_line = kakao.get("message", "카카오 설정 안 됨") if isinstance(kakao, dict) else str(kakao)
        backup_line = sheet.get("backup_path", "")
        popup = f"오늘 업무 완료\n\n{summary}\n\n카카오: {kakao_line}"
        if backup_line:
            popup += f"\n\n백업:\n{backup_line}"
        messagebox.showinfo(APP_NAME, popup)

    def _save_history(self, item):
        data = load_json(history_path(), [])
        if not isinstance(data, list):
            data = []
        data.insert(0, item)
        history_path().write_text(json.dumps(data[:200], ensure_ascii=False, indent=2), encoding="utf-8")

    def _open_history(self):
        data = load_json(history_path(), [])
        win = tk.Toplevel(self)
        win.title("RAVEBOT 작업 이력")
        win.geometry("720x500")
        text = scrolledtext.ScrolledText(win, font=("맑은 고딕", 10), wrap="word")
        text.pack(fill="both", expand=True, padx=12, pady=12)
        if not data:
            text.insert("end", "아직 저장된 작업 이력이 없습니다.")
        for item in data:
            sheet = item.get("sheet", {}) or {}
            mail = item.get("mail", {}) or {}
            mark = "성공" if item.get("success") else "실패"
            text.insert("end", f"{item.get('finished_at','')}  [{mark}]\n")
            text.insert("end", f"다운로드 {mail.get('downloaded',0)} · 신규 {sheet.get('new',0)} · 수정 {sheet.get('updated',0)} · 유지 {sheet.get('unchanged',0)} · {item.get('elapsed_seconds',0)}초\n")
            if item.get("error"):
                text.insert("end", f"오류: {item['error']}\n")
            text.insert("end", "-" * 68 + "\n")
        text.configure(state="disabled")

    def _open_kakao_settings(self):
        win = tk.Toplevel(self)
        win.title("카카오 나에게 보내기 설정")
        win.geometry("680x390")
        win.resizable(False, False)
        frame = ttk.Frame(win, padding=18)
        frame.pack(fill="both", expand=True)
        current = self.kakao.load_settings()
        key_var = tk.StringVar(value=current.get("rest_api_key", ""))
        uri_var = tk.StringVar(value=current.get("redirect_uri", "http://localhost:8765/oauth/callback"))
        ttk.Label(frame, text="REST API 키").grid(row=0, column=0, sticky="w", pady=7)
        ttk.Entry(frame, textvariable=key_var, width=60, show="●").grid(row=0, column=1, sticky="ew", padx=(12, 0), pady=7)
        ttk.Label(frame, text="Redirect URI").grid(row=1, column=0, sticky="w", pady=7)
        ttk.Entry(frame, textvariable=uri_var, width=60).grid(row=1, column=1, sticky="ew", padx=(12, 0), pady=7)
        note = ("카카오 디벨로퍼스 → 카카오 로그인 → 고급에서 위 Redirect URI를 등록한 뒤 로그인하세요.\n"
                "권장값: http://localhost:8765/oauth/callback\n"
                "REST API 키는 외부에 공개하지 마세요.")
        ttk.Label(frame, text=note, foreground="#6b7280", wraplength=610).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 14))
        status = tk.StringVar(value=self.kakao.status_text())
        ttk.Label(frame, textvariable=status, font=("맑은 고딕", 10, "bold")).grid(row=3, column=0, columnspan=2, sticky="w", pady=8)

        def save():
            self.kakao.save_settings(key_var.get().strip(), uri_var.get().strip())
            status.set(self.kakao.status_text())
            self._log("카카오 설정 저장")

        def login():
            save()
            threading.Thread(target=lambda: self._kakao_login_worker(status), daemon=True).start()

        def test():
            save()
            result = self.kakao.send_text("[RAVEBOT]\n✅ 카카오 알림 연결 테스트 성공")
            status.set(result.get("message", str(result)))
            messagebox.showinfo(APP_NAME, status.get(), parent=win)

        btn = ttk.Frame(frame)
        btn.grid(row=4, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(btn, text="저장", command=save).pack(side="left", padx=4)
        ttk.Button(btn, text="카카오 로그인", command=login).pack(side="left", padx=4)
        ttk.Button(btn, text="테스트 전송", command=test).pack(side="left", padx=4)
        frame.columnconfigure(1, weight=1)

    def _kakao_login_worker(self, status_var):
        try:
            self.after(0, status_var.set, "브라우저에서 카카오 로그인을 완료하세요...")
            result = self.kakao.login()
            self.after(0, status_var.set, result.get("message", "로그인 완료"))
            self.after(0, messagebox.showinfo, APP_NAME, result.get("message", "카카오 로그인 완료"))
        except Exception as exc:
            self.after(0, status_var.set, f"로그인 실패: {exc}")
            self.after(0, messagebox.showerror, APP_NAME, str(exc))

    def _open_sheet_settings(self):
        settings = load_settings(sheet_settings_path())
        win = tk.Toplevel(self)
        win.title("구글시트 설정")
        win.geometry("700x485")
        win.resizable(False, False)
        frame = ttk.Frame(win, padding=18)
        frame.pack(fill="both", expand=True)

        sheet_var = tk.StringVar(value=str(settings.get("google_sheet_id", "")))
        credential_var = tk.StringVar(value=str(settings.get("service_account_file", "service_account.json")))
        regions_var = tk.StringVar(value=", ".join(settings.get("regions", [])))
        current_var = tk.StringVar(value=str(settings.get("worksheet_name", "개점현황")))
        history_var = tk.StringVar(value=str(settings.get("history_worksheet_name", "변경내역")))
        test_var = tk.BooleanVar(value=bool(settings.get("test_run", True)))
        month_only_var = tk.BooleanVar(value=bool(settings.get("current_month_only", True)))
        backup_var = tk.BooleanVar(value=bool(settings.get("auto_backup", True)))

        ttk.Label(frame, text="구글시트 ID 또는 URL").grid(row=0, column=0, sticky="w", pady=6)
        ttk.Entry(frame, textvariable=sheet_var, width=62).grid(row=0, column=1, columnspan=2, sticky="ew", padx=(12, 0), pady=6)

        ttk.Label(frame, text="서비스 계정 JSON").grid(row=1, column=0, sticky="w", pady=6)
        ttk.Entry(frame, textvariable=credential_var, width=52).grid(row=1, column=1, sticky="ew", padx=(12, 6), pady=6)

        def browse_json():
            selected = filedialog.askopenfilename(
                parent=win, title="서비스 계정 JSON 선택",
                filetypes=[("JSON 파일", "*.json"), ("모든 파일", "*.*")],
                initialdir=str(app_dir()),
            )
            if selected:
                credential_var.set(selected)

        ttk.Button(frame, text="찾아보기", command=browse_json).grid(row=1, column=2, sticky="e", pady=6)

        rows = [
            (2, "담당지역 (쉼표 구분)", regions_var),
            (3, "개점현황 탭 이름", current_var),
            (4, "변경내역 탭 이름", history_var),
        ]
        for idx, label, var in rows:
            ttk.Label(frame, text=label).grid(row=idx, column=0, sticky="w", pady=6)
            ttk.Entry(frame, textvariable=var, width=62).grid(row=idx, column=1, columnspan=2, sticky="ew", padx=(12, 0), pady=6)

        ttk.Checkbutton(frame, text="이번 달 오픈 데이터만 반영 (권장)", variable=month_only_var).grid(row=5, column=1, columnspan=2, sticky="w", padx=(12, 0), pady=(8, 2))
        ttk.Checkbutton(frame, text="반영 전에 구글시트 자동 백업", variable=backup_var).grid(row=6, column=1, columnspan=2, sticky="w", padx=(12, 0), pady=2)
        ttk.Checkbutton(frame, text="기본값을 시험 실행으로 사용", variable=test_var).grid(row=7, column=1, columnspan=2, sticky="w", padx=(12, 0), pady=2)
        ttk.Label(
            frame,
            text="백업 위치: 프로그램 폴더\backup\연도-월\n이번 달 모드는 다른 달의 기존 자료를 보존합니다.",
            foreground="#6b7280",
        ).grid(row=8, column=0, columnspan=3, sticky="w", pady=(8, 12))

        def collect_settings():
            saved = dict(settings)
            saved.update({
                "google_sheet_id": extract_sheet_id(sheet_var.get()),
                "service_account_file": credential_var.get().strip() or "service_account.json",
                "regions": [x.strip() for x in regions_var.get().split(",") if x.strip()],
                "worksheet_name": current_var.get().strip() or "개점현황",
                "history_worksheet_name": history_var.get().strip() or "변경내역",
                "test_run": bool(test_var.get()),
                "current_month_only": bool(month_only_var.get()),
                "auto_backup": bool(backup_var.get()),
            })
            return saved

        def do_test():
            try:
                candidate = collect_settings()
                result = test_connection(candidate, app_dir())
                messagebox.showinfo(
                    APP_NAME,
                    "구글 연결 성공\n\n"
                    f"JSON: {result['credential']}\n"
                    f"서비스 계정: {result.get('service_email', '')}\n"
                    f"스프레드시트: {result['spreadsheet_title']}\n"
                    f"탭: {result['worksheet']} / {result['history_worksheet']}",
                    parent=win,
                )
            except Exception as exc:
                messagebox.showerror(APP_NAME, str(exc), parent=win)

        def do_save():
            saved = collect_settings()
            save_settings(sheet_settings_path(), saved)
            self._log("구글시트 설정 저장 완료")
            self.status_var.set("구글시트 설정을 저장했습니다.")
            win.destroy()

        buttons = ttk.Frame(frame)
        buttons.grid(row=9, column=1, columnspan=2, sticky="e", pady=(8, 0))
        ttk.Button(buttons, text="연결 테스트", command=do_test).pack(side="left", padx=(0, 8))
        ttk.Button(buttons, text="저장", command=do_save).pack(side="left")
        frame.columnconfigure(1, weight=1)
        win.transient(self)
        win.grab_set()

    def _start_sheet_preview(self):
        self._set_busy(True)
        self.status_var.set("구글시트 미리보기 계산 중...")
        self._log("구글시트 미리보기 시작")
        threading.Thread(target=self._run_sheet_action, args=(True,), daemon=True).start()

    def _start_sheet_sync(self):
        settings = load_settings(sheet_settings_path())
        mode = "이번 달 데이터만" if settings.get("current_month_only", True) else "전체 데이터"
        backup = "자동 백업 후" if settings.get("auto_backup", True) else "백업 없이"
        question = f"{backup} {mode} 구글시트에 반영합니다.\n\n계속할까요?"
        if not messagebox.askyesno(APP_NAME, question):
            return
        self._set_busy(True)
        self.status_var.set("구글시트 반영 중...")
        self._log("구글시트 실제 반영 시작")
        threading.Thread(target=self._run_sheet_action, args=(False,), daemon=True).start()

    def _run_sheet_action(self, preview_only):
        try:
            settings = load_settings(sheet_settings_path())
            if preview_only:
                result = preview_sync(database_path(), settings, app_dir())
            else:
                result = self._apply_sync_with_retry(settings, max_attempts=3)
            self.after(0, self._finish_sheet_action, preview_only, result, None)
        except Exception as exc:
            append_file_log(f"SHEET_SYNC_ERROR {exc}")
            self.after(0, self._finish_sheet_action, preview_only, None, str(exc))

    def _finish_sheet_action(self, preview_only, result, error):
        self._set_busy(False)
        if error:
            self.status_var.set(f"구글시트 실패: {error}")
            self._log(f"구글시트 실패: {error}")
            messagebox.showerror(APP_NAME, error)
            return
        summary = (
            f"대상 {result['total']}건 · 신규 {result['new']}건 · "
            f"변경 {result['updated']}건 · 유지 {result['unchanged']}건"
        )
        mode = "미리보기" if preview_only else "반영"
        self.status_var.set(f"구글시트 {mode} 완료")
        self.summary_var.set(summary)
        self.last_change_result = result
        self._log(f"구글시트 {mode}: {summary}")
        backup_info = ""
        if not preview_only and result.get("backup_path"):
            backup_info = f"\n\n백업 파일:\n{result['backup_path']}"
        messagebox.showinfo(APP_NAME, f"구글시트 {mode} 완료\n\n{summary}{backup_info}")
        if preview_only and (result.get("new", 0) or result.get("updated", 0)):
            self._show_change_details(result)

    def _open_last_changes(self):
        if not self.last_change_result:
            messagebox.showinfo(APP_NAME, "아직 확인할 변경 내역이 없습니다.\n\n'시트 미리보기' 또는 '오늘 업무 시작'을 먼저 실행하세요.")
            return
        self._show_change_details(self.last_change_result)

    def _show_change_details(self, result):
        details = result.get("details", []) if isinstance(result, dict) else []
        win = tk.Toplevel(self)
        win.title("오늘 변경 내역")
        win.geometry("980x610")
        win.minsize(820, 480)

        top = ttk.Frame(win, padding=(14, 12, 14, 6))
        top.pack(fill="x")
        ttk.Label(top, text="변경 내역", font=("맑은 고딕", 18, "bold")).pack(side="left")
        counts = f"신규 {result.get('new', 0)}건  ·  변경 {result.get('updated', 0)}건  ·  유지 {result.get('unchanged', 0)}건"
        ttk.Label(top, text=counts, foreground="#4b5563").pack(side="left", padx=(16, 0))
        ttk.Button(top, text="엑셀 보고서 저장", command=lambda: self._export_change_report(result, win)).pack(side="right")

        body = ttk.Frame(win, padding=(14, 4, 14, 14))
        body.pack(fill="both", expand=True)
        columns = ("status", "brand", "code", "store", "field", "old", "new")
        tree = ttk.Treeview(body, columns=columns, show="headings")
        headings = {
            "status": "구분", "brand": "브랜드", "code": "점포코드", "store": "점포명",
            "field": "변경 항목", "old": "변경 전", "new": "변경 후",
        }
        widths = {"status": 70, "brand": 100, "code": 90, "store": 150, "field": 110, "old": 180, "new": 180}
        for col in columns:
            tree.heading(col, text=headings[col])
            tree.column(col, width=widths[col], minwidth=60, anchor="w")
        yscroll = ttk.Scrollbar(body, orient="vertical", command=tree.yview)
        xscroll = ttk.Scrollbar(body, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)

        if details:
            for item in details:
                changes = item.get("changes") or [{"field": "", "old": "", "new": ""}]
                for change in changes:
                    tree.insert("", "end", values=(
                        item.get("status", ""), item.get("brand", ""), item.get("store_code", ""),
                        item.get("store_name", ""), change.get("field", ""),
                        change.get("old", ""), change.get("new", ""),
                    ))
        else:
            tree.insert("", "end", values=("안내", "", "", "변경된 점포가 없습니다.", "", "", ""))

    def _export_change_report(self, result, parent=None):
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill
        except ImportError:
            messagebox.showerror(APP_NAME, "보고서 저장에 필요한 openpyxl이 없습니다. RUN_RAVEBOT.bat를 다시 실행하세요.", parent=parent)
            return
        report_dir = default_base_dir() / "보고서" / datetime.now().strftime("%Y-%m")
        report_dir.mkdir(parents=True, exist_ok=True)
        default_name = f"RAVEBOT_변경내역_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        selected = filedialog.asksaveasfilename(
            parent=parent, title="변경 내역 보고서 저장", initialdir=str(report_dir),
            initialfile=default_name, defaultextension=".xlsx",
            filetypes=[("Excel 통합 문서", "*.xlsx")],
        )
        if not selected:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "변경내역"
        headers = ["구분", "브랜드", "점포코드", "점포명", "오픈일", "변경 항목", "변경 전", "변경 후", "점포키"]
        ws.append(headers)
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9EAF7")
        for item in result.get("details", []):
            changes = item.get("changes") or [{"field": "", "old": "", "new": ""}]
            for change in changes:
                ws.append([
                    item.get("status", ""), item.get("brand", ""), item.get("store_code", ""),
                    item.get("store_name", ""), item.get("open_date", ""), change.get("field", ""),
                    change.get("old", ""), change.get("new", ""), item.get("store_key", ""),
                ])
        widths = [10, 14, 14, 24, 14, 18, 30, 30, 30]
        for idx, width in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + idx)].width = width
        ws.freeze_panes = "A2"
        wb.save(selected)
        self._log(f"변경 내역 보고서 저장: {selected}", "success")
        messagebox.showinfo(APP_NAME, f"변경 내역 보고서를 저장했습니다.\n\n{selected}", parent=parent)

    def _open_backup_folder(self):
        backup_root = app_dir() / "backup"
        backup_root.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(backup_root))
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def _open_base_folder(self):
        ensure_folders()
        try:
            os.startfile(default_base_dir())
        except Exception as exc:
            messagebox.showerror(APP_NAME, str(exc))

    def _play_complete_sound(self):
        try:
            import winsound
            winsound.MessageBeep(winsound.MB_ICONASTERISK)
        except Exception:
            try:
                self.bell()
            except Exception:
                pass

    def _log(self, message, level=None):
        if level is None:
            lower = str(message).lower()
            if any(word in lower for word in ("실패", "오류", "error")):
                level = "error"
            elif any(word in lower for word in ("경고", "중복", "건너뜀")):
                level = "warning"
            elif any(word in lower for word in ("완료", "성공")):
                level = "success"
            else:
                level = "info"
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{datetime.now():%H:%M:%S}] {message}\n", level)
        self.log_text.see("end")
        self.log_text.configure(state="disabled")


if __name__ == "__main__":
    RavebotApp().mainloop()
