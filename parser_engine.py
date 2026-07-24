import hashlib
import json
import re
import sqlite3
from datetime import date, datetime
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError as exc:  # 실행 파일에서 사용자에게 명확한 안내를 주기 위함
    load_workbook = None
    OPENPYXL_ERROR = exc
else:
    OPENPYXL_ERROR = None


def _text(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _norm(value):
    return re.sub(r"\s+", "", _text(value)).replace("주 소", "주소")


def _date_text(value):
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.isoformat()
    text = _text(value)
    if not text or text in {"-", "X", "x"}:
        return ""
    # 2026.7.20 / 2026-07-20 / 7/20 형태를 가능한 범위에서 정규화
    match = re.search(r"(20\d{2})[.\-/년 ]+(\d{1,2})[.\-/월 ]+(\d{1,2})", text)
    if match:
        y, m, d = map(int, match.groups())
        try:
            return date(y, m, d).isoformat()
        except ValueError:
            return text
    return text


def _file_hash(path):
    digest = hashlib.sha256()
    with path.open("rb") as fp:
        for chunk in iter(lambda: fp.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def init_parser_database(database_path):
    database_path = Path(database_path)
    database_path.parent.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(database_path) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS parsed_files (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                file_hash TEXT NOT NULL UNIQUE,
                file_name TEXT NOT NULL,
                file_path TEXT NOT NULL,
                parsed_at TEXT NOT NULL,
                sheet_count INTEGER NOT NULL DEFAULT 0,
                row_count INTEGER NOT NULL DEFAULT 0,
                status TEXT NOT NULL,
                error_message TEXT
            )
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS stores (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_key TEXT NOT NULL UNIQUE,
                brand TEXT,
                operation_type TEXT,
                division TEXT,
                store_code TEXT,
                store_name TEXT NOT NULL,
                store_type TEXT,
                owner_name TEXT,
                open_date TEXT,
                delivery_date TEXT,
                display_date1 TEXT,
                display_date2 TEXT,
                address TEXT,
                developer_fd TEXT,
                contact TEXT,
                open_manager TEXT,
                source_file TEXT,
                source_path TEXT,
                source_sheet TEXT,
                source_row INTEGER,
                first_seen_at TEXT NOT NULL,
                last_seen_at TEXT NOT NULL,
                raw_json TEXT
            )
        """)
        conn.execute("""
            CREATE TABLE IF NOT EXISTS store_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                store_key TEXT NOT NULL,
                change_type TEXT NOT NULL,
                changed_fields TEXT,
                old_values TEXT,
                new_values TEXT,
                source_file TEXT,
                source_sheet TEXT,
                source_row INTEGER,
                changed_at TEXT NOT NULL
            )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_stores_code ON stores(store_code)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_stores_name ON stores(store_name)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_stores_open_date ON stores(open_date)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_history_store_key ON store_history(store_key)")
        conn.commit()


def _header_map(ws):
    # 실제 양식은 3행과 5행에 헤더가 반복됨. 더 아래 양식 변경에도 대응하도록 1~30행 탐색.
    for row_idx in range(1, min(ws.max_row, 30) + 1):
        values = [ws.cell(row_idx, col).value for col in range(1, min(ws.max_column, 40) + 1)]
        normalized = [_norm(v) for v in values]
        if "점포명" not in normalized or "주소" not in normalized:
            continue
        mapping = {}
        aliases = {
            "operation_type": {"구분"},
            "number": {"No.", "No", "번호"},
            "division": {"부문"},
            "store_code": {"점포코드"},
            "store_name": {"점포명"},
            "store_type": {"타입"},
            "owner_name": {"경영주명"},
            "open_date": {"오픈일", "개점일"},
            "delivery_date": {"택배입고일/담배진열장설치", "택배입고일"},
            "address": {"주소"},
            "developer_fd": {"개발FD"},
            "contact": {"연락처"},
            "open_manager": {"오픈담당/부문운영지원", "오픈담당/부문운영지원팀"},
        }
        for idx, name in enumerate(normalized, start=1):
            for key, names in aliases.items():
                if name in names and key not in mapping:
                    mapping[key] = idx
        # 상품진열 1/2일차는 양식상 주소 바로 앞 두 열로 안정적으로 배치됨.
        if "address" in mapping:
            address_col = mapping["address"]
            if address_col >= 3:
                mapping["display_date1"] = address_col - 2
                mapping["display_date2"] = address_col - 1
        if "store_name" in mapping and "address" in mapping:
            return row_idx, mapping
    return None, None


def _brand_from_workbook(path, ws):
    title = _text(ws.cell(1, 1).value)
    combined = f"{path.name} {title}"
    if "코리아세븐" in combined or "세븐일레븐" in combined:
        return "세븐일레븐"
    if "이마트24" in combined:
        return "이마트24"
    return ""


def _store_key(brand, code, name):
    brand_key = _norm(brand).lower() or "unknown"
    code_key = re.sub(r"\.0$", "", _text(code))
    if code_key:
        return f"{brand_key}|code:{code_key}"
    return f"{brand_key}|name:{_norm(name).lower()}"


def parse_workbook(path):
    if load_workbook is None:
        raise RuntimeError("openpyxl이 설치되어 있지 않습니다. '1_RAVEBOT_실행.bat'를 다시 실행해 주세요.") from OPENPYXL_ERROR
    path = Path(path)
    wb = load_workbook(path, data_only=True, read_only=True)
    records = []
    sheet_results = []
    try:
        for ws in wb.worksheets:
            header_row, mapping = _header_map(ws)
            if not mapping:
                sheet_results.append({"sheet": ws.title, "rows": 0, "skipped": "헤더 없음"})
                continue
            brand = _brand_from_workbook(path, ws)
            blank_run = 0
            sheet_count = 0
            for row_idx in range(header_row + 1, ws.max_row + 1):
                name = _text(ws.cell(row_idx, mapping["store_name"]).value)
                operation = _text(ws.cell(row_idx, mapping.get("operation_type", 1)).value)
                address = _text(ws.cell(row_idx, mapping["address"]).value)
                code = _text(ws.cell(row_idx, mapping.get("store_code", 0)).value) if mapping.get("store_code") else ""
                if not name and not address and not code:
                    blank_run += 1
                    if blank_run >= 30 and sheet_count > 0:
                        break
                    continue
                blank_run = 0
                # 반복 헤더/설명행 제거
                if _norm(name) in {"점포명", ""} or _norm(operation) == "구분":
                    continue
                record = {
                    "brand": brand,
                    "operation_type": operation,
                    "division": _text(ws.cell(row_idx, mapping.get("division", 0)).value) if mapping.get("division") else "",
                    "store_code": re.sub(r"\.0$", "", code),
                    "store_name": name,
                    "store_type": _text(ws.cell(row_idx, mapping.get("store_type", 0)).value) if mapping.get("store_type") else "",
                    "owner_name": _text(ws.cell(row_idx, mapping.get("owner_name", 0)).value) if mapping.get("owner_name") else "",
                    "open_date": _date_text(ws.cell(row_idx, mapping.get("open_date", 0)).value) if mapping.get("open_date") else "",
                    "delivery_date": _date_text(ws.cell(row_idx, mapping.get("delivery_date", 0)).value) if mapping.get("delivery_date") else "",
                    "display_date1": _date_text(ws.cell(row_idx, mapping.get("display_date1", 0)).value) if mapping.get("display_date1") else "",
                    "display_date2": _date_text(ws.cell(row_idx, mapping.get("display_date2", 0)).value) if mapping.get("display_date2") else "",
                    "address": address,
                    "developer_fd": _text(ws.cell(row_idx, mapping.get("developer_fd", 0)).value) if mapping.get("developer_fd") else "",
                    "contact": _text(ws.cell(row_idx, mapping.get("contact", 0)).value) if mapping.get("contact") else "",
                    "open_manager": _text(ws.cell(row_idx, mapping.get("open_manager", 0)).value) if mapping.get("open_manager") else "",
                    "source_file": path.name,
                    "source_path": str(path),
                    "source_sheet": ws.title,
                    "source_row": row_idx,
                }
                record["store_key"] = _store_key(record["brand"], record["store_code"], record["store_name"])
                records.append(record)
                sheet_count += 1
            sheet_results.append({"sheet": ws.title, "rows": sheet_count})
    finally:
        wb.close()
    return records, sheet_results


def _upsert_record(conn, record, now):
    comparable = [
        "brand", "operation_type", "division", "store_code", "store_name", "store_type",
        "owner_name", "open_date", "delivery_date", "display_date1", "display_date2",
        "address", "developer_fd", "contact", "open_manager",
    ]
    existing = conn.execute("SELECT * FROM stores WHERE store_key=?", (record["store_key"],)).fetchone()
    conn.row_factory = sqlite3.Row
    existing = conn.execute("SELECT * FROM stores WHERE store_key=?", (record["store_key"],)).fetchone()
    raw_json = json.dumps(record, ensure_ascii=False, default=str)
    if existing is None:
        conn.execute("""
            INSERT INTO stores (
                store_key, brand, operation_type, division, store_code, store_name, store_type,
                owner_name, open_date, delivery_date, display_date1, display_date2, address,
                developer_fd, contact, open_manager, source_file, source_path, source_sheet,
                source_row, first_seen_at, last_seen_at, raw_json
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            record["store_key"], record["brand"], record["operation_type"], record["division"],
            record["store_code"], record["store_name"], record["store_type"], record["owner_name"],
            record["open_date"], record["delivery_date"], record["display_date1"], record["display_date2"],
            record["address"], record["developer_fd"], record["contact"], record["open_manager"],
            record["source_file"], record["source_path"], record["source_sheet"], record["source_row"],
            now, now, raw_json,
        ))
        conn.execute("""
            INSERT INTO store_history (
                store_key, change_type, changed_fields, old_values, new_values,
                source_file, source_sheet, source_row, changed_at
            ) VALUES (?, 'NEW', ?, ?, ?, ?, ?, ?, ?)
        """, (
            record["store_key"], json.dumps(comparable, ensure_ascii=False), "{}",
            json.dumps({k: record.get(k, "") for k in comparable}, ensure_ascii=False),
            record["source_file"], record["source_sheet"], record["source_row"], now,
        ))
        return "new"

    changes = {}
    old_values = {}
    for key in comparable:
        old = _text(existing[key])
        new = _text(record.get(key, ""))
        if old != new:
            changes[key] = new
            old_values[key] = old
    if changes:
        conn.execute("""
            UPDATE stores SET
                brand=?, operation_type=?, division=?, store_code=?, store_name=?, store_type=?,
                owner_name=?, open_date=?, delivery_date=?, display_date1=?, display_date2=?, address=?,
                developer_fd=?, contact=?, open_manager=?, source_file=?, source_path=?, source_sheet=?,
                source_row=?, last_seen_at=?, raw_json=?
            WHERE store_key=?
        """, (
            record["brand"], record["operation_type"], record["division"], record["store_code"],
            record["store_name"], record["store_type"], record["owner_name"], record["open_date"],
            record["delivery_date"], record["display_date1"], record["display_date2"], record["address"],
            record["developer_fd"], record["contact"], record["open_manager"], record["source_file"],
            record["source_path"], record["source_sheet"], record["source_row"], now, raw_json,
            record["store_key"],
        ))
        conn.execute("""
            INSERT INTO store_history (
                store_key, change_type, changed_fields, old_values, new_values,
                source_file, source_sheet, source_row, changed_at
            ) VALUES (?, 'UPDATE', ?, ?, ?, ?, ?, ?, ?)
        """, (
            record["store_key"], json.dumps(list(changes), ensure_ascii=False),
            json.dumps(old_values, ensure_ascii=False), json.dumps(changes, ensure_ascii=False),
            record["source_file"], record["source_sheet"], record["source_row"], now,
        ))
        return "updated"

    conn.execute("""
        UPDATE stores SET source_file=?, source_path=?, source_sheet=?, source_row=?, last_seen_at=?, raw_json=?
        WHERE store_key=?
    """, (
        record["source_file"], record["source_path"], record["source_sheet"], record["source_row"],
        now, raw_json, record["store_key"],
    ))
    return "unchanged"


def analyze_excel_files(database_path, roots, log_callback=lambda _message: None):
    init_parser_database(database_path)
    candidates = []
    for root in roots:
        root = Path(root)
        if not root.exists():
            continue
        if root.is_file() and root.suffix.lower() == ".xlsx":
            candidates.append(root)
        elif root.is_dir():
            candidates.extend(p for p in root.rglob("*.xlsx") if not p.name.startswith("~$"))
    # 같은 경로 중복 제거, 최근 수정 파일부터 처리
    candidates = sorted(set(candidates), key=lambda p: p.stat().st_mtime)
    stats = {
        "files_found": len(candidates), "files_parsed": 0, "files_skipped": 0,
        "files_failed": 0, "rows": 0, "new": 0, "updated": 0, "unchanged": 0,
        "errors": [],
    }
    with sqlite3.connect(database_path) as conn:
        conn.row_factory = sqlite3.Row
        for path in candidates:
            try:
                digest = _file_hash(path)
                if conn.execute("SELECT 1 FROM parsed_files WHERE file_hash=? AND status='SUCCESS'", (digest,)).fetchone():
                    stats["files_skipped"] += 1
                    continue
                log_callback(f"엑셀 분석: {path.name}")
                records, sheets = parse_workbook(path)
                now = datetime.now().isoformat(timespec="seconds")
                for record in records:
                    outcome = _upsert_record(conn, record, now)
                    stats[outcome] += 1
                conn.execute("""
                    INSERT INTO parsed_files (
                        file_hash, file_name, file_path, parsed_at, sheet_count, row_count, status, error_message
                    ) VALUES (?, ?, ?, ?, ?, ?, 'SUCCESS', NULL)
                    ON CONFLICT(file_hash) DO UPDATE SET
                        file_name=excluded.file_name, file_path=excluded.file_path, parsed_at=excluded.parsed_at,
                        sheet_count=excluded.sheet_count, row_count=excluded.row_count,
                        status='SUCCESS', error_message=NULL
                """, (digest, path.name, str(path), now, len(sheets), len(records)))
                conn.commit()
                stats["files_parsed"] += 1
                stats["rows"] += len(records)
                log_callback(f"분석 완료: {path.name} · 점포 {len(records)}건")
            except Exception as exc:
                stats["files_failed"] += 1
                message = f"{path.name}: {exc}"
                stats["errors"].append(message)
                log_callback(f"분석 실패: {message}")
                try:
                    digest = _file_hash(path)
                    now = datetime.now().isoformat(timespec="seconds")
                    conn.execute("""
                        INSERT INTO parsed_files (
                            file_hash, file_name, file_path, parsed_at, sheet_count, row_count, status, error_message
                        ) VALUES (?, ?, ?, ?, 0, 0, 'FAILED', ?)
                        ON CONFLICT(file_hash) DO UPDATE SET
                            file_name=excluded.file_name, file_path=excluded.file_path, parsed_at=excluded.parsed_at,
                            status='FAILED', error_message=excluded.error_message
                    """, (digest, path.name, str(path), now, str(exc)))
                    conn.commit()
                except Exception:
                    pass
    return stats
