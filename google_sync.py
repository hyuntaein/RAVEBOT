import json
import re
import sqlite3
from datetime import datetime
from calendar import monthrange
from pathlib import Path

HEADERS = [
    "상태", "브랜드", "구분", "부문", "점포코드", "점포명", "타입", "경영주명",
    "오픈일", "택배입고일", "상품진열1일차", "상품진열2일차", "주소", "개발FD",
    "연락처", "오픈담당", "최종확인일", "점포키",
]
DB_FIELDS = [
    "brand", "operation_type", "division", "store_code", "store_name", "store_type",
    "owner_name", "open_date", "delivery_date", "display_date1", "display_date2", "address",
    "developer_fd", "contact", "open_manager", "last_seen_at", "store_key",
]


def default_settings():
    return {
        "google_sheet_id": "",
        "service_account_file": "service_account.json",
        "regions": [],
        "worksheet_name": "개점현황",
        "history_worksheet_name": "변경내역",
        "test_run": True,
        "current_month_only": True,
        "auto_backup": True,
    }


def load_settings(path):
    path = Path(path)
    settings = default_settings()
    if path.exists():
        try:
            loaded = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                settings.update(loaded)
        except Exception:
            pass
    if not isinstance(settings.get("regions"), list):
        settings["regions"] = []
    return settings


def save_settings(path, settings):
    path = Path(path)
    path.write_text(json.dumps(settings, ensure_ascii=False, indent=2), encoding="utf-8")


def extract_sheet_id(value):
    """구글시트 URL 또는 ID에서 실제 스프레드시트 ID만 추출합니다."""
    text = str(value or "").strip().strip('"').strip("'")
    if not text:
        return ""
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", text)
    if match:
        return match.group(1)
    # 주소창에서 /edit 이하만 빠진 조각이 들어온 경우도 방어
    text = text.split("/edit", 1)[0].split("?", 1)[0].split("#", 1)[0].strip("/ ")
    # 순수 ID 외 문자가 섞였으면 마지막으로 보이는 ID 후보를 사용
    candidates = re.findall(r"[a-zA-Z0-9_-]{20,}", text)
    return candidates[-1] if candidates else text


def resolve_service_account_path(configured_path, base_dir):
    """서비스 계정 JSON을 실행 폴더 중심으로 안전하게 찾습니다."""
    configured = Path(str(configured_path or "service_account.json").strip())
    candidates = []
    if configured.is_absolute():
        candidates.append(configured)
    else:
        candidates.extend([
            Path(base_dir) / configured,
            Path.cwd() / configured,
        ])

    # Windows에서 확장자가 숨겨진 상태로 이름을 바꾸면 .json.json이 되는 경우 대응
    for candidate in list(candidates):
        if candidate.suffix.lower() == ".json":
            candidates.append(Path(str(candidate) + ".json"))

    # 같은 폴더의 서비스 계정 형태 JSON도 후보로 추가
    for folder in {Path(base_dir), Path.cwd()}:
        if folder.exists():
            candidates.extend(sorted(folder.glob("service_account*.json")))
            candidates.extend(sorted(folder.glob("ravebic-app-*.json")))

    seen = set()
    for candidate in candidates:
        try:
            resolved = candidate.expanduser().resolve()
        except Exception:
            resolved = candidate.expanduser()
        key = str(resolved).lower()
        if key in seen:
            continue
        seen.add(key)
        if resolved.is_file():
            return resolved

    searched = "\n".join(f"- {c}" for c in candidates[:10])
    raise RuntimeError(
        "서비스 계정 JSON 파일을 찾지 못했습니다.\n\n"
        "설정에서 [찾아보기]로 파일을 직접 선택해 주세요.\n\n"
        f"확인한 위치:\n{searched}"
    )


def _norm(value):
    return re.sub(r"\s+", "", str(value or "")).lower()


def _region_match(row, regions):
    cleaned = [_norm(x) for x in regions if _norm(x)]
    if not cleaned:
        return True
    haystack = _norm(" ".join([row.get("division", ""), row.get("address", ""), row.get("store_name", "")]))
    return any(region in haystack for region in cleaned)


def _parse_date(value):
    text = str(value or "").strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d", "%Y%m%d", "%y-%m-%d", "%y.%m.%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    match = re.search(r"(20\d{2})\D*(\d{1,2})\D*(\d{1,2})", text)
    if match:
        try:
            return datetime(int(match.group(1)), int(match.group(2)), int(match.group(3))).date()
        except ValueError:
            return None
    return None


def _is_current_month(value, now=None):
    now = now or datetime.now()
    parsed = _parse_date(value)
    return bool(parsed and parsed.year == now.year and parsed.month == now.month)


def _filter_current_month(rows, settings):
    if not settings.get("current_month_only", True):
        return rows
    return [row for row in rows if _is_current_month(row.get("open_date", ""))]


def _safe_sheet_title(title):
    title = re.sub(r"[\\/*?:\[\]]", "_", str(title or "Sheet"))
    return title[:31] or "Sheet"


def _write_backup_xlsx(spreadsheet, settings, base_dir, log_callback=lambda _m: None):
    """업로드 직전 두 탭을 로컬 XLSX 한 파일로 백업합니다."""
    try:
        from openpyxl import Workbook
    except ImportError as exc:
        raise RuntimeError("백업 생성에 필요한 openpyxl이 없습니다. RUN_RAVEBOT.bat를 다시 실행해 주세요.") from exc

    now = datetime.now()
    backup_dir = Path(base_dir) / "backup" / now.strftime("%Y-%m")
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = now.strftime("%Y%m%d_%H%M%S")
    backup_path = backup_dir / f"RAVEBOT_구글시트백업_{stamp}.xlsx"

    workbook = Workbook()
    workbook.remove(workbook.active)
    for title in (
        settings.get("worksheet_name", "개점현황"),
        settings.get("history_worksheet_name", "변경내역"),
    ):
        source = _worksheet(spreadsheet, title)
        target = workbook.create_sheet(_safe_sheet_title(title))
        values = source.get_all_values()
        if not values:
            target.append([])
        else:
            for row in values:
                target.append(row)
        target.freeze_panes = "A2"
    workbook.save(backup_path)
    log_callback(f"구글시트 백업 완료: {backup_path}")
    return str(backup_path)


def read_filtered_stores(database_path, regions):
    with sqlite3.connect(database_path) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute("""
            SELECT brand, operation_type, division, store_code, store_name, store_type,
                   owner_name, open_date, delivery_date, display_date1, display_date2, address,
                   developer_fd, contact, open_manager, last_seen_at, store_key
            FROM stores
            ORDER BY open_date, division, store_name
        """).fetchall()
    result = [dict(row) for row in rows]
    return [row for row in result if _region_match(row, regions)]


def _row_values(row, status):
    return [status] + [str(row.get(field, "") or "") for field in DB_FIELDS]


def build_preview(database_path, settings, existing_by_key=None):
    rows = read_filtered_stores(database_path, settings.get("regions", []))
    rows = _filter_current_month(rows, settings)
    existing_by_key = existing_by_key or {}
    stats = {
        "total": len(rows), "new": 0, "updated": 0, "unchanged": 0,
        "rows": [], "details": [],
    }
    compare_indexes = range(1, len(HEADERS) - 2)
    for row in rows:
        key = row.get("store_key", "")
        candidate = _row_values(row, "")
        old = existing_by_key.get(key)
        changed_fields = []
        if not old:
            status = "신규"
            stats["new"] += 1
            changed_fields.append({"field": "신규 등록", "old": "", "new": "신규 점포"})
        else:
            old_padded = list(old) + [""] * max(0, len(HEADERS) - len(old))
            for i in compare_indexes:
                old_value = str(old_padded[i] or "")
                new_value = str(candidate[i] or "")
                if old_value != new_value:
                    changed_fields.append({"field": HEADERS[i], "old": old_value, "new": new_value})
            if changed_fields:
                status = "변경"
                stats["updated"] += 1
            else:
                status = "유지"
                stats["unchanged"] += 1
        candidate[0] = status
        stats["rows"].append(candidate)
        if status in {"신규", "변경"}:
            stats["details"].append({
                "status": status,
                "store_code": str(row.get("store_code", "") or ""),
                "store_name": str(row.get("store_name", "") or ""),
                "brand": str(row.get("brand", "") or ""),
                "open_date": str(row.get("open_date", "") or ""),
                "store_key": str(key or ""),
                "changes": changed_fields,
            })
    return stats


def _client(service_account_path):
    try:
        import gspread
        from google.oauth2.service_account import Credentials
    except ImportError as exc:
        raise RuntimeError("구글시트 기능에 필요한 gspread/google-auth가 없습니다. RUN_RAVEBOT.bat를 다시 실행해 주세요.") from exc
    service_account_path = Path(service_account_path)
    if not service_account_path.exists():
        raise RuntimeError(f"서비스 계정 키 파일을 찾을 수 없습니다: {service_account_path}")
    try:
        info = json.loads(service_account_path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise RuntimeError(f"서비스 계정 JSON을 읽을 수 없습니다: {service_account_path.name}\n{type(exc).__name__}: {exc}") from exc
    required = ["client_email", "private_key", "token_uri"]
    missing = [key for key in required if not info.get(key)]
    if missing:
        raise RuntimeError("서비스 계정 JSON 필수 항목이 없습니다: " + ", ".join(missing))
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    try:
        credentials = Credentials.from_service_account_info(info, scopes=scopes)
        return gspread.authorize(credentials)
    except Exception as exc:
        raise RuntimeError(
            "구글 서비스 계정 인증에 실패했습니다.\n"
            f"서비스 계정: {info.get('client_email', '')}\n"
            f"원본 오류: {type(exc).__name__}: {str(exc) or repr(exc)}"
        ) from exc


def _worksheet(spreadsheet, title, rows=1000, cols=20):
    """기존 탭을 찾고, 실제로 탭이 없을 때만 새로 만듭니다."""
    try:
        from gspread.exceptions import WorksheetNotFound
        return spreadsheet.worksheet(title)
    except WorksheetNotFound:
        return spreadsheet.add_worksheet(title=title, rows=rows, cols=cols)


def fetch_existing(settings, base_dir):
    sheet_id = extract_sheet_id(settings.get("google_sheet_id", ""))
    if not sheet_id:
        raise RuntimeError("구글시트 ID 또는 URL을 입력하세요.")
    credential = resolve_service_account_path(
        settings.get("service_account_file", "service_account.json"), base_dir
    )
    client = _client(credential)
    try:
        spreadsheet = client.open_by_key(sheet_id)
    except BaseException as exc:
        message = str(exc) or repr(exc)
        detail = f"{type(exc).__name__}: {message}"
        low = detail.lower()
        if "api has not been used" in low or "access_not_configured" in low or "disabled" in low:
            guide = "Google Cloud에서 Google Sheets API와 Google Drive API를 사용 설정해야 합니다."
        elif "403" in low or "permission" in low or "forbidden" in low:
            guide = "현재 JSON의 client_email을 해당 구글시트에 편집자로 공유했는지 확인하세요."
        elif "404" in low or "not found" in low:
            guide = "시트 ID가 맞는지 확인하세요. 현재 브라우저의 구글시트 URL 전체를 다시 붙여넣으세요."
        else:
            guide = "인터넷 연결, 시트 ID, 서비스 계정 공유 권한을 확인하세요."
        raise RuntimeError(
            "구글시트를 열지 못했습니다.\n\n"
            f"정리된 시트 ID: {sheet_id}\n"
            f"서비스 계정 JSON: {credential.name}\n"
            f"원본 오류: {detail}\n\n"
            f"조치: {guide}"
        ) from exc
    ws = _worksheet(spreadsheet, settings.get("worksheet_name", "개점현황"), cols=len(HEADERS))
    values = ws.get_all_values()
    existing = {}
    if values:
        header = values[0]
        try:
            key_idx = header.index("점포키")
        except ValueError:
            key_idx = len(HEADERS) - 1
        for row in values[1:]:
            if key_idx < len(row) and row[key_idx]:
                existing[row[key_idx]] = row
    return client, spreadsheet, ws, existing


def preview_sync(database_path, settings, base_dir):
    _, _, _, existing = fetch_existing(settings, base_dir)
    return build_preview(database_path, settings, existing)


def apply_sync(database_path, settings, base_dir, log_callback=lambda _m: None):
    _, spreadsheet, ws, existing = fetch_existing(settings, base_dir)
    preview = build_preview(database_path, settings, existing)

    backup_path = ""
    if settings.get("auto_backup", True):
        backup_path = _write_backup_xlsx(spreadsheet, settings, base_dir, log_callback)

    # 이번 달만 반영할 때는 기존의 다른 달 자료를 보존하고, 이번 달 대상 점포만 교체합니다.
    existing_values = ws.get_all_values()
    old_header = existing_values[0] if existing_values else HEADERS
    try:
        key_idx = old_header.index("점포키")
    except ValueError:
        key_idx = len(HEADERS) - 1

    current_keys = {str(row[17] or "") for row in preview["rows"] if len(row) > 17 and row[17]}
    preserved_rows = []
    if settings.get("current_month_only", True):
        for old_row in existing_values[1:]:
            old_key = old_row[key_idx] if key_idx < len(old_row) else ""
            if old_key not in current_keys:
                preserved_rows.append(list(old_row) + [""] * max(0, len(HEADERS) - len(old_row)))
                preserved_rows[-1] = preserved_rows[-1][:len(HEADERS)]

    output_rows = preserved_rows + preview["rows"] if settings.get("current_month_only", True) else preview["rows"]
    values = [HEADERS] + output_rows

    # 데이터 쓰기는 한 번의 update로 처리하여 분당 쓰기 제한을 피합니다.
    ws.clear()
    ws.update(values=values, range_name=f"A1:R{max(1, len(values))}", value_input_option="USER_ENTERED")
    ws.freeze(rows=1)

    # 서식도 batch_format 한 번으로 묶습니다.
    formats = [
        {"range": "A1:R1", "format": {"textFormat": {"bold": True}, "backgroundColor": {"red": 0.85, "green": 0.9, "blue": 0.95}}},
        {"range": "A2:A", "format": {"horizontalAlignment": "CENTER"}},
    ]
    new_rows = []
    changed_rows = []
    unchanged_rows = []
    first_new_row = 2 + len(preserved_rows)
    for offset, row in enumerate(preview["rows"]):
        row_no = first_new_row + offset
        if row[0] == "신규":
            new_rows.append(row_no)
        elif row[0] == "변경":
            changed_rows.append(row_no)
        else:
            unchanged_rows.append(row_no)
    for row_no in new_rows:
        formats.append({"range": f"A{row_no}", "format": {"backgroundColor": {"red": 0.82, "green": 0.94, "blue": 0.82}, "textFormat": {"bold": True}}})
    for row_no in changed_rows:
        formats.append({"range": f"A{row_no}", "format": {"backgroundColor": {"red": 1.0, "green": 0.93, "blue": 0.65}, "textFormat": {"bold": True}}})
    for row_no in unchanged_rows:
        formats.append({"range": f"A{row_no}", "format": {"backgroundColor": {"red": 0.95, "green": 0.95, "blue": 0.95}}})
    if hasattr(ws, "batch_format"):
        ws.batch_format(formats)
    else:
        # 구버전 gspread에서도 행별 호출은 하지 않고 최소 서식만 적용합니다.
        ws.format("A1:R1", formats[0]["format"])
        ws.format("A2:A", formats[1]["format"])

    history_title = settings.get("history_worksheet_name", "변경내역")
    history_ws = _worksheet(spreadsheet, history_title, cols=8)
    if not history_ws.get_all_values():
        history_ws.update(
            values=[["동기화일시", "상태", "점포코드", "점포명", "오픈일", "주소", "점포키", "비고"]],
            range_name="A1:H1",
        )
        history_ws.freeze(rows=1)
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    history_rows = []
    for row in preview["rows"]:
        if row[0] in {"신규", "변경"}:
            history_rows.append([timestamp, row[0], row[4], row[5], row[8], row[12], row[17], "자동 동기화"])
    if history_rows:
        history_ws.append_rows(history_rows, value_input_option="USER_ENTERED")

    preview["backup_path"] = backup_path
    preview["preserved"] = len(preserved_rows)
    mode = "이번 달만" if settings.get("current_month_only", True) else "전체"
    log_callback(
        f"구글시트 반영 완료({mode}): 대상 {preview['total']} / 신규 {preview['new']} / "
        f"변경 {preview['updated']} / 유지 {preview['unchanged']} / 기존 보존 {len(preserved_rows)}"
    )
    return preview


def test_connection(settings, base_dir):
    """JSON, 스프레드시트, 두 워크시트 접근 여부를 검사합니다."""
    client, spreadsheet, ws, _ = fetch_existing(settings, base_dir)
    history_ws = _worksheet(
        spreadsheet, settings.get("history_worksheet_name", "변경내역"), cols=8
    )
    credential = resolve_service_account_path(
        settings.get("service_account_file", "service_account.json"), base_dir
    )
    try:
        info = json.loads(Path(credential).read_text(encoding="utf-8"))
        service_email = info.get("client_email", "")
    except Exception:
        service_email = ""
    return {
        "credential": str(credential),
        "service_email": service_email,
        "spreadsheet_title": spreadsheet.title,
        "worksheet": ws.title,
        "history_worksheet": history_ws.title,
    }
