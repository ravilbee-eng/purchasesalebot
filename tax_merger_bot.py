import os
import re
import json
import html as html_lib
import asyncio
import shutil
import zipfile
import tempfile
import threading
import logging
from datetime import datetime, timedelta, timezone
from io import BytesIO
from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# Enable logging in Local UTC+7 (+07:00) before importing flowchart_pdf so font logs appear
LOCAL_TZ = timezone(timedelta(hours=7))
logging.Formatter.converter = lambda *args: datetime.now(LOCAL_TZ).timetuple()
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s", level=logging.INFO
)
logger = logging.getLogger(__name__)

from flowchart_pdf import (
    _extract_company_name,
    build_fake_match_set,
    extract_purchase_sale_summary,
    generate_flowchart_pdf,
    normalize_tin_9,
)

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, BotCommand, MenuButtonCommands
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    ContextTypes,
    filters,
)

# --- YOUR TELEGRAM BOT TOKEN ---
BOT_TOKEN = os.environ["BOT_TOKEN"]

# --- ACCESS CONTROL & PERSISTENCE ---


def _parse_id_set(raw: str | None) -> set[int]:
    ids: set[int] = set()
    if not raw:
        return ids
    for token in re.split(r"[\s,;]+", raw.strip()):
        if not token:
            continue
        try:
            ids.add(int(token))
        except ValueError:
            logger.warning("Ignoring non-numeric user ID in env config: %r", token)
    return ids


ADMIN_USER_IDS: set[int] = (
    _parse_id_set(os.environ.get("ADMIN_USER_ID"))
    | _parse_id_set(os.environ.get("ADMIN_USER_IDS"))
)
ALLOWED_ENV_USER_IDS: set[int] = _parse_id_set(os.environ.get("ALLOWED_USER_IDS"))


def _resolve_approved_users_file() -> Path:
    explicit = os.environ.get("APPROVED_USERS_PATH", "").strip()
    if explicit:
        return Path(explicit)
    volume_dir = (
        os.environ.get("RAILWAY_VOLUME_MOUNT_PATH", "").strip()
        or os.environ.get("DATA_DIR", "").strip()
    )
    if volume_dir:
        return Path(volume_dir) / "approved_users.json"
    return Path(__file__).resolve().parent / "approved_users.json"


APPROVED_USERS_FILE: Path = _resolve_approved_users_file()
_ACCESS_LOCK = threading.Lock()

if not ADMIN_USER_IDS:
    logger.warning(
        "ADMIN_USER_ID / ADMIN_USER_IDS is not set; unknown users cannot be forwarded for approval."
    )
logger.info(
    "Access control initialized | admins=%s | pre_allowed=%s | store=%s",
    sorted(ADMIN_USER_IDS),
    sorted(ALLOWED_ENV_USER_IDS),
    APPROVED_USERS_FILE,
)


def _empty_access_store() -> dict:
    return {"approved": {}, "denied": {}, "pending": {}}


def _load_access_store() -> dict:
    if not APPROVED_USERS_FILE.exists():
        return _empty_access_store()
    try:
        raw = json.loads(APPROVED_USERS_FILE.read_text(encoding="utf-8"))
    except Exception as exc:
        logger.warning("Failed to read %s (%s); using empty store.", APPROVED_USERS_FILE, exc)
        return _empty_access_store()

    # Support legacy plain-list format [123, 456] as well as structured dict
    if isinstance(raw, list):
        store = _empty_access_store()
        for item in raw:
            try:
                uid = int(item)
                store["approved"][str(uid)] = {"user_id": uid}
            except (TypeError, ValueError):
                continue
        return store

    if not isinstance(raw, dict):
        return _empty_access_store()

    store = _empty_access_store()
    for section in ("approved", "denied", "pending"):
        val = raw.get(section)
        if isinstance(val, dict):
            store[section] = dict(val)
        elif isinstance(val, list):
            for item in val:
                try:
                    uid = int(item)
                    store[section][str(uid)] = {"user_id": uid}
                except (TypeError, ValueError):
                    continue
    return store


def _save_access_store(store: dict) -> None:
    APPROVED_USERS_FILE.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(store, indent=2, ensure_ascii=False)
    fd, tmp_path = tempfile.mkstemp(
        prefix="approved_users_", suffix=".tmp", dir=str(APPROVED_USERS_FILE.parent)
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(payload)
        os.replace(tmp_path, APPROVED_USERS_FILE)
    except Exception:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        raise


FEATURE_PERMISSIONS: tuple[tuple[str, str, str], ...] = (
    ("merge", "🚀 Merge Excel", "Combine queued Excel files into Merged_Tax_Report.xlsx (/merge)"),
    ("flowchart", "📊 Flowchart PDF", "Generate Purchase & Sale Flowchart PDF (/flowchart)"),
    ("buffer", "🔴 Buffer List", "Upload Buffer/Fake list & highlight/configure Top N suppliers"),
    ("summary", "📑 Summary Tabs", "Include Summary_Purchase & Summary_Sale pivot tabs in Merge"),
)
DEFAULT_USER_PERMISSIONS: dict[str, bool] = {key: True for key, _, _ in FEATURE_PERMISSIONS}
FEATURE_LABELS: dict[str, str] = {key: label for key, label, _ in FEATURE_PERMISSIONS}


def _normalize_permissions(raw_perms: dict | None) -> dict[str, bool]:
    """Normalize a permission mapping, defaulting missing keys to True for backward compatibility."""
    if not isinstance(raw_perms, dict):
        return dict(DEFAULT_USER_PERMISSIONS)
    return {key: bool(raw_perms.get(key, True)) for key, _, _ in FEATURE_PERMISSIONS}


def is_admin(user_id: int | None) -> bool:
    return user_id is not None and user_id in ADMIN_USER_IDS


def is_authorized_user(user_id: int | None) -> bool:
    if user_id is None:
        return False
    if user_id in ADMIN_USER_IDS or user_id in ALLOWED_ENV_USER_IDS:
        return True
    with _ACCESS_LOCK:
        store = _load_access_store()
        return str(user_id) in store["approved"]


def get_user_permissions(user_id: int | None) -> dict[str, bool]:
    if user_id is None:
        return {key: False for key, _, _ in FEATURE_PERMISSIONS}
    if user_id in ADMIN_USER_IDS or user_id in ALLOWED_ENV_USER_IDS:
        return dict(DEFAULT_USER_PERMISSIONS)
    with _ACCESS_LOCK:
        store = _load_access_store()
        entry = store["approved"].get(str(user_id))
        if not entry:
            return {key: False for key, _, _ in FEATURE_PERMISSIONS}
        return _normalize_permissions(entry.get("permissions"))


def has_permission(user_id: int | None, feature: str) -> bool:
    if feature not in DEFAULT_USER_PERMISSIONS:
        return is_authorized_user(user_id)
    return bool(get_user_permissions(user_id).get(feature, False))


def get_approved_user_entry(user_id: int) -> dict | None:
    with _ACCESS_LOCK:
        store = _load_access_store()
        entry = store["approved"].get(str(user_id))
        if not entry:
            return None
        result = dict(entry)
        result["permissions"] = _normalize_permissions(entry.get("permissions"))
        return result


def set_user_permission(
    user_id: int, feature: str, enabled: bool, admin_id: int
) -> dict | None:
    if feature not in DEFAULT_USER_PERMISSIONS:
        return None
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
    key = str(user_id)
    with _ACCESS_LOCK:
        store = _load_access_store()
        entry = store["approved"].get(key)
        if not entry:
            return None
        perms = _normalize_permissions(entry.get("permissions"))
        perms[feature] = bool(enabled)
        entry["permissions"] = perms
        entry["permissions_updated_at"] = now_str
        entry["permissions_updated_by"] = admin_id
        store["approved"][key] = entry
        _save_access_store(store)
        return dict(entry)


def toggle_user_permission(
    user_id: int, feature: str, admin_id: int
) -> tuple[dict | None, bool]:
    if feature not in DEFAULT_USER_PERMISSIONS:
        return None, False
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
    key = str(user_id)
    with _ACCESS_LOCK:
        store = _load_access_store()
        entry = store["approved"].get(key)
        if not entry:
            return None, False
        perms = _normalize_permissions(entry.get("permissions"))
        new_val = not perms.get(feature, True)
        perms[feature] = new_val
        entry["permissions"] = perms
        entry["permissions_updated_at"] = now_str
        entry["permissions_updated_by"] = admin_id
        store["approved"][key] = entry
        _save_access_store(store)
        return dict(entry), new_val


def set_all_user_permissions(
    user_id: int, enabled: bool, admin_id: int
) -> dict | None:
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
    key = str(user_id)
    with _ACCESS_LOCK:
        store = _load_access_store()
        entry = store["approved"].get(key)
        if not entry:
            return None
        entry["permissions"] = {key_name: bool(enabled) for key_name, _, _ in FEATURE_PERMISSIONS}
        entry["permissions_updated_at"] = now_str
        entry["permissions_updated_by"] = admin_id
        store["approved"][key] = entry
        _save_access_store(store)
        return dict(entry)


def get_user_access_status(user_id: int) -> str:
    if is_admin(user_id):
        return "admin"
    if user_id in ALLOWED_ENV_USER_IDS:
        return "approved"
    with _ACCESS_LOCK:
        store = _load_access_store()
        key = str(user_id)
        if key in store["approved"]:
            return "approved"
        if key in store["denied"]:
            return "denied"
        if key in store["pending"]:
            return "pending"
    return "unknown"


def _user_meta(user) -> dict:
    full_name = " ".join(p for p in (getattr(user, "first_name", "") or "", getattr(user, "last_name", "") or "") if p).strip()
    return {
        "user_id": user.id,
        "username": getattr(user, "username", "") or "",
        "full_name": full_name or getattr(user, "full_name", "") or f"User {user.id}",
    }


def record_pending_request(user) -> tuple[bool, dict]:
    key = str(user.id)
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
    meta = _user_meta(user)
    meta["requested_at"] = now_str
    with _ACCESS_LOCK:
        store = _load_access_store()
        if key in store["pending"]:
            return False, store["pending"][key]
        store["pending"][key] = meta
        _save_access_store(store)
        return True, meta


def clear_pending_request(user_id: int) -> None:
    key = str(user_id)
    with _ACCESS_LOCK:
        store = _load_access_store()
        if key in store["pending"]:
            store["pending"].pop(key, None)
            _save_access_store(store)


def approve_user(user_id: int, admin_id: int) -> dict:
    key = str(user_id)
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
    with _ACCESS_LOCK:
        store = _load_access_store()
        existing = store["pending"].pop(key, None) or store["denied"].pop(key, None) or store["approved"].get(key) or {}
        entry = {
            "user_id": user_id,
            "username": existing.get("username", ""),
            "full_name": existing.get("full_name", f"User {user_id}"),
            "approved_at": now_str,
            "approved_by": admin_id,
            "permissions": _normalize_permissions(existing.get("permissions")),
        }
        store["approved"][key] = entry
        _save_access_store(store)
        return entry


def deny_user(user_id: int, admin_id: int) -> dict:
    key = str(user_id)
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
    with _ACCESS_LOCK:
        store = _load_access_store()
        existing = store["pending"].pop(key, None) or store["approved"].pop(key, None) or store["denied"].get(key) or {}
        entry = {
            "user_id": user_id,
            "username": existing.get("username", ""),
            "full_name": existing.get("full_name", f"User {user_id}"),
            "denied_at": now_str,
            "denied_by": admin_id,
        }
        store["denied"][key] = entry
        _save_access_store(store)
        return entry


def revoke_user(user_id: int, admin_id: int) -> dict:
    key = str(user_id)
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")
    with _ACCESS_LOCK:
        store = _load_access_store()
        existing = store["approved"].pop(key, None) or store["pending"].pop(key, None) or {}
        entry = {
            "user_id": user_id,
            "username": existing.get("username", ""),
            "full_name": existing.get("full_name", f"User {user_id}"),
            "revoked_at": now_str,
            "revoked_by": admin_id,
        }
        _save_access_store(store)
        return entry


EXCEL_EXTENSIONS = (".xls", ".xlsx", ".xlsm")

# --- EXCEL HEADERS ---
PUR_HEADERS = [
    "No", "Date", "Invoice#", "Type", "TIN/BIN", "Supplier Name",
    "Total Amount", "Taxable Amount", "Non-Taxable Purchase",
    "VAT 0%", "VAT 10% (Local Purchase)", "Import 10%", "Non-Creditable",
    "Local Purchase (State)", "Import 10% (State)", "Description",
    "Status", "Year", "Month", "Taxable/Non-Taxable Purchase"
]

SALE_HEADERS = [
    "No", "Date", "Invoice#", "Notice of Credit", "Type", "TIN/BIN",
    "Customer Name", "Total Amount", "Taxable Amount", "Non-Taxable Sale",
    "VAT 0%", "VAT 10% (Local Sale)", "VAT Export", "VAT (State)",
    "VAT (Treasury)", "PLT", "Excise Tax (Product)", "Excise Tax (Service)",
    "Accommodation Tax", "PPT Rate", "Remark", "Description",
    "Status", "Year", "Month", "Taxable/Non-Taxable Sale"
]


def clean_title(raw_title: str) -> str:
    if not raw_title or not isinstance(raw_title, str):
        return ""
    space_idx = raw_title.find(" ")
    dash_idx = raw_title.find("-")
    if space_idx != -1 and dash_idx != -1 and len(raw_title) > (dash_idx + 5):
        left_part = raw_title[: space_idx + 1]
        right_part = raw_title[dash_idx + 5:]
        return f"{left_part}{right_part}".strip()
    return raw_title.strip()


def extract_pivot_metadata(df: pd.DataFrame, sheet_type: str) -> dict:
    """
    Extracts sorted unique years and unique (Entity Name, TIN/BIN) pairs
    sorted by total amount descending, matching the PivotTable layout.
    """
    dates = pd.to_datetime(df.iloc[:, 1], dayfirst=True, format="mixed", errors="coerce")
    years = sorted(dates.dropna().dt.year.astype(int).unique().tolist())

    if sheet_type == "PURCHASE":
        tin_col, name_col = 4, 5
        amt_series = (
            pd.to_numeric(df.iloc[:, 7], errors="coerce").fillna(0)
            +pd.to_numeric(df.iloc[:, 8], errors="coerce").fillna(0)
        )
    else:
        tin_col, name_col = 5, 6
        amt_series = (
            pd.to_numeric(df.iloc[:, 8], errors="coerce").fillna(0)
            +pd.to_numeric(df.iloc[:, 9], errors="coerce").fillna(0)
        )

    temp = pd.DataFrame({
        "name": df.iloc[:, name_col].fillna("").astype(str).str.strip(),
        "tin": df.iloc[:, tin_col].fillna("").astype(str).str.strip(),
        "amt": amt_series,
    })

    temp = temp[(temp["name"] != "") | (temp["tin"] != "")].copy()
    if temp.empty or not years:
        return {"years": [], "entities": []}

    # Group case-insensitively to match Excel SUMIFS (which is case-insensitive, e.g. GC000001 vs Gc000001)
    temp["name_key"] = temp["name"].str.upper()
    temp["tin_key"] = temp["tin"].str.upper()

    grouped = (
        temp.groupby(["name_key", "tin_key"], as_index=False)
        .agg(amt=("amt", "sum"), name=("name", "first"), tin=("tin", "first"))
    )
    name_totals = grouped.groupby("name_key")["amt"].transform("sum")
    grouped["name_total"] = name_totals

    grouped = grouped.sort_values(
        by=["name_total", "name_key", "amt", "tin_key"],
        ascending=[False, True, False, True],
    )

    entities = list(zip(grouped["name"], grouped["tin"]))
    return {"years": years, "entities": entities}


def build_summary_sheets(wb: openpyxl.Workbook, sheet_meta: dict, fake_list: list | None=None):
    """
    Creates dedicated Pivot-style Summary tabs with active AutoFilter dropdowns
    on the table header rows (matching Excel PivotTable filter arrows).
    If fake_list is provided, also creates Summary_Buffer for matched buffer suppliers.
    """
    hdr_font = Font(name="Khmer OS Siemreap", size=10, bold=True, color="000000")
    data_font = Font(name="Khmer OS Siemreap", size=10, color="000000")
    tot_font = Font(name="Khmer OS Siemreap", size=10, bold=True, color="000000")
    pivot_blue_fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")

    thin = Side(style="thin", color="000000")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    insert_idx = 0

    # --- 1. PURCHASE SUMMARY SHEETS ---
    pur_sheets = [
        (name, meta) for name, meta in sheet_meta.items()
        if meta["type"] == "PURCHASE" and meta["years"] and meta["entities"]
    ]
    for sh_name, meta in pur_sheets:
        tab_title = "Summary_Purchase" if len(pur_sheets) == 1 else f"Sum_{sh_name}"[:31]
        ws = wb.create_sheet(title=tab_title, index=insert_idx)
        insert_idx += 1
        ws.views.sheetView[0].showGridLines = True

        end_row, end_col_let = _write_pivot_block(
            ws=ws,
            start_row=1,
            sh_name=sh_name,
            last_r=meta["last_row"],
            years=meta["years"],
            entities=meta["entities"],
            value_label="Sum of Taxable/Non-Taxable Purchase",
            entity_label="Supplier Name",
            sum_col_letter="T",  # Taxable/Non-Taxable Purchase
            entity_col_letter="F",  # Supplier Name
            tin_col_letter="E",  # TIN/BIN
            year_col_letter="R",  # Year
            hdr_font=hdr_font,
            data_font=data_font,
            tot_font=tot_font,
            pivot_blue_fill=pivot_blue_fill,
            cell_border=cell_border,
        )

        # Enable AutoFilter dropdowns on Row 2 (header row) through the last data row (excluding Grand Total row)
        last_data_row = end_row - 1
        ws.auto_filter.ref = f"A2:{end_col_let}{last_data_row}"
        _autofit_columns(ws)

    # --- 2. SALE SUMMARY SHEETS ---
    sale_sheets = [
        (name, meta) for name, meta in sheet_meta.items()
        if meta["type"] == "SALE" and meta["years"] and meta["entities"]
    ]
    for sh_name, meta in sale_sheets:
        tab_title = "Summary_Sale" if len(sale_sheets) == 1 else f"Sum_{sh_name}"[:31]
        ws = wb.create_sheet(title=tab_title, index=insert_idx)
        insert_idx += 1
        ws.views.sheetView[0].showGridLines = True

        end_row, end_col_let = _write_pivot_block(
            ws=ws,
            start_row=1,
            sh_name=sh_name,
            last_r=meta["last_row"],
            years=meta["years"],
            entities=meta["entities"],
            value_label="Sum of Taxable/Non-Taxable Sale",
            entity_label="Customer Name",
            sum_col_letter="Z",  # Taxable/Non-Taxable Sale (col 26)
            entity_col_letter="G",  # Customer Name
            tin_col_letter="F",  # TIN/BIN
            year_col_letter="X",  # Year
            hdr_font=hdr_font,
            data_font=data_font,
            tot_font=tot_font,
            pivot_blue_fill=pivot_blue_fill,
            cell_border=cell_border,
        )

        # Enable AutoFilter dropdowns on Row 2 (header row) through the last data row (excluding Grand Total row)
        last_data_row = end_row - 1
        ws.auto_filter.ref = f"A2:{end_col_let}{last_data_row}"
        _autofit_columns(ws)

    # --- 3. BUFFER SUMMARY SHEETS (when fake_list is provided) ---
    if fake_list and pur_sheets:
        fake_set = build_fake_match_set(fake_list)

        if fake_set:
            for sh_name, meta in pur_sheets:
                buffer_entities = [
                    (ent_name, tin_val)
                    for ent_name, tin_val in meta["entities"]
                    if ent_name.strip().upper() in fake_set or normalize_tin_9(tin_val) in fake_set
                ]
                if not buffer_entities:
                    continue

                tab_title = "Summary_Buffer" if len(pur_sheets) == 1 else f"Buf_{sh_name}"[:31]
                ws = wb.create_sheet(title=tab_title, index=insert_idx)
                insert_idx += 1
                ws.views.sheetView[0].showGridLines = True

                end_row, end_col_let = _write_pivot_block(
                    ws=ws,
                    start_row=1,
                    sh_name=sh_name,
                    last_r=meta["last_row"],
                    years=meta["years"],
                    entities=buffer_entities,
                    value_label="Sum of Taxable/Non-Taxable Purchase (Buffers)",
                    entity_label="Buffer Supplier Name",
                    sum_col_letter="T",  # Taxable/Non-Taxable Purchase
                    entity_col_letter="F",  # Supplier Name
                    tin_col_letter="E",  # TIN/BIN
                    year_col_letter="R",  # Year
                    hdr_font=hdr_font,
                    data_font=data_font,
                    tot_font=tot_font,
                    pivot_blue_fill=pivot_blue_fill,
                    cell_border=cell_border,
                )

                last_data_row = end_row - 1
                ws.auto_filter.ref = f"A2:{end_col_let}{last_data_row}"
                _autofit_columns(ws)


def _autofit_columns(ws):
    for col_idx in range(1, ws.max_column + 1):
        col_let = get_column_letter(col_idx)
        max_len = 12
        for r_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=r_idx, column=col_idx).value
            if val is not None and not str(val).startswith("="):
                max_len = max(max_len, len(str(val)))
        # Add extra padding (+6) so AutoFilter dropdown arrows do not overlap header text
        ws.column_dimensions[col_let].width = min(max_len + 6, 48)


def _write_pivot_block(
    ws,
    start_row: int,
    sh_name: str,
    last_r: int,
    years: list[int],
    entities: list[tuple[str, str]],
    value_label: str,
    entity_label: str,
    sum_col_letter: str,
    entity_col_letter: str,
    tin_col_letter: str,
    year_col_letter: str,
    hdr_font: Font,
    data_font: Font,
    tot_font: Font,
    pivot_blue_fill: PatternFill,
    cell_border: Border,
) -> tuple[int, str]:
    safe_sh = f"'{sh_name}'"
    total_cols = 3 + len(years)
    grand_total_col_idx = total_cols
    grand_total_col_let = get_column_letter(grand_total_col_idx)

    # --- Row 1: Top Pivot Banner ("Sum of ..." | "" | "Year" | ...) ---
    r1 = start_row
    ws.cell(row=r1, column=1, value=value_label).font = hdr_font
    ws.cell(row=r1, column=3, value="Year").font = hdr_font
    ws.cell(row=r1, column=3).alignment = Alignment(horizontal="left", vertical="center")

    for c_idx in range(1, total_cols + 1):
        cell = ws.cell(row=r1, column=c_idx)
        cell.fill = pivot_blue_fill
        cell.border = cell_border

    # --- Row 2: Column Headers (Supplier/Customer Name | TIN/BIN | 2024 | 2025 | ... | Grand Total) ---
    r2 = start_row + 1
    ws.cell(row=r2, column=1, value=entity_label).alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=r2, column=2, value="TIN/BIN").alignment = Alignment(horizontal="left", vertical="center")

    for idx, yr in enumerate(years):
        c = ws.cell(row=r2, column=3 + idx, value=yr)
        c.alignment = Alignment(horizontal="right", vertical="center")

    gt_hdr = ws.cell(row=r2, column=grand_total_col_idx, value="Grand Total")
    gt_hdr.alignment = Alignment(horizontal="right", vertical="center")

    for c_idx in range(1, total_cols + 1):
        cell = ws.cell(row=r2, column=c_idx)
        cell.font = hdr_font
        cell.fill = pivot_blue_fill
        cell.border = cell_border

    # --- Data Rows ---
    data_start_row = start_row + 2
    curr_row = data_start_row
    prev_entity_name = None

    for ent_name, tin_val in entities:
        display_name = ent_name if ent_name != prev_entity_name else ""
        prev_entity_name = ent_name

        c_name = ws.cell(row=curr_row, column=1, value=display_name)
        c_name.font = data_font
        c_name.alignment = Alignment(horizontal="left", vertical="center")
        c_name.border = cell_border

        c_tin = ws.cell(row=curr_row, column=2, value=tin_val)
        c_tin.font = data_font
        c_tin.alignment = Alignment(horizontal="left", vertical="center")
        c_tin.border = cell_border

        escaped_name = (
            ent_name.replace("~", "~~")
            .replace("*", "~*")
            .replace("?", "~?")
            .replace('"', '""')
        )
        tin_criterion = f'$B{curr_row}' if tin_val else '""'

        for y_idx in range(len(years)):
            col_idx = 3 + y_idx
            yr_col_let = get_column_letter(col_idx)

            formula = (
                f'=SUMIFS({safe_sh}!${sum_col_letter}$3:${sum_col_letter}${last_r},'
                f'{safe_sh}!${entity_col_letter}$3:${entity_col_letter}${last_r},"{escaped_name}",'
                f'{safe_sh}!${tin_col_letter}$3:${tin_col_letter}${last_r},{tin_criterion},'
                f'{safe_sh}!${year_col_letter}$3:${year_col_letter}${last_r},{yr_col_let}${r2})'
            )
            c_val = ws.cell(row=curr_row, column=col_idx, value=formula)
            c_val.font = data_font
            c_val.alignment = Alignment(horizontal="right", vertical="center")
            c_val.border = cell_border
            c_val.number_format = "#,##0;(#,##0);\"\""

        first_yr_let = get_column_letter(3)
        last_yr_let = get_column_letter(2 + len(years))
        c_row_gt = ws.cell(
            row=curr_row,
            column=grand_total_col_idx,
            value=f"=SUM({first_yr_let}{curr_row}:{last_yr_let}{curr_row})"
        )
        c_row_gt.font = data_font
        c_row_gt.alignment = Alignment(horizontal="right", vertical="center")
        c_row_gt.border = cell_border
        c_row_gt.number_format = "#,##0;(#,##0);\"\""

        curr_row += 1

    data_end_row = curr_row - 1

    # --- Bottom Grand Total Row ---
    ws.cell(row=curr_row, column=1, value="Grand Total").alignment = Alignment(horizontal="left", vertical="center")
    ws.cell(row=curr_row, column=2, value="")

    for c_idx in range(3, total_cols + 1):
        col_let = get_column_letter(c_idx)
        c_tot = ws.cell(
            row=curr_row,
            column=c_idx,
            value=f"=SUBTOTAL(9,{col_let}{data_start_row}:{col_let}{data_end_row})"
        )
        c_tot.alignment = Alignment(horizontal="right", vertical="center")
        c_tot.number_format = "#,##0;(#,##0);\"\""

    for c_idx in range(1, total_cols + 1):
        cell = ws.cell(row=curr_row, column=c_idx)
        cell.font = tot_font
        cell.fill = pivot_blue_fill
        cell.border = cell_border

    return curr_row, grand_total_col_let


def read_merged_sheets(file_paths: list[str]) -> tuple[dict, int]:
    """Reads queued Excel files and groups data slices by sheet name."""
    merged_sheets = {}
    processed_count = 0

    for path in file_paths:
        excel_file = pd.ExcelFile(path)
        sh_name = excel_file.sheet_names[-1]
        raw_df = pd.read_excel(excel_file, sheet_name=sh_name, header=None)

        if raw_df.empty or len(raw_df) < 5:
            continue

        raw_a1 = str(raw_df.iloc[0, 0]) if pd.notna(raw_df.iloc[0, 0]) else ""

        if sh_name.upper().endswith("PURCHASE"):
            base_cols = 17
        elif sh_name.upper().endswith("SALE"):
            base_cols = 23
        else:
            base_cols = min(25, raw_df.shape[1])

        data_slice = raw_df.iloc[4:,:base_cols].copy()
        while data_slice.shape[1] < base_cols:
            data_slice[data_slice.shape[1]] = None

        data_slice = data_slice.dropna(subset=[0, 1], how="all")

        if sh_name not in merged_sheets:
            merged_sheets[sh_name] = {
                "title": clean_title(raw_a1),
                "frames": []
            }

        merged_sheets[sh_name]["frames"].append(data_slice)
        processed_count += 1

    if not merged_sheets:
        raise ValueError("No valid data rows found in the uploaded Excel files.")

    return merged_sheets, processed_count


def build_flowchart_pdf_from_files(
    file_paths: list[str],
    fake_list: list | None=None,
    sup_top_n: int=5,
) -> tuple[BytesIO, dict, int]:
    """Reads queued Excel files and generates a Purchase/Sale Flowchart PDF."""
    merged_sheets, processed_count = read_merged_sheets(file_paths)
    summary = extract_purchase_sale_summary(merged_sheets, fake_list=fake_list, sup_top_n=sup_top_n)
    pdf_stream = generate_flowchart_pdf(summary)
    return pdf_stream, summary, processed_count


def process_and_merge_files(
    file_paths: list[str],
    include_summary: bool=True,
    fake_list: list | None=None,
    return_title: bool=False,
) -> tuple:
    """Reads queued Excel files and returns an in-memory BytesIO master workbook."""
    merged_sheets, processed_count = read_merged_sheets(file_paths)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_font = Font(name="Khmer OS Siemreap", size=10, bold=True)
    data_font = Font(name="Khmer OS Siemreap", size=10)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
    thin_side = Side(style="thin", color="000000")
    header_border = Border(top=thin_side, bottom=thin_side)

    summary_meta = {}

    for sh_name, content in merged_sheets.items():
        clean_sh_name = sh_name[:31]
        ws = wb.create_sheet(title=clean_sh_name)
        ws.views.sheetView[0].showGridLines = True

        ws["A1"] = content["title"]
        ws["A1"].font = Font(name="Khmer OS Siemreap", size=11, bold=True)

        is_purchase = sh_name.upper().endswith("PURCHASE")
        is_sale = sh_name.upper().endswith("SALE")

        if is_purchase:
            headers = PUR_HEADERS
        elif is_sale:
            headers = SALE_HEADERS
        else:
            headers = [f"Column {idx+1}" for idx in range(25)]

        for col_idx, text in enumerate(headers, start=1):
            cell = ws.cell(row=2, column=col_idx, value=text)
            cell.font = header_font
            cell.alignment = header_alignment
            cell.border = header_border

        combined_df = pd.concat(content["frames"], ignore_index=True)

        start_row = 3
        text_clean_cols = {5, 6} if is_purchase else ({6, 7} if is_sale else set())
        num_clean_cols = {8, 9} if is_purchase else ({8, 9, 10} if is_sale else set())
        parsed_dates = pd.to_datetime(combined_df.iloc[:, 1], dayfirst=True, format="mixed", errors="coerce")

        for r_offset, row_values in enumerate(combined_df.itertuples(index=False)):
            excel_row = start_row + r_offset

            for c_idx, val in enumerate(row_values, start=1):
                if pd.isna(val):
                    clean_val = None
                elif c_idx in text_clean_cols:
                    s = str(val).strip()
                    clean_val = s if s else None
                elif c_idx in num_clean_cols and isinstance(val, str):
                    s = val.replace(",", "").strip()
                    if s in ("", "-"):
                        clean_val = None
                    else:
                        try:
                            clean_val = float(s)
                        except ValueError:
                            clean_val = val
                else:
                    clean_val = val
                cell = ws.cell(row=excel_row, column=c_idx, value=clean_val)
                cell.font = data_font
                cell.alignment = Alignment(wrap_text=False)

            dt_val = parsed_dates.iloc[r_offset]
            yr_fallback = int(dt_val.year) if pd.notna(dt_val) else '""'
            mo_fallback = int(dt_val.month) if pd.notna(dt_val) else '""'

            if is_purchase:
                # yr_expr = f'IF(ISNUMBER(B{excel_row}),YEAR(B{excel_row}),IF(AND(ISTEXT(B{excel_row}),OR(MID(TRIM(B{excel_row}),5,1)="-",MID(TRIM(B{excel_row}),5,1)="/")),LEFT(TRIM(B{excel_row}),4),RIGHT(TRIM(B{excel_row}),4)))+0'
                # mo_expr = f'IF(AND(ISTEXT(B{excel_row}),LEN(TRIM(B{excel_row}))=10),MID(TRIM(B{excel_row}),4,2),MONTH(B{excel_row}))+0'
                # ws.cell(row=excel_row, column=18, value=f'=IFERROR({yr_expr},{yr_fallback})').font = data_font
                # ws.cell(row=excel_row, column=19, value=f'=IFERROR({mo_expr},{mo_fallback})').font = data_font
                ws.cell(row=excel_row, column=18, value=f'={yr_fallback}').font = data_font
                ws.cell(row=excel_row, column=19, value=f'={mo_fallback}').font = data_font
                ws.cell(row=excel_row, column=20, value=f'=SUM(H{excel_row},I{excel_row})').font = data_font

            elif is_sale:
                # yr_expr = f'IF(ISNUMBER(B{excel_row}),YEAR(B{excel_row}),IF(AND(ISTEXT(B{excel_row}),OR(MID(TRIM(B{excel_row}),5,1)="-",MID(TRIM(B{excel_row}),5,1)="/")),LEFT(TRIM(B{excel_row}),4),RIGHT(TRIM(B{excel_row}),4)))+0'
                # mo_expr = f'IF(AND(ISTEXT(B{excel_row}),LEN(TRIM(B{excel_row}))=10),MID(TRIM(B{excel_row}),4,2),MONTH(B{excel_row}))+0'
                ws.cell(row=excel_row, column=24, value=f'={yr_fallback}').font = data_font
                ws.cell(row=excel_row, column=25, value=f'={mo_fallback}').font = data_font
                ws.cell(row=excel_row, column=26, value=f'=SUM(I{excel_row},J{excel_row})').font = data_font

        last_data_row = start_row + len(combined_df) - 1
        last_col_letter = get_column_letter(len(headers))
        ws.auto_filter.ref = f"A2:{last_col_letter}{last_data_row}"

        if is_purchase or is_sale:
            sh_type = "PURCHASE" if is_purchase else "SALE"
            pivot_info = extract_pivot_metadata(combined_df, sh_type)
            summary_meta[clean_sh_name] = {
                "type": sh_type,
                "last_row": last_data_row,
                "years": pivot_info["years"],
                "entities": pivot_info["entities"],
            }

        for col_idx in range(2, len(headers) + 1):
            col_letter = get_column_letter(col_idx)
            max_len = len(str(headers[col_idx - 1]))
            for row_idx in range(3, ws.max_row + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is not None and not str(val).startswith("="):
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = min(max_len + 5, 45)

    if include_summary and summary_meta:
        build_summary_sheets(wb, summary_meta, fake_list=fake_list)

    output_stream = BytesIO()
    wb.save(output_stream)
    output_stream.seek(0)
    if return_title:
        titles = [c["title"] for c in merged_sheets.values() if c.get("title")]
        company_title = _extract_company_name(titles[0]) if titles else ""
        return output_stream, processed_count, len(merged_sheets), company_title
    return output_stream, processed_count, len(merged_sheets)

# --- ZIP EXTRACTION HELPER ---


def parse_fake_list(file_path: str) -> list[dict]:
    """
    Reads a Fake_List.xlsx with columns: TIN/BIN (col 0 or 1) and Company Name (col 1 or 2).
    Returns list of {tin, name} dicts. Auto-detects header row and TIN/Name column indices.
    """
    try:
        df = pd.read_excel(file_path, header=None, dtype=str)
        df = df.dropna(how="all").reset_index(drop=True)
        if df.empty or df.shape[1] < 2:
            return []

        header_row = 0
        tin_col = 0
        name_col = 1

        for i, row in df.iterrows():
            cells = [str(v).strip().lower() if pd.notna(v) else "" for v in row.values]
            joined = " ".join(cells)
            if any(k in joined for k in ["tin", "bin", "tax"]):
                header_row = i + 1
                for c_idx, cell_txt in enumerate(cells):
                    if any(k in cell_txt for k in ["tin", "bin", "tax"]):
                        tin_col = c_idx
                        break
                # Pick name column (next column after tin_col, or look for name/company keyword)
                name_col = tin_col + 1 if tin_col + 1 < len(cells) else 0
                for c_idx, cell_txt in enumerate(cells):
                    if c_idx != tin_col and any(k in cell_txt for k in ["name", "company", "supplier", "នាម", "ឈ្មោះ"]):
                        name_col = c_idx
                        break
                break

        df = df.iloc[header_row:].reset_index(drop=True)
        if df.shape[1] <= max(tin_col, name_col):
            return []

        result = []
        for _, row in df.iterrows():
            tin = str(row.iloc[tin_col]).strip() if pd.notna(row.iloc[tin_col]) else ""
            name = str(row.iloc[name_col]).strip() if pd.notna(row.iloc[name_col]) else ""
            if not tin and not name:
                continue
            if tin.lower() in ("tin", "bin", "nan", "none", ""):
                tin = ""
            if name.lower() in ("nan", "none"):
                name = ""
            result.append({"tin": tin, "name": name})
        return result
    except Exception:
        return []


def extract_excel_from_zip(zip_path: str, session: dict) -> tuple[list[str], list[str]]:
    added = []
    skipped = []
    existing_names = {item["name"] for item in session["files"]}

    with zipfile.ZipFile(zip_path, "r") as zf:
        for member in sorted(zf.infolist(), key=lambda m: m.filename):
            if member.is_dir():
                continue

            parts = member.filename.split("/")
            if "__MACOSX" in parts:
                continue

            base_name = os.path.basename(member.filename)
            if not base_name or base_name.startswith(".") or base_name.startswith("~$"):
                continue

            if not base_name.lower().endswith(EXCEL_EXTENSIONS):
                continue

            if base_name in existing_names:
                skipped.append(base_name)
                continue

            dest_path = os.path.join(
                session["temp_dir"], f"{len(session['files'])}_{base_name}"
            )
            with zf.open(member) as source, open(dest_path, "wb") as target:
                shutil.copyfileobj(source, target)

            session["files"].append({"name": base_name, "path": dest_path})
            existing_names.add(base_name)
            added.append(base_name)

    return added, skipped

# --- TELEGRAM BOT HANDLERS ---


def get_user_session(context: ContextTypes.DEFAULT_TYPE) -> dict:
    if "files" not in context.user_data:
        context.user_data["files"] = []
    if "temp_dir" not in context.user_data or not os.path.exists(context.user_data["temp_dir"]):
        context.user_data["temp_dir"] = tempfile.mkdtemp(prefix="gdt_tax_")
    if "include_summary" not in context.user_data:
        context.user_data["include_summary"] = True
    if "pending_batch" not in context.user_data:
        context.user_data["pending_batch"] = {"added": [], "skipped": [], "errors": []}
    if "fake_list" not in context.user_data:
        context.user_data["fake_list"] = []  # list of {tin, name}
    if "sup_top_n" not in context.user_data:
        context.user_data["sup_top_n"] = 5
    if "pending_task" not in context.user_data:
        context.user_data["pending_task"] = None
    return context.user_data


def cleanup_user_session(context: ContextTypes.DEFAULT_TYPE):
    pending_task = context.user_data.get("pending_task")
    if pending_task and not pending_task.done():
        pending_task.cancel()
    context.user_data["pending_task"] = None
    context.user_data["pending_batch"] = {"added": [], "skipped": [], "errors": []}

    temp_dir = context.user_data.get("temp_dir")
    if temp_dir and os.path.exists(temp_dir):
        shutil.rmtree(temp_dir, ignore_errors=True)
    context.user_data["files"] = []
    context.user_data["fake_list"] = []
    context.user_data["sup_top_n"] = 5
    context.user_data["temp_dir"] = tempfile.mkdtemp(prefix="gdt_tax_")


def get_action_keyboard(
    include_summary: bool,
    has_fake_list: bool = False,
    sup_top_n: int = 5,
    permissions: dict[str, bool] | None = None,
) -> InlineKeyboardMarkup:
    perms = _normalize_permissions(permissions)
    allow_merge = perms["merge"]
    allow_flowchart = perms["flowchart"]
    allow_buffer = perms["buffer"]
    allow_summary = perms["summary"]

    summary_label = "✅Sum Tabs: ON" if include_summary else "❌Sum Tabs: OFF"
    fake_label = "🔴Buffer: Added" if has_fake_list else "⚪Buffer: Not Added"
    keyboard = []
    if allow_merge:
        keyboard.append([InlineKeyboardButton("🚀 Merge & Export Workbook", callback_data="merge_now")])
    if allow_flowchart:
        keyboard.append([InlineKeyboardButton("📊 Generate Flowchart PDF", callback_data="export_flowchart")])
    if has_fake_list and allow_buffer and allow_flowchart:
        keyboard.append([
            InlineKeyboardButton("✅ Top 3 'Sup'" if sup_top_n == 3 else "Top 3 'Sup'", callback_data="set_top_3"),
            InlineKeyboardButton("✅ Top 5 'Sup'" if sup_top_n == 5 else "Top 5 'Sup'", callback_data="set_top_5"),
            InlineKeyboardButton("✅ Top 7 'Sup'" if sup_top_n == 7 else "Top 7 'Sup'", callback_data="set_top_7"),
        ])

    toggle_row = []
    if allow_merge and allow_summary:
        toggle_row.append(InlineKeyboardButton(summary_label, callback_data="toggle_summary"))
    if allow_buffer:
        toggle_row.append(InlineKeyboardButton(fake_label, callback_data="clear_fake_list"))
    if toggle_row:
        keyboard.append(toggle_row)

    keyboard.append([InlineKeyboardButton("🗑️ Clear Queue", callback_data="clear_queue")])
    return InlineKeyboardMarkup(keyboard)


def _build_access_keyboard(user_id: int, status: str) -> InlineKeyboardMarkup:
    if status == "pending":
        return InlineKeyboardMarkup([[
            InlineKeyboardButton("✅ Approve", callback_data=f"access_approve:{user_id}"),
            InlineKeyboardButton("❌ Deny", callback_data=f"access_deny:{user_id}"),
        ]])
    if status == "approved":
        return InlineKeyboardMarkup([[
            InlineKeyboardButton("⚙️ Permissions", callback_data=f"access_perms:{user_id}"),
            InlineKeyboardButton("🚫 Revoke Access", callback_data=f"access_revoke:{user_id}"),
        ]])
    return InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ Approve", callback_data=f"access_approve:{user_id}"),
    ]])


def _format_permissions_summary(perms: dict[str, bool]) -> str:
    norm = _normalize_permissions(perms)
    short_names = {
        "merge": "Merge",
        "flowchart": "Flowchart",
        "buffer": "Buffer",
        "summary": "Summary",
    }
    return " | ".join(
        f"{short_names.get(key, key)} {'✅' if norm.get(key, True) else '❌'}"
        for key, _, _ in FEATURE_PERMISSIONS
    )


def _build_permissions_keyboard(user_id: int, perms: dict[str, bool]) -> InlineKeyboardMarkup:
    norm = _normalize_permissions(perms)
    rows: list[list[InlineKeyboardButton]] = []
    for key, label, _ in FEATURE_PERMISSIONS:
        icon = "✅" if norm.get(key, True) else "❌"
        rows.append([
            InlineKeyboardButton(
                f"{icon} {label}",
                callback_data=f"access_toggle:{user_id}:{key}",
            )
        ])
    rows.append([
        InlineKeyboardButton("✅ Enable All", callback_data=f"access_all:{user_id}:1"),
        InlineKeyboardButton("❌ Disable All", callback_data=f"access_all:{user_id}:0"),
    ])
    rows.append([
        InlineKeyboardButton("⬅️ User Card", callback_data=f"access_card:{user_id}"),
        InlineKeyboardButton("👥 All Users", callback_data="access_users:0"),
    ])
    return InlineKeyboardMarkup(rows)


def _format_permissions_card_html(
    user_id: int, entry: dict, actor_line: str = ""
) -> str:
    perms = _normalize_permissions(entry.get("permissions"))
    safe_name = html_lib.escape(entry.get("full_name") or f"User {user_id}")
    uname = entry.get("username", "")
    uname_display = f"@{html_lib.escape(uname)}" if uname else "—"
    lines = [
        "⚙️ <b>User Feature Permissions</b>",
        "",
        f"• <b>Name:</b> {safe_name}",
        f"• <b>Username:</b> {uname_display}",
        f"• <b>User ID:</b> <code>{user_id}</code>",
    ]
    if actor_line:
        lines.append(actor_line)
    lines.append("")
    lines.append("<b>Tap a feature below to toggle:</b>")
    for key, label, desc in FEATURE_PERMISSIONS:
        status_txt = "✅ Enabled" if perms.get(key, True) else "❌ Disabled"
        lines.append(f"• <b>{html_lib.escape(label)}:</b> {status_txt}\n  <i>{html_lib.escape(desc)}</i>")
    return "\n".join(lines)


def _format_user_card_html(
    header: str,
    user_id: int,
    full_name: str,
    username: str,
    timestamp_label: str,
    timestamp_val: str,
    actor_line: str = "",
) -> str:
    safe_name = html_lib.escape(full_name or f"User {user_id}")
    uname_display = f"@{html_lib.escape(username)}" if username else "—"
    lines = [
        header,
        "",
        f"• <b>Name:</b> {safe_name}",
        f"• <b>Username:</b> {uname_display}",
        f"• <b>User ID:</b> <code>{user_id}</code>",
        f"• <b>{html_lib.escape(timestamp_label)}:</b> {html_lib.escape(timestamp_val)} (+07:00)",
    ]
    if actor_line:
        lines.append(actor_line)
    return "\n".join(lines)


async def _require_authorized(update: Update, feature: str | None = None) -> bool:
    user = update.effective_user
    if not user or not is_authorized_user(user.id):
        if update.message:
            await update.message.reply_text(
                "🔒 You are not authorized to use this bot. Send /start to request access."
            )
        return False
    if feature and not has_permission(user.id, feature):
        feat_label = FEATURE_LABELS.get(feature, feature)
        if update.message:
            await update.message.reply_text(
                f"⛔ You do not have permission to use *{feat_label}*.\n"
                "Please contact the administrator.",
                parse_mode="Markdown",
            )
        return False
    return True


async def start_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    if not user:
        return

    if not is_authorized_user(user.id):
        status = get_user_access_status(user.id)
        if status == "denied":
            await update.message.reply_text(
                "⛔ Your access request was denied by the administrator."
            )
            return

        if status == "pending":
            await update.message.reply_text(
                f"⏳ Your access request is already pending approval.\n"
                f"Your User ID: <code>{user.id}</code>",
                parse_mode="HTML",
            )
            return

        if not ADMIN_USER_IDS:
            await update.message.reply_text(
                f"🔒 Access is restricted and no administrator is configured yet "
                f"(<code>ADMIN_USER_ID</code> env var).\n"
                f"Your Telegram User ID: <code>{user.id}</code>",
                parse_mode="HTML",
            )
            return

        is_new, meta = record_pending_request(user)
        if is_new:
            card_html = _format_user_card_html(
                "🔔 <b>New Bot Access Request</b>",
                user_id=user.id,
                full_name=meta["full_name"],
                username=meta["username"],
                timestamp_label="Requested at",
                timestamp_val=meta["requested_at"],
            )
            kb = _build_access_keyboard(user.id, "pending")
            delivered = 0
            for admin_id in sorted(ADMIN_USER_IDS):
                try:
                    await context.bot.send_message(
                        chat_id=admin_id,
                        text=card_html,
                        parse_mode="HTML",
                        reply_markup=kb,
                    )
                    delivered += 1
                except Exception as exc:
                    logger.warning("Failed to forward access request to admin %s: %s", admin_id, exc)

            if delivered == 0:
                clear_pending_request(user.id)
                await update.message.reply_text(
                    "⚠️ Could not deliver your access request to the administrator right now. "
                    "Please try again later."
                )
                return

        await update.message.reply_text(
            f"🔒 This bot is restricted to approved users.\n\n"
            f"📩 Your access request has been sent to the administrator for approval. "
            f"You will be notified once reviewed.\n"
            f"Your User ID: <code>{user.id}</code>",
            parse_mode="HTML",
        )
        return

    session = get_user_session(context)
    session["user_id"] = user.id
    perms = get_user_permissions(user.id)
    cmd_lines = []
    if perms["merge"]:
        cmd_lines.append("• /merge — Combine all queued files into `Merged_Tax_Report.xlsx`")
    if perms["flowchart"]:
        cmd_lines.append("• /flowchart — Generate Purchase & Sale Flowchart PDF")
    cmd_lines.extend([
        "• /list — View currently queued files",
        "• /clear — Clear all queued files",
    ])
    welcome_text = (
        "📊 *PURCHASE & SALE Excel Merger Bot*\n\n"
        "Send me your monthly *PURCHASE* and *SALE* Excel files (`.xlsx`, `.xls`, `.xlsm`) "
        "or `.zip` archive containing multiple Excel files.\n\n"
        "*Commands:*\n" + "\n".join(cmd_lines)
    )
    if is_admin(user.id):
        welcome_text += (
            "\n\n*Admin Commands:*\n"
            "• /users — View approved & pending users\n"
            "• /perm `<user_id>` — Manage feature permissions\n"
            "• /approve `<user_id>` — Approve a User ID\n"
            "• /revoke `<user_id>` — Revoke a User ID"
        )
    await update.message.reply_text(welcome_text, parse_mode="Markdown")


async def _send_batch_summary(
    chat_id: int, context: ContextTypes.DEFAULT_TYPE, delay: float = 2.0, user_id: int | None = None
):
    """Waits until uploads pause, then sends a single summary reply."""
    try:
        await asyncio.sleep(delay)
    except asyncio.CancelledError:
        return

    session = get_user_session(context)
    effective_user_id = user_id or session.get("user_id") or chat_id
    perms = get_user_permissions(effective_user_id)
    batch = session["pending_batch"]
    added = batch["added"]
    skipped = batch["skipped"]
    errors = batch["errors"]
    session["pending_batch"] = {"added": [], "skipped": [], "errors": []}
    session["pending_task"] = None

    if not added and not skipped and not errors:
        return

    msg_parts = []
    if added:
        preview_list = "\n".join(
            f"  • `{name.replace('`', chr(39))}`" for name in added[:15]
        )
        if len(added) > 15:
            preview_list += f"\n  • _...and {len(added) - 15} more_"
        msg_parts.append(f"📥 Added *{len(added)}* file(s):\n{preview_list}")

    if skipped:
        msg_parts.append(f"ℹ️ Skipped *{len(skipped)}* duplicate file(s).")

    if errors:
        err_preview = "\n".join(f"  • {err}" for err in errors[:5])
        msg_parts.append(f"⚠️ Warnings:\n{err_preview}")

    total_count = len(session["files"])
    if total_count > 0:
        msg_parts.append(
            f"\n📦 Total files queued: *{total_count}*\n"
            "Send more files or tap below to proceed:"
        )
        await context.bot.send_message(
            chat_id=chat_id,
            text="\n".join(msg_parts),
            parse_mode="Markdown",
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=session.get("sup_top_n", 5),
                permissions=perms,
            ),
        )
    else:
        await context.bot.send_message(
            chat_id=chat_id,
            text="\n".join(msg_parts),
            parse_mode="Markdown",
        )


def _schedule_batch_reply(
    chat_id: int, context: ContextTypes.DEFAULT_TYPE, delay: float = 2.0, user_id: int | None = None
):
    session = get_user_session(context)
    old_task = session.get("pending_task")
    if old_task and not old_task.done():
        old_task.cancel()
    session["pending_task"] = asyncio.create_task(
        _send_batch_summary(chat_id, context, delay=delay, user_id=user_id)
    )


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not await _require_authorized(update):
        return
    session = get_user_session(context)
    user = update.effective_user
    session["user_id"] = user.id
    perms = get_user_permissions(user.id)
    chat_id = update.effective_chat.id
    doc = update.message.document
    file_name = doc.file_name or "unknown"
    safe_name = file_name.replace("`", "'")
    lower_name = file_name.lower()

    if not perms["merge"] and not perms["flowchart"]:
        await update.message.reply_text(
            "⛔ No export features (Merge or Flowchart) are currently enabled for your account.\n"
            "Please contact the administrator."
        )
        return

    # --- Detect Buffer/Fake list upload (filename contains "fake" or "buffer") ---
    is_fake_upload = any(kw in lower_name for kw in ("fake", "buffer", "buffers")) and lower_name.endswith(EXCEL_EXTENSIONS)
    if is_fake_upload:
        if not perms["buffer"]:
            await update.message.reply_text(
                f"⛔ You do not have permission to upload or use *🔴 Buffer List* (`{safe_name}`).\n"
                "Please contact the administrator.",
                parse_mode="Markdown",
            )
            return
        tg_file = await doc.get_file()
        fake_path = os.path.join(session["temp_dir"], f"fake_list_{file_name}")
        await tg_file.download_to_drive(fake_path)
        parsed = parse_fake_list(fake_path)
        session["fake_list"] = parsed
        count = len(parsed)
        has_fake = count > 0
        await update.message.reply_text(
            f"🔴 *Buffer List Loaded!*\n`{safe_name}` — *{count}* enterprise(s) flagged as buffers.\n"
            f"They will be highlighted red in the next Flowchart PDF export.\n"
            f"Choose *Top 3 / 5 / 7* below for Top Suppliers:",
            parse_mode="Markdown",
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=has_fake,
                sup_top_n=session.get("sup_top_n", 5),
                permissions=perms,
            ),
        )
        return

    if lower_name.endswith(".zip"):
        tg_file = await doc.get_file()
        zip_path = os.path.join(session["temp_dir"], f"archive_{len(session['files'])}_{file_name}")
        await tg_file.download_to_drive(zip_path)

        try:
            added, skipped = extract_excel_from_zip(zip_path, session)
        except zipfile.BadZipFile:
            session["pending_batch"]["errors"].append(
                f"`{safe_name}` is corrupted or not a valid ZIP archive."
            )
            _schedule_batch_reply(chat_id, context, user_id=user.id)
            return
        finally:
            if os.path.exists(zip_path):
                os.remove(zip_path)

        if not added and not skipped:
            session["pending_batch"]["errors"].append(
                f"No `.xlsx`, `.xls`, or `.xlsm` files found in `{safe_name}`."
            )
        else:
            session["pending_batch"]["added"].extend(added)
            session["pending_batch"]["skipped"].extend(skipped)

        _schedule_batch_reply(chat_id, context, user_id=user.id)
        return

    if not lower_name.endswith(EXCEL_EXTENSIONS):
        session["pending_batch"]["errors"].append(
            f"`{safe_name}` is not supported (use `.xlsx`, `.xls`, `.xlsm`, or `.zip`)."
        )
        _schedule_batch_reply(chat_id, context, user_id=user.id)
        return

    existing_names = {item["name"] for item in session["files"]}
    if file_name in existing_names:
        session["pending_batch"]["skipped"].append(file_name)
        _schedule_batch_reply(chat_id, context, user_id=user.id)
        return

    tg_file = await doc.get_file()
    local_path = os.path.join(session["temp_dir"], f"{len(session['files'])}_{file_name}")
    await tg_file.download_to_drive(local_path)

    session["files"].append({"name": file_name, "path": local_path})
    session["pending_batch"]["added"].append(file_name)
    _schedule_batch_reply(chat_id, context, user_id=user.id)


async def list_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not await _require_authorized(update):
        return
    user = update.effective_user
    session = get_user_session(context)
    session["user_id"] = user.id
    perms = get_user_permissions(user.id)
    files = session["files"]
    if not files:
        await update.message.reply_text("📭 Your queue is currently empty. Send Excel or ZIP files to begin.")
        return

    file_lines = "\n".join(f"{idx + 1}. `{f['name']}`" for idx, f in enumerate(files))
    await update.message.reply_text(
        f"📋 *Queued Excel Workbooks ({len(files)}):*\n\n{file_lines}",
        parse_mode="Markdown",
        reply_markup=get_action_keyboard(
            session["include_summary"],
            has_fake_list=bool(session.get("fake_list")),
            sup_top_n=session.get("sup_top_n", 5),
            permissions=perms,
        ),
    )


async def clear_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not await _require_authorized(update):
        return
    cleanup_user_session(context)
    await update.message.reply_text("🗑️ All queued files cleared.")


async def execute_merge(
    chat_id: int, context: ContextTypes.DEFAULT_TYPE, status_msg, user_id: int | None = None
):
    session = get_user_session(context)
    effective_user_id = user_id or session.get("user_id") or chat_id
    perms = get_user_permissions(effective_user_id)
    if not perms.get("merge", False):
        await status_msg.edit_text("⛔ You do not have permission to use 🚀 Merge Excel.")
        return

    files = session["files"]

    if not files:
        await status_msg.edit_text("⚠️ No files in queue. Please send at least one Excel or ZIP file first.")
        return

    await status_msg.edit_text(f"⏳ Merging {len(files)} file(s) and generating Pivot Summaries...")

    try:
        file_paths = [f["path"] for f in files]
        include_summary = bool(session["include_summary"] and perms.get("summary", False))
        fake_list = (session.get("fake_list") or []) if perms.get("buffer", False) else []

        output_stream, processed_count, tab_count, company_title = await asyncio.to_thread(
            process_and_merge_files, file_paths, include_summary, fake_list, True
        )

        comp_line = f"🏢 `{company_title.replace('`', chr(39))}`\n" if company_title else ""
        summary_note = " + Summary tabs" if include_summary else ""
        caption = (
            f"✅ *Merge Complete!*\n"
            f"{comp_line}"
            f"Merged *{processed_count}* workbook(s) into *{tab_count}* master tab(s){summary_note}."
        )

        await context.bot.send_document(
            chat_id=chat_id,
            document=output_stream,
            filename="Merged_Tax_Report.xlsx",
            caption=caption,
            parse_mode="Markdown",
            write_timeout=120,
            read_timeout=60,
        )
        await status_msg.edit_text(
            f"✅ Merge Complete! ({len(files)} file(s) still queued — tap button below to proceed):",
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=session.get("sup_top_n", 5),
                permissions=perms,
            ),
        )

    except Exception as e:
        logger.exception("Merge failed")
        await status_msg.edit_text(f"❌ *Merging Error:*\n`{str(e)}`", parse_mode="Markdown")


async def merge_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not await _require_authorized(update, feature="merge"):
        return
    status_msg = await update.message.reply_text("⏳ Preparing merge...")
    await execute_merge(update.effective_chat.id, context, status_msg, user_id=update.effective_user.id)


async def execute_flowchart(
    chat_id: int, context: ContextTypes.DEFAULT_TYPE, status_msg, user_id: int | None = None
):
    session = get_user_session(context)
    effective_user_id = user_id or session.get("user_id") or chat_id
    perms = get_user_permissions(effective_user_id)
    if not perms.get("flowchart", False):
        await status_msg.edit_text("⛔ You do not have permission to use 📊 Flowchart PDF.")
        return

    files = session["files"]

    if not files:
        await status_msg.edit_text("⚠️ No files in queue. Please send at least one Excel or ZIP file first.")
        return

    await status_msg.edit_text(f"⏳ Generating Purchase & Sale Flowchart PDF from {len(files)} file(s)...")

    try:
        file_paths = [f["path"] for f in files]
        fake_list = (session.get("fake_list") or []) if perms.get("buffer", False) else []
        sup_top_n = session.get("sup_top_n", 5) if fake_list else 5
        pdf_stream, summary, processed_count = await asyncio.to_thread(
            build_flowchart_pdf_from_files, file_paths, fake_list, sup_top_n
        )

        pur = summary["purchase"]
        sal = summary["sale"]
        best_sup = None
        if pur["top5"] and pur.get("buffers"):
            best_sup = pur["top5"][0] if pur["top5"][0]["amount"] >= pur["buffers"][0]["amount"] else pur["buffers"][0]
        elif pur["top5"]:
            best_sup = pur["top5"][0]
        elif pur.get("buffers"):
            best_sup = pur["buffers"][0]
        top_sup = best_sup["name"].replace("`", "'") if best_sup else "—"
        top_cus = sal["top5"][0]["name"].replace("`", "'") if sal["top5"] else "—"
        buf_total_cnt = pur.get("buffers_total_count", len(pur.get("buffers", [])))
        total_suppliers = pur["entity_count"] + buf_total_cnt
        sup_cnt_text = (
            f"{total_suppliers} suppliers \"{pur['entity_count']} + {buf_total_cnt} buffers\""
            if buf_total_cnt
            else f"{pur['entity_count']} suppliers"
        )
        buf_note = f"\n• Total Buffer: `{pur['buffers_amount']:,.0f}` ({buf_total_cnt} entities)" if buf_total_cnt else ""

        comp_title = summary.get("company_title", "").replace("`", "'")
        comp_line = f"🏢 `{comp_title}`\n" if comp_title else ""
        caption = (
            f"📊 *Purchase & Sale Flowchart Summary*\n"
            f"{comp_line}"
            f"Processed *{processed_count}* workbook(s).\n"
            f"• Total Purchase: `{pur['total_amount']:,.0f}` ({sup_cnt_text})\n"
            f"• Total Sale: `{sal['total_amount']:,.0f}` ({sal['entity_count']} customers)\n"
            f"• #1 Supplier: `{top_sup}`\n"
            f"• #1 Customer: `{top_cus}`"
            f"{buf_note}"
        )

        await context.bot.send_document(
            chat_id=chat_id,
            document=pdf_stream,
            filename="Purchase_Sale_FlowChart.pdf",
            caption=caption,
            parse_mode="Markdown",
            write_timeout=120,
            read_timeout=60,
        )
        await status_msg.edit_text(
            f"✅ Flowchart PDF exported! ({len(files)} file(s) still queued — tap button below to proceed):",
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=session.get("sup_top_n", 5),
                permissions=perms,
            ),
        )

    except Exception as e:
        logger.exception("Flowchart PDF export failed")
        await status_msg.edit_text(f"❌ *Flowchart PDF Error:*\n`{str(e)}`", parse_mode="Markdown")


async def flowchart_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not await _require_authorized(update, feature="flowchart"):
        return
    status_msg = await update.message.reply_text("⏳ Preparing Flowchart PDF...")
    await execute_flowchart(update.effective_chat.id, context, status_msg, user_id=update.effective_user.id)


def _build_users_manager_content() -> tuple[str, InlineKeyboardMarkup | None]:
    with _ACCESS_LOCK:
        store = _load_access_store()

    approved = store["approved"]
    pending = store["pending"]
    lines = [
        "👥 <b>Bot Access Manager</b>",
        f"• <b>Admins:</b> {', '.join(f'<code>{a}</code>' for a in sorted(ADMIN_USER_IDS)) or '—'}",
        f"• <b>Store:</b> <code>{html_lib.escape(str(APPROVED_USERS_FILE))}</code>",
        "",
        f"<b>Approved Users ({len(approved)}):</b>",
    ]
    buttons: list[list[InlineKeyboardButton]] = []
    if approved:
        for uid_str, info in approved.items():
            uname = f"@{html_lib.escape(info['username'])}" if info.get("username") else "—"
            raw_name = info.get("full_name") or f"User {uid_str}"
            fname = html_lib.escape(raw_name)
            perms_summary = html_lib.escape(_format_permissions_summary(info.get("permissions")))
            lines.append(f"  ✅ {fname} ({uname}) — <code>{uid_str}</code>\n     <i>{perms_summary}</i>")
            short_label = raw_name[:14]
            buttons.append([
                InlineKeyboardButton(f"⚙️ {short_label}", callback_data=f"access_perms:{uid_str}"),
                InlineKeyboardButton(f"🚫 Revoke", callback_data=f"access_revoke:{uid_str}"),
            ])
    else:
        lines.append("  <i>None yet</i>")

    lines.append(f"\n<b>Pending Requests ({len(pending)}):</b>")
    if pending:
        for uid_str, info in pending.items():
            uname = f"@{html_lib.escape(info['username'])}" if info.get("username") else "—"
            fname = html_lib.escape(info.get("full_name") or f"User {uid_str}")
            lines.append(f"  ⏳ {fname} ({uname}) — <code>{uid_str}</code>")
            buttons.append([
                InlineKeyboardButton(f"✅ Approve {uid_str}", callback_data=f"access_approve:{uid_str}"),
                InlineKeyboardButton(f"❌ Deny {uid_str}", callback_data=f"access_deny:{uid_str}"),
            ])
    else:
        lines.append("  <i>None</i>")

    return "\n".join(lines), (InlineKeyboardMarkup(buttons) if buttons else None)


async def users_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    if not user or not is_admin(user.id):
        await update.message.reply_text("⛔ Admin only command.")
        return

    text_html, markup = _build_users_manager_content()
    await update.message.reply_text(
        text_html,
        parse_mode="HTML",
        reply_markup=markup,
    )


async def perm_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    if not user or not is_admin(user.id):
        await update.message.reply_text("⛔ Admin only command.")
        return
    if not context.args:
        feat_keys = ", ".join(key for key, _, _ in FEATURE_PERMISSIONS)
        await update.message.reply_text(
            f"Usage:\n• /perm <user_id>\n• /perm <user_id> <{feat_keys}> <on|off>"
        )
        return
    try:
        target_id = int(context.args[0])
    except ValueError:
        await update.message.reply_text("❌ Invalid numeric User ID.")
        return

    if is_admin(target_id) or target_id in ALLOWED_ENV_USER_IDS:
        await update.message.reply_text(
            "ℹ️ Admins and ALLOWED_USER_IDS always have all features enabled."
        )
        return

    if len(context.args) >= 3:
        feat = context.args[1].strip().lower()
        state_str = context.args[2].strip().lower()
        if feat not in DEFAULT_USER_PERMISSIONS:
            valid = ", ".join(DEFAULT_USER_PERMISSIONS.keys())
            await update.message.reply_text(f"❌ Unknown feature `{feat}`. Valid: {valid}")
            return
        if state_str not in ("on", "true", "1", "yes", "enable", "off", "false", "0", "no", "disable"):
            await update.message.reply_text("❌ State must be `on` or `off`.")
            return
        enabled = state_str in ("on", "true", "1", "yes", "enable")
        entry = set_user_permission(target_id, feat, enabled, user.id)
        if not entry:
            await update.message.reply_text("⚠️ User ID is not in approved users list. Approve them first.")
            return
        actor_name = html_lib.escape(_user_meta(user)["full_name"])
        card_html = _format_permissions_card_html(
            target_id,
            entry,
            actor_line=f"• <b>Updated by:</b> {actor_name} (<code>{user.id}</code>)",
        )
        await update.message.reply_text(
            card_html,
            parse_mode="HTML",
            reply_markup=_build_permissions_keyboard(target_id, entry["permissions"]),
        )
        return

    entry = get_approved_user_entry(target_id)
    if not entry:
        await update.message.reply_text("⚠️ User ID is not in approved users list. Use /approve first.")
        return
    card_html = _format_permissions_card_html(target_id, entry)
    await update.message.reply_text(
        card_html,
        parse_mode="HTML",
        reply_markup=_build_permissions_keyboard(target_id, entry["permissions"]),
    )


async def approve_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    if not user or not is_admin(user.id):
        await update.message.reply_text("⛔ Admin only command.")
        return
    if not context.args:
        await update.message.reply_text("Usage: /approve <user_id>")
        return
    try:
        target_id = int(context.args[0])
    except ValueError:
        await update.message.reply_text("❌ Invalid numeric User ID.")
        return

    entry = approve_user(target_id, user.id)
    await update.message.reply_text(
        f"✅ Approved User ID <code>{target_id}</code> ({html_lib.escape(entry.get('full_name', ''))}).",
        parse_mode="HTML",
        reply_markup=_build_access_keyboard(target_id, "approved"),
    )
    try:
        await context.bot.send_message(
            chat_id=target_id,
            text="✅ <b>Access Approved!</b>\nYou can now use the bot. Send /start to view instructions.",
            parse_mode="HTML",
        )
    except Exception as exc:
        logger.info("Could not notify approved user %s: %s", target_id, exc)


async def revoke_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    if not user or not is_admin(user.id):
        await update.message.reply_text("⛔ Admin only command.")
        return
    if not context.args:
        await update.message.reply_text("Usage: /revoke <user_id>")
        return
    try:
        target_id = int(context.args[0])
    except ValueError:
        await update.message.reply_text("❌ Invalid numeric User ID.")
        return
    if is_admin(target_id):
        await update.message.reply_text("⚠️ Cannot revoke an administrator configured in ADMIN_USER_ID.")
        return

    revoke_user(target_id, user.id)
    await update.message.reply_text(
        f"🚫 Revoked access for User ID <code>{target_id}</code>.",
        parse_mode="HTML",
    )
    try:
        await context.bot.send_message(
            chat_id=target_id,
            text="🚫 Your access to this bot has been revoked by the administrator.",
        )
    except Exception as exc:
        logger.info("Could not notify revoked user %s: %s", target_id, exc)


async def _handle_access_callback(query, context: ContextTypes.DEFAULT_TYPE):
    actor = query.from_user
    if not actor or not is_admin(actor.id):
        await query.answer("⛔ Admin only.", show_alert=True)
        return

    parts = query.data.split(":")
    action = parts[0]
    raw_id = parts[1] if len(parts) > 1 else ""
    extra = parts[2] if len(parts) > 2 else ""

    if action == "access_users":
        text_html, markup = _build_users_manager_content()
        await query.edit_message_text(
            text_html,
            parse_mode="HTML",
            reply_markup=markup,
        )
        await query.answer()
        return

    try:
        target_id = int(raw_id)
    except ValueError:
        await query.answer("❌ Invalid user ID.", show_alert=True)
        return

    actor_name = html_lib.escape(_user_meta(actor)["full_name"])

    if action == "access_approve":
        entry = approve_user(target_id, actor.id)
        updated_html = _format_user_card_html(
            "✅ <b>Access Approved</b>",
            user_id=target_id,
            full_name=entry.get("full_name", ""),
            username=entry.get("username", ""),
            timestamp_label="Approved at",
            timestamp_val=entry["approved_at"],
            actor_line=f"• <b>Approved by:</b> {actor_name} (<code>{actor.id}</code>)",
        )
        await query.edit_message_text(
            updated_html,
            parse_mode="HTML",
            reply_markup=_build_access_keyboard(target_id, "approved"),
        )
        await query.answer(f"✅ Approved {target_id}")
        try:
            await context.bot.send_message(
                chat_id=target_id,
                text=(
                    "✅ <b>Access Approved!</b>\n"
                    "You can now use the bot. Send /start to view instructions or upload your Excel/ZIP files."
                ),
                parse_mode="HTML",
            )
        except Exception as exc:
            logger.info("Could not notify approved user %s: %s", target_id, exc)

    elif action == "access_deny":
        entry = deny_user(target_id, actor.id)
        updated_html = _format_user_card_html(
            "❌ <b>Access Denied</b>",
            user_id=target_id,
            full_name=entry.get("full_name", ""),
            username=entry.get("username", ""),
            timestamp_label="Denied at",
            timestamp_val=entry["denied_at"],
            actor_line=f"• <b>Denied by:</b> {actor_name} (<code>{actor.id}</code>)",
        )
        await query.edit_message_text(
            updated_html,
            parse_mode="HTML",
            reply_markup=_build_access_keyboard(target_id, "denied"),
        )
        await query.answer(f"❌ Denied {target_id}")
        try:
            await context.bot.send_message(
                chat_id=target_id,
                text="⛔ <b>Access Denied</b>\nYour request to use this bot was declined by the administrator.",
                parse_mode="HTML",
            )
        except Exception as exc:
            logger.info("Could not notify denied user %s: %s", target_id, exc)

    elif action == "access_revoke":
        if is_admin(target_id):
            await query.answer("⚠️ Cannot revoke an admin.", show_alert=True)
            return
        entry = revoke_user(target_id, actor.id)
        updated_html = _format_user_card_html(
            "🚫 <b>Access Revoked</b>",
            user_id=target_id,
            full_name=entry.get("full_name", ""),
            username=entry.get("username", ""),
            timestamp_label="Revoked at",
            timestamp_val=entry["revoked_at"],
            actor_line=f"• <b>Revoked by:</b> {actor_name} (<code>{actor.id}</code>)",
        )
        await query.edit_message_text(
            updated_html,
            parse_mode="HTML",
            reply_markup=_build_access_keyboard(target_id, "revoked"),
        )
        await query.answer(f"🚫 Revoked {target_id}")
        try:
            await context.bot.send_message(
                chat_id=target_id,
                text="🚫 Your access to this bot has been revoked by the administrator.",
            )
        except Exception as exc:
            logger.info("Could not notify revoked user %s: %s", target_id, exc)

    elif action == "access_perms":
        entry = get_approved_user_entry(target_id)
        if not entry:
            await query.answer("⚠️ User is no longer approved.", show_alert=True)
            return
        card_html = _format_permissions_card_html(target_id, entry)
        await query.edit_message_text(
            card_html,
            parse_mode="HTML",
            reply_markup=_build_permissions_keyboard(target_id, entry["permissions"]),
        )
        await query.answer()

    elif action == "access_toggle":
        entry, new_val = toggle_user_permission(target_id, extra, actor.id)
        if not entry:
            await query.answer("⚠️ Invalid feature or user not approved.", show_alert=True)
            return
        card_html = _format_permissions_card_html(
            target_id,
            entry,
            actor_line=f"• <b>Updated by:</b> {actor_name} (<code>{actor.id}</code>)",
        )
        await query.edit_message_text(
            card_html,
            parse_mode="HTML",
            reply_markup=_build_permissions_keyboard(target_id, entry["permissions"]),
        )
        feat_label = FEATURE_LABELS.get(extra, extra)
        await query.answer(f"{'✅ Enabled' if new_val else '❌ Disabled'} {feat_label}")

    elif action == "access_all":
        enabled = extra == "1"
        entry = set_all_user_permissions(target_id, enabled, actor.id)
        if not entry:
            await query.answer("⚠️ User is no longer approved.", show_alert=True)
            return
        card_html = _format_permissions_card_html(
            target_id,
            entry,
            actor_line=f"• <b>Updated by:</b> {actor_name} (<code>{actor.id}</code>)",
        )
        await query.edit_message_text(
            card_html,
            parse_mode="HTML",
            reply_markup=_build_permissions_keyboard(target_id, entry["permissions"]),
        )
        await query.answer("✅ All enabled" if enabled else "❌ All disabled")

    elif action == "access_card":
        entry = get_approved_user_entry(target_id)
        if not entry:
            await query.answer("⚠️ User is no longer approved.", show_alert=True)
            return
        updated_html = _format_user_card_html(
            "✅ <b>Approved User</b>",
            user_id=target_id,
            full_name=entry.get("full_name", ""),
            username=entry.get("username", ""),
            timestamp_label="Approved at",
            timestamp_val=entry.get("approved_at", "—"),
            actor_line=f"• <b>Features:</b> {html_lib.escape(_format_permissions_summary(entry.get('permissions')))}",
        )
        await query.edit_message_text(
            updated_html,
            parse_mode="HTML",
            reply_markup=_build_access_keyboard(target_id, "approved"),
        )
        await query.answer()


async def button_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    if query.data and query.data.startswith("access_"):
        await _handle_access_callback(query, context)
        return

    user = query.from_user
    if not user or not is_authorized_user(user.id):
        await query.answer("🔒 Unauthorized. Send /start to request access.", show_alert=True)
        return

    session = get_user_session(context)
    session["user_id"] = user.id
    perms = get_user_permissions(user.id)

    if query.data == "toggle_summary":
        if not perms.get("merge", False) or not perms.get("summary", False):
            await query.answer("⛔ You do not have permission to toggle Summary Tabs.", show_alert=True)
            return
        session["include_summary"] = not session["include_summary"]
        await query.edit_message_reply_markup(
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=session.get("sup_top_n", 5),
                permissions=perms,
            )
        )
        await query.answer()

    elif query.data in ("set_top_3", "set_top_5", "set_top_7"):
        if not perms.get("buffer", False) or not perms.get("flowchart", False):
            await query.answer("⛔ You do not have permission for Buffer List controls.", show_alert=True)
            return
        new_top_n = int(query.data.split("_")[-1])
        session["sup_top_n"] = new_top_n
        await query.edit_message_reply_markup(
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=bool(session.get("fake_list")),
                sup_top_n=new_top_n,
                permissions=perms,
            )
        )
        await query.answer()

    elif query.data == "clear_fake_list":
        if not perms.get("buffer", False):
            await query.answer("⛔ You do not have permission for Buffer List.", show_alert=True)
            return
        session["fake_list"] = []
        await query.edit_message_reply_markup(
            reply_markup=get_action_keyboard(
                session["include_summary"],
                has_fake_list=False,
                sup_top_n=session.get("sup_top_n", 5),
                permissions=perms,
            )
        )
        await query.answer("⚪ Buffer list cleared.", show_alert=False)

    elif query.data == "clear_queue":
        cleanup_user_session(context)
        await query.edit_message_text("🗑️ All queued files cleared. Send new Excel or ZIP files anytime.")
        await query.answer()

    elif query.data == "merge_now":
        if not perms.get("merge", False):
            await query.answer("⛔ You do not have permission for 🚀 Merge Excel.", show_alert=True)
            return
        await query.answer()
        await execute_merge(query.message.chat_id, context, query.message, user_id=user.id)

    elif query.data == "export_flowchart":
        if not perms.get("flowchart", False):
            await query.answer("⛔ You do not have permission for 📊 Flowchart PDF.", show_alert=True)
            return
        await query.answer()
        await execute_flowchart(query.message.chat_id, context, query.message, user_id=user.id)


async def post_init(app: Application):
    commands = [
        BotCommand("start", "• Show Instructions"),
        # BotCommand("merge", "• Merge excel files"),
        # BotCommand("flowchart", "• Generate Flowchart PDF"),
        BotCommand("list", "• View queued files"),
        BotCommand("clear", "• Clear all queued files"),
    ]
    await app.bot.set_my_commands(commands)
    await app.bot.set_chat_menu_button(menu_button=MenuButtonCommands())


def main():
    app = (
        Application.builder()
        .token(BOT_TOKEN)
        .connect_timeout(30)
        .read_timeout(60)
        .write_timeout(120)
        .pool_timeout(30)
        .post_init(post_init)
        .build()
    )

    app.add_handler(CommandHandler("start", start_command))
    app.add_handler(CommandHandler("help", start_command))
    app.add_handler(CommandHandler("list", list_command))
    app.add_handler(CommandHandler("clear", clear_command))
    app.add_handler(CommandHandler("merge", merge_command))
    app.add_handler(CommandHandler("flowchart", flowchart_command))
    app.add_handler(CommandHandler("users", users_command))
    app.add_handler(CommandHandler("perm", perm_command))
    app.add_handler(CommandHandler("approve", approve_command))
    app.add_handler(CommandHandler("revoke", revoke_command))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(CallbackQueryHandler(button_callback))

    print("Bot is running...")
    app.run_polling()


if __name__ == "__main__":
    main()
