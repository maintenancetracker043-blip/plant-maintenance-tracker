from __future__ import annotations

import hashlib
import hmac
import io
import json
import math
import re
import threading
import uuid
from datetime import date, datetime, time, timedelta
from typing import Any
from zoneinfo import ZoneInfo

import gspread
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st
from google.oauth2.service_account import Credentials

try:
    import openpyxl  # noqa: F401
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

# ---------------------------------------------------------------------------
# 1. Config & constants
# ---------------------------------------------------------------------------
def now_local() -> datetime:
    return datetime.now(ZoneInfo("Asia/Colombo"))


def today_local() -> date:
    return now_local().date()


CATEGORIES = ["Bearing", "Motor", "Pulley", "Belt", "Sprocket", "Chain"]
REPAIR_TYPES = ["PM", "Breakdown", "Replacement", "Greasing", "Alignment"]
PM_EXTRA_TYPES = ["Greasing", "Alignment"]
STATUSES = ["Overdue", "Due Soon", "OK", "Unknown"]

PRODUCTION_LINES = ["Line 1", "Line 2", "Line 3", "Line 4"]
FLOWRATE_TANKS = [
    "Acid Rinse",
    "Alkaline Rinse",
    "Hot Rinse 1",
    "Hot Rinse 2",
    "Pre-Leach 1",
    "Pre-Leach 2",
    "Pre-Leach 3",
    "Pre-Leach 4",
    "Pre-Leach 5",
    "Cooling Tank 1",
    "Cooling Tank 2",
    "CHL Rinse 1",
    "CHL Rinse 2",
    "CHL Rinse 3",
]
DEFAULT_TANK_SPECS: dict[str, float] = {t: 0.0 for t in FLOWRATE_TANKS}
CORRECTIVE_ACTIONS = ["Accept", "Adjust"]

DUE_SOON_DAYS = 7
MAX_INTERVAL_DAYS = 36500
MIN_DATE = date(1990, 1, 1)
MAX_DATE = date(2100, 12, 31)

FIELDS = [
    "unit",
    "sub_unit",
    "category",
    "size_spec",
    "quantity",
    "last_repair_date",
    "interval_days",
    "repair_type",
    "technician",
    "supervisor",
    "start_time",
    "end_time",
    "std_mins",
    "actual_mins",
    "scheduled_due_date",
    "days_early",
    "early_repair_note",
]

LABELS = {
    "scheduled_due_date": "Scheduled Due Date",
    "days_early": "Days Early",
    "early_repair_note": "Early Repair Note",
    "unit": "Unit",
    "sub_unit": "Sub-Unit",
    "category": "Category",
    "size_spec": "Size / Spec",
    "quantity": "Quantity",
    "last_repair_date": "Last Repair Date",
    "interval_days": "Interval (days)",
    "repair_type": "Repair Type",
    "technician": "Technician",
    "supervisor": "Supervisor",
    "start_time": "Start Time",
    "end_time": "End Time",
    "std_mins": "Standard Time (min)",
    "actual_mins": "Actual Time (min)",
}

TEXT_REQUIRED = ["unit", "sub_unit", "size_spec", "technician"]

DISPLAY_COLUMNS = [
    "id",
    "unit",
    "sub_unit",
    "category",
    "size_spec",
    "quantity",
    "last_repair_date",
    "interval_days",
    "next_repair_date",
    "status",
    "repair_type",
    "technician",
    "supervisor",
    "start_time",
    "end_time",
    "std_mins",
    "actual_mins",
    "extra_mins",
    "scheduled_due_date",
    "days_early",
    "early_repair_note",
]

STATUS_STYLES = {
    "Overdue": "background-color: #f8d7da; color: #721c24;",
    "Due Soon": "background-color: #fff3cd; color: #856404;",
}
STATUS_ICONS = {"Overdue": "🔴", "Due Soon": "🟡", "OK": "🟢", "Unknown": "⚪"}
STATUS_COLORS = {
    "Overdue": "#d9534f",
    "Due Soon": "#f0ad4e",
    "OK": "#5cb85c",
    "Unknown": "#9aa5b1",
}
PERIOD_COLORS = ["#9aa5b1", "#1f77b4"]

HOTSPOT_PERIODS = {
    "All time": None,
    "Last 30 days": 30,
    "Last 90 days": 90,
    "Last 180 days": 180,
    "Last 365 days": 365,
}
WINDOW_OPTIONS = {
    "Last 7 days vs previous 7 days": 7,
    "Last 14 days vs previous 14 days": 14,
    "Last 30 days vs previous 30 days": 30,
    "Last 90 days vs previous 90 days": 90,
    "Custom window…": None,
}


# ---------------------------------------------------------------------------
# 2. Validation helpers
# ---------------------------------------------------------------------------
class ValidationError(ValueError):
    def __init__(self, errors: list[str]):
        super().__init__("; ".join(errors))
        self.errors = errors


def _to_int(value: Any) -> int | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(number) or number != int(number):
        return None
    return int(number)


def _to_float(value: Any) -> float | None:
    if isinstance(value, str) and ":" in value.strip():
        parts = value.strip().split(":")
        try:
            nums = [float(p) for p in parts]
        except ValueError:
            return None
        if len(nums) == 3:
            return nums[0] * 60.0 + nums[1] + nums[2] / 60.0
        if len(nums) == 2:
            return nums[0] + nums[1] / 60.0
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def _to_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return datetime.strptime(str(value).strip(), "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return None


def _format_time_str(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, datetime):
        return value.strftime("%H:%M")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    s = str(value).strip()
    for fmt in ("%H:%M:%S", "%H:%M", "%I:%M %p", "%I:%M:%S %p"):
        try:
            return datetime.strptime(s, fmt).strftime("%H:%M")
        except ValueError:
            continue
    return s


def calc_duration_mins(start_val: Any, end_val: Any) -> float | None:
    st_txt = _format_time_str(start_val)
    en_txt = _format_time_str(end_val)
    if not st_txt or not en_txt:
        return None
    try:
        t1 = datetime.strptime(st_txt, "%H:%M")
        t2 = datetime.strptime(en_txt, "%H:%M")
    except ValueError:
        return None
    if t2 < t1:
        t2 += timedelta(days=1)
    return round((t2 - t1).total_seconds() / 60.0, 1)


def validate_record(raw: dict[str, Any]) -> dict[str, Any]:
    errors: list[str] = []
    clean: dict[str, Any] = {}

    for field in TEXT_REQUIRED:
        text = str(raw.get(field) or "").strip()
        if not text:
            errors.append(f"{LABELS[field]} is required.")
        clean[field] = text

    clean["supervisor"] = _cell_text(raw.get("supervisor"))
    clean["start_time"] = _format_time_str(raw.get("start_time"))
    clean["end_time"] = _format_time_str(raw.get("end_time"))

    category = raw.get("category")
    if category not in CATEGORIES:
        errors.append(f"Category must be one of: {', '.join(CATEGORIES)}.")
    clean["category"] = category

    repair_type = raw.get("repair_type")
    if repair_type not in REPAIR_TYPES:
        errors.append(f"Repair Type must be one of: {', '.join(REPAIR_TYPES)}.")
    clean["repair_type"] = repair_type

    quantity = _to_int(raw.get("quantity"))
    if quantity is None or quantity < 0:
        errors.append("Quantity must be a whole number ≥ 0.")
    clean["quantity"] = quantity

    interval = _to_int(raw.get("interval_days"))
    if interval is None or not (1 <= interval <= MAX_INTERVAL_DAYS):
        errors.append(f"Interval must be a whole number between 1 and {MAX_INTERVAL_DAYS}.")
    clean["interval_days"] = interval

    std_num = _to_float(raw.get("std_mins"))
    if std_num is None or std_num < 0:
        errors.append(f"{LABELS['std_mins']} must be a number ≥ 0.")
    clean["std_mins"] = std_num

    raw_actual = raw.get("actual_mins")
    auto_dur = calc_duration_mins(clean["start_time"], clean["end_time"])
    if _is_blank(raw_actual) and auto_dur is not None:
        actual_num = auto_dur
    else:
        actual_num = _to_float(raw_actual)
        if actual_num is None or actual_num < 0:
            errors.append(f"{LABELS['actual_mins']} must be a number ≥ 0.")
        elif (actual_num is None or actual_num == 0.0) and auto_dur is not None:
            actual_num = auto_dur
    clean["actual_mins"] = actual_num

    last_date = _to_date(raw.get("last_repair_date"))
    if last_date is None:
        errors.append("Last Repair Date must be a valid date (YYYY-MM-DD).")
    elif not (MIN_DATE <= last_date <= MAX_DATE):
        errors.append(f"Last Repair Date must be between {MIN_DATE} and {MAX_DATE}.")
        last_date = None
    clean["last_repair_date"] = last_date.isoformat() if last_date else None

    due = _cell_date(raw.get("scheduled_due_date"))
    supplied = raw.get("days_early")
    if not _is_blank(raw.get("scheduled_due_date")) and due is None:
        errors.append("Invalid scheduled due date.")
    if due is None and not _is_blank(supplied):
        n = _to_int(supplied)
        if n is None or not 0 <= n <= MAX_INTERVAL_DAYS:
            errors.append("Days early must be a nonnegative whole number.")
        elif last_date and n:
            due = last_date + timedelta(days=n)
    clean["scheduled_due_date"] = due.isoformat() if due else ""
    clean["days_early"] = max(0, (due - last_date).days) if due and last_date else ""
    clean["early_repair_note"] = _cell_text(raw.get("early_repair_note"))
    if errors:
        raise ValidationError(errors)
    return clean


# ---------------------------------------------------------------------------
# 3. Database layer (Maintenance + Utility Backup Google Sheet)
# ---------------------------------------------------------------------------
@st.cache_resource
def gspread_client():
    creds = Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]),
        scopes=[
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive",
        ],
    )
    return gspread.authorize(creds)


@st.cache_resource
def connection():
    client = gspread_client()
    name = st.secrets["SHEET_NAME"]
    book = client.open_by_url(name) if name.startswith("https://") else client.open(name)
    return book.worksheet(st.secrets.get("WORKSHEET_NAME", "Form responses 1")), threading.RLock()


@st.cache_resource
def utility_connection():
    client = gspread_client()
    name = st.secrets.get("UTILITY_SHEET_NAME", "Lalan Utility Readings DB")
    book = client.open_by_url(name) if name.startswith("https://") else client.open(name)
    ws_name = st.secrets.get("UTILITY_WORKSHEET_NAME", "Readings")
    try:
        ws = book.worksheet(ws_name)
    except gspread.WorksheetNotFound:
        ws = book.add_worksheet(title=ws_name, rows=1000, cols=15)
    return ws, threading.RLock()


STORE = ["id"] + FIELDS + ["deleted"]
UTILITY_STORE = [
    "id",
    "reading_date",
    "reading_time",
    "meter_point",
    "utility_type",
    "reading_value",
    "flowrate_value",
    "unit",
    "operator",
    "notes",
    "recorded_at",
    "deleted",
]


def snapshot():
    ws, _ = connection()
    rows = ws.get_all_values()
    headers = rows[0] if rows else []
    mapping = auto_map_columns(headers)
    cols = {f: headers.index(h) + 1 for f, h in mapping.items() if h is not None}
    for f in ["id", "deleted"]:
        matches = [i + 1 for i, h in enumerate(headers) if _norm(h) == f]
        if matches:
            cols[f] = matches[0]
    missing = [f for f in STORE if f not in cols]
    if missing:
        start = len(headers) + 1
        if ws.col_count < len(headers) + len(missing):
            ws.add_cols(len(headers) + len(missing) - ws.col_count)
        ws.update(
            range_name=f"{gspread.utils.rowcol_to_a1(1, start)}:{gspread.utils.rowcol_to_a1(1, start + len(missing) - 1)}",
            values=[missing],
        )
        for i, f in enumerate(missing, start):
            cols[f] = i
        headers += missing
    result = []
    updates = []
    seen = set()
    for i, row in enumerate(rows[1:], 2):
        if not any(row):
            continue
        rec = {f: row[c - 1] if c <= len(row) else "" for f, c in cols.items()}
        if not rec["id"] or rec["id"] in seen:
            rec["id"] = uuid.uuid4().hex
            updates.append({"range": gspread.utils.rowcol_to_a1(i, cols["id"]), "values": [[rec["id"]]]})
        seen.add(rec["id"])
        if rec["deleted"].lower() not in ("true", "1", "yes"):
            result.append((i, rec))
    if updates:
        ws.batch_update(updates, value_input_option="RAW")
    return ws, cols, result


@st.cache_data(ttl=30)
def raw_data():
    with connection()[1]:
        return pd.DataFrame([r for _, r in snapshot()[2]], columns=STORE)


def load_data(today=None):
    raw = raw_data()
    for f in ["category", "repair_type"]:
        raw[f] = raw[f].map(lambda v: _canon(v, CATEGORIES if f == "category" else REPAIR_TYPES))
    for f in ["last_repair_date", "scheduled_due_date"]:
        raw[f] = raw[f].map(_cell_date)
    return compute_fields(raw, today)


def insert_records(records):
    clean = [validate_record(r) for r in records]
    if not clean:
        return 0
    with connection()[1]:
        ws, cols, _ = snapshot()
        rows = []
        for rec in clean:
            row = [""] * max(cols.values())
            rec = {**rec, "id": uuid.uuid4().hex}
            for f, v in rec.items():
                row[cols[f] - 1] = v
            rows.append(row)
        ws.append_rows(rows, value_input_option="RAW", insert_data_option="INSERT_ROWS")
        raw_data.clear()
    return len(rows)


def insert_record(data):
    insert_records([data])
    return "new"


def change_record(rid, payload, expected=None):
    with connection()[1]:
        ws, cols, records = snapshot()
        for i, rec in records:
            if rec["id"] != str(rid):
                continue
            if expected is not None and rec != expected:
                raise ValueError("Record changed by another user. Refresh and reopen it.")
            ws.batch_update(
                [{"range": gspread.utils.rowcol_to_a1(i, cols[f]), "values": [[v]]} for f, v in payload.items()],
                value_input_option="RAW",
            )
            raw_data.clear()
            return True
    return False


def update_record(record_id, data):
    return change_record(record_id, validate_record(data))


def delete_record(record_id):
    return change_record(record_id, {"deleted": "TRUE"})


def get_record(record_id):
    with connection()[1]:
        return next((r for _, r in snapshot()[2] if r["id"] == str(record_id)), None)


def utility_snapshot():
    ws, _ = utility_connection()
    rows = ws.get_all_values()
    headers = rows[0] if rows else []
    cols = {}
    for f in UTILITY_STORE:
        matches = [i + 1 for i, h in enumerate(headers) if _norm(h) == f]
        if matches:
            cols[f] = matches[0]
    missing = [f for f in UTILITY_STORE if f not in cols]
    if missing:
        start = len(headers) + 1
        if ws.col_count < len(headers) + len(missing):
            ws.add_cols(len(headers) + len(missing) - ws.col_count)
        ws.update(
            range_name=f"{gspread.utils.rowcol_to_a1(1, start)}:{gspread.utils.rowcol_to_a1(1, start + len(missing) - 1)}",
            values=[missing],
        )
        for i, f in enumerate(missing, start):
            cols[f] = i
    result = []
    for i, row in enumerate(rows[1:], 2):
        if not any(row):
            continue
        rec = {f: row[c - 1] if c <= len(row) else "" for f, c in cols.items()}
        if rec.get("deleted", "").lower() not in ("true", "1", "yes"):
            result.append((i, rec))
    return ws, cols, result


def _parse_utility_notes(raw_notes: Any) -> dict[str, Any]:
    txt = str(raw_notes or "").strip()
    if txt.startswith("{"):
        try:
            parsed = json.loads(txt)
            if isinstance(parsed, dict):
                return parsed
        except Exception:
            pass
    return {"remark": txt}


@st.cache_data(ttl=20)
def load_utility_data() -> pd.DataFrame:
    with utility_connection()[1]:
        df = pd.DataFrame([r for _, r in utility_snapshot()[2]], columns=UTILITY_STORE)
    if df.empty:
        return df
    df["reading_value"] = pd.to_numeric(df["reading_value"], errors="coerce")
    df["flowrate_value"] = pd.to_numeric(df["flowrate_value"], errors="coerce")
    df["meta"] = df["notes"].map(_parse_utility_notes)
    df["sub_module"] = df.apply(
        lambda r: r["meta"].get("sub_module")
        or ("Flowrate" if "flow" in str(r.get("utility_type", "")).lower() else "Utility"),
        axis=1,
    )
    df["production_line"] = df.apply(
        lambda r: r["meta"].get("production_line") or r.get("meter_point", ""),
        axis=1,
    )
    df["glove_type"] = df["meta"].map(lambda m: m.get("glove_type", ""))
    df["remark"] = df["meta"].map(lambda m: m.get("remark", ""))
    df["tank_rows"] = df["meta"].map(lambda m: m.get("tank_rows", []))
    df["dt_sort"] = pd.to_datetime(
        df["reading_date"].astype(str) + " " + df["reading_time"].astype(str),
        errors="coerce",
    )
    df = df.sort_values(["dt_sort", "recorded_at"], ascending=[False, False]).reset_index(drop=True)
    return df


def insert_utility_entry(
    sub_module: str,
    reading_date: str,
    reading_time: str,
    meter_point: str,
    utility_type: str,
    reading_value: float,
    flowrate_value: float,
    unit: str,
    operator: str,
    meta_payload: dict[str, Any] | None = None,
) -> None:
    payload = {"sub_module": sub_module, **(meta_payload or {})}
    with utility_connection()[1]:
        ws, cols, _ = utility_snapshot()
        row = [""] * max(cols.values())
        full_rec = {
            "id": uuid.uuid4().hex[:10],
            "reading_date": reading_date,
            "reading_time": reading_time,
            "meter_point": meter_point,
            "utility_type": utility_type,
            "reading_value": reading_value,
            "flowrate_value": flowrate_value,
            "unit": unit,
            "operator": operator,
            "notes": json.dumps(payload, ensure_ascii=False),
            "recorded_at": now_local().strftime("%Y-%m-%d %H:%M:%S"),
            "deleted": "",
        }
        for f, v in full_rec.items():
            if f in cols:
                row[cols[f] - 1] = v
        ws.append_rows([row], value_input_option="RAW", insert_data_option="INSERT_ROWS")
        load_utility_data.clear()


def delete_utility_reading(rid: str) -> bool:
    with utility_connection()[1]:
        ws, cols, records = utility_snapshot()
        for i, rec in records:
            if rec["id"] == str(rid):
                ws.update_cell(i, cols["deleted"], "TRUE")
                load_utility_data.clear()
                return True
    return False


# ---------------------------------------------------------------------------
# 4. Calculation helpers (Maintenance — Unchanged)
# ---------------------------------------------------------------------------
def compute_status(next_date: date | None, today: date | None = None) -> str:
    if next_date is None:
        return "Unknown"
    today = today or today_local()
    if next_date < today:
        return "Overdue"
    if next_date <= today + timedelta(days=DUE_SOON_DAYS):
        return "Due Soon"
    return "OK"


def compute_fields(raw: pd.DataFrame, today: date | None = None) -> pd.DataFrame:
    df = raw.copy()
    today_ts = pd.Timestamp(today or today_local()).normalize()

    for col in ("supervisor", "start_time", "end_time"):
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str).str.strip()

    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce").fillna(0).astype(int)
    interval = pd.to_numeric(df["interval_days"], errors="coerce")
    df["interval_days"] = interval.round().astype("Int64")
    for col in ("std_mins", "actual_mins"):
        if col not in df.columns:
            df[col] = 0.0
        parsed = df[col].map(_to_float)
        df[col] = pd.to_numeric(parsed, errors="coerce").fillna(0.0).astype(float)

    for idx_row, r in df.iterrows():
        if float(r["actual_mins"]) <= 0.0:
            dur = calc_duration_mins(r["start_time"], r["end_time"])
            if dur is not None and dur > 0:
                df.at[idx_row, "actual_mins"] = float(dur)

    df["last_repair_date"] = pd.to_datetime(
        df["last_repair_date"], format="%Y-%m-%d", errors="coerce"
    )
    safe_interval = interval.where(interval.between(1, MAX_INTERVAL_DAYS) & (interval % 1 == 0))
    df["next_repair_date"] = df["last_repair_date"] + pd.to_timedelta(safe_interval, unit="D")

    nxt = df["next_repair_date"]
    df["status"] = np.where(
        nxt.isna(),
        "Unknown",
        np.where(
            nxt < today_ts,
            "Overdue",
            np.where(nxt <= today_ts + pd.Timedelta(days=DUE_SOON_DAYS), "Due Soon", "OK"),
        ),
    )
    df["extra_mins"] = (df["actual_mins"] - df["std_mins"]).round(2)
    df["scheduled_due_date"] = pd.to_datetime(df["scheduled_due_date"], errors="coerce")
    inferred = df["last_repair_date"] + pd.to_timedelta(
        pd.to_numeric(df["days_early"], errors="coerce").clip(0, MAX_INTERVAL_DAYS), unit="D"
    )
    df["scheduled_due_date"] = df["scheduled_due_date"].fillna(inferred)
    df["days_early"] = (df["scheduled_due_date"] - df["last_repair_date"]).dt.days.clip(lower=0).astype("Int64")
    return df


def apply_filters(
    df: pd.DataFrame,
    unit: str = "All",
    sub_unit: str = "All",
    category: str = "All",
    keyword: str = "",
    status: str = "All",
    date_from: date | None = None,
    date_to: date | None = None,
    supervisor: str = "All",
) -> pd.DataFrame:
    out = df
    if unit != "All":
        out = out[out["unit"] == unit]
    if sub_unit != "All":
        out = out[out["sub_unit"] == sub_unit]
    if category != "All":
        out = out[out["category"] == category]
    if status != "All":
        out = out[out["status"] == status]
    if supervisor != "All" and "supervisor" in out.columns:
        out = out[out["supervisor"] == supervisor]
    if date_from is not None and date_to is not None:
        d = out["last_repair_date"]
        out = out[(d >= pd.Timestamp(date_from)) & (d <= pd.Timestamp(date_to))]
    keyword = (keyword or "").strip()
    if keyword:
        mask = pd.Series(False, index=out.index)
        for col in ("size_spec", "technician", "supervisor", "repair_type", "unit", "sub_unit"):
            if col in out.columns:
                mask |= out[col].astype(str).str.contains(keyword, case=False, regex=False, na=False)
        out = out[mask]
    return out


def to_display(df: pd.DataFrame) -> pd.DataFrame:
    out = df[DISPLAY_COLUMNS].copy()
    for col in ("last_repair_date", "next_repair_date", "scheduled_due_date"):
        out[col] = out[col].dt.strftime("%Y-%m-%d").fillna("")
    out["std_mins"] = out["std_mins"].round(1)
    out["actual_mins"] = out["actual_mins"].round(1)
    out["extra_mins"] = out["extra_mins"].round(1)
    return out.reset_index(drop=True)


def highlight_rows(row: pd.Series) -> list[str]:
    extra = row.get("extra_mins", row.get("avg_extra", 0))
    style = (
        "background-color:#dcfce7;color:#166534"
        if extra < 0
        else "background-color:#fee2e2;color:#991b1b"
        if extra > 0
        else ""
    )
    return [
        STATUS_STYLES.get(row.get("status"), "")
        if c == "status"
        else style
        if c in ("actual_mins", "extra_mins", "avg_extra", "avg_actual")
        else ""
        for c in row.index
    ]


def is_na(value: Any) -> bool:
    try:
        return value is None or bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def fmt_num(value: Any, digits: int = 1, suffix: str = "") -> str:
    return "N/A" if is_na(value) else f"{value:,.{digits}f}{suffix}"


def fmt_pct(value: Any, signed: bool = True) -> str:
    if is_na(value):
        return "N/A"
    return f"{value:+.1f}%" if signed else f"{value:.1f}%"


def fmt_delta(diff: float, digits: int = 0) -> str:
    if abs(diff) < 10 ** (-digits) / 2:
        return "0"
    return f"{diff:+,.{digits}f}"


def pm_scope(df: pd.DataFrame, include_extra: list[str]) -> pd.DataFrame:
    return df[df["repair_type"].isin(["PM"] + list(include_extra))]


def pm_kpis(scope: pd.DataFrame) -> dict[str, Any]:
    total = len(scope)
    overdue = int((scope["status"] == "Overdue").sum())
    due_soon = int((scope["status"] == "Due Soon").sum())
    known = int((scope["status"] != "Unknown").sum())
    compliance = ((known - overdue) / known * 100) if known else None
    return {
        "total": total,
        "overdue": overdue,
        "due_soon": due_soon,
        "compliance": compliance,
        "avg_actual": float(scope["actual_mins"].mean()) if total else None,
        "avg_std": float(scope["std_mins"].mean()) if total else None,
    }


HOTSPOT_COLUMNS = ["rank", "name", "breakdowns", "quantity", "extra_mins", "share_pct"]


def hotspot_table(bd: pd.DataFrame, by: list[str]) -> pd.DataFrame:
    if bd.empty:
        return pd.DataFrame(columns=HOTSPOT_COLUMNS)
    g = bd.groupby(by, as_index=False).agg(
        breakdowns=("id", "count"),
        quantity=("quantity", "sum"),
        extra_mins=("extra_mins", "sum"),
    )
    g["name"] = g[by].astype(str).agg(" › ".join, axis=1)
    total = g["breakdowns"].sum()
    g["share_pct"] = (g["breakdowns"] / total * 100) if total else 0.0
    g = g.sort_values(["breakdowns", "extra_mins"], ascending=[False, False], kind="mergesort").reset_index(drop=True)
    g.insert(0, "rank", range(1, len(g) + 1))
    g["extra_mins"] = g["extra_mins"].round(1)
    g["share_pct"] = g["share_pct"].round(1)
    return g[HOTSPOT_COLUMNS]

def window_bounds(days: int, today: date | None = None) -> tuple[date, date, date, date]:
    today = today or today_local()
    cur_start = today - timedelta(days=days - 1)
    prev_end = cur_start - timedelta(days=1)
    prev_start = prev_end - timedelta(days=days - 1)
    return prev_start, prev_end, cur_start, today


def in_window(df: pd.DataFrame, start: date, end: date) -> pd.DataFrame:
    d = df["last_repair_date"]
    return df[(d >= pd.Timestamp(start)) & (d <= pd.Timestamp(end))]


def improvement_pct(previous: float | None, current: float | None) -> float | None:
    if is_na(previous) or is_na(current) or previous <= 0:
        return None
    return (previous - current) / previous * 100


def compare_periods(
    sub: pd.DataFrame, days: int, extra_all: bool = False, today: date | None = None
) -> dict[str, Any]:
    ps, pe, cs, ce = window_bounds(days, today)

    def stats(window: pd.DataFrame) -> tuple[int, float]:
        bd = window[window["repair_type"] == "Breakdown"]
        extra_src = window if extra_all else bd
        return len(bd), float(extra_src["extra_mins"].sum())

    prev_count, prev_extra = stats(in_window(sub, ps, pe))
    cur_count, cur_extra = stats(in_window(sub, cs, ce))
    return {
        "prev_count": prev_count,
        "cur_count": cur_count,
        "prev_extra": prev_extra,
        "cur_extra": cur_extra,
        "bounds": (ps, pe, cs, ce),
    }


def build_trend(
    sub: pd.DataFrame, days: int, extra_all: bool = False, today: date | None = None
) -> tuple[pd.DataFrame, pd.DataFrame]:
    ps, _pe, cs, ce = window_bounds(days, today)
    bucket_days = 1 if days <= 30 else 7
    n_days = 2 * days
    n_buckets = math.ceil(n_days / bucket_days)
    labels = [(ps + timedelta(days=i * bucket_days)).isoformat() for i in range(n_buckets)]
    columns = ["Previous period", "Current period"]

    window = in_window(sub, ps, ce).copy()
    empty = pd.DataFrame(0.0, index=labels, columns=columns)
    if window.empty:
        return empty.copy(), empty.copy()

    window["period"] = np.where(
        window["last_repair_date"] >= pd.Timestamp(cs), "Current period", "Previous period"
    )
    window["bucket"] = ((window["last_repair_date"] - pd.Timestamp(ps)).dt.days // bucket_days).astype(int)
    bd = window[window["repair_type"] == "Breakdown"]
    extra_src = window if extra_all else bd

    def pivot(frame: pd.DataFrame, how: str) -> pd.DataFrame:
        if frame.empty:
            return empty.copy()
        if how == "count":
            p = frame.groupby(["bucket", "period"]).size().unstack(fill_value=0)
        else:
            p = frame.groupby(["bucket", "period"])["extra_mins"].sum().unstack(fill_value=0)
        p = p.reindex(index=range(n_buckets), columns=columns, fill_value=0).astype(float)
        p.index = labels
        return p

    return pivot(bd, "count"), pivot(extra_src, "extra")


TECH_COLUMNS = [
    "technician",
    "tasks",
    "avg_std",
    "avg_actual",
    "avg_extra",
    "efficiency",
    "base_tasks",
    "recent_tasks",
    "base_eff",
    "recent_eff",
    "improvement",
    "note",
]


def time_efficiency(g: pd.DataFrame) -> float | None:
    total_actual = float(g["actual_mins"].sum())
    if total_actual <= 0:
        return None
    return float(g["std_mins"].sum()) / total_actual * 100


def efficiency_improvement(base: float | None, recent: float | None) -> float | None:
    if is_na(base) or is_na(recent) or base <= 0:
        return None
    return (recent / base - 1) * 100


def tech_summary(
    df: pd.DataFrame,
    mode: str = "half",
    days: int = 30,
    min_tasks: int = 2,
    today: date | None = None,
) -> pd.DataFrame:
    rows = []
    for tech, g in df.groupby("technician"):
        if mode == "period":
            ps, pe, cs, ce = window_bounds(days, today)
            base, recent = in_window(g, ps, pe), in_window(g, cs, ce)
        else:
            dated = g.dropna(subset=["last_repair_date"]).sort_values(
                ["last_repair_date", "id"], kind="mergesort"
            )
            half = len(dated) // 2
            base, recent = dated.iloc[:half], dated.iloc[half:]

        base_eff = recent_eff = improvement = None
        note = ""
        if len(base) >= min_tasks and len(recent) >= min_tasks:
            base_eff, recent_eff = time_efficiency(base), time_efficiency(recent)
            improvement = efficiency_improvement(base_eff, recent_eff)
            if improvement is None:
                note = "Efficiency not computable"
        else:
            note = "Insufficient baseline data"

        rows.append(
            {
                "technician": tech,
                "tasks": len(g),
                "avg_std": float(g["std_mins"].mean()),
                "avg_actual": float(g["actual_mins"].mean()),
                "avg_extra": float(g["extra_mins"].mean()),
                "efficiency": time_efficiency(g),
                "base_tasks": len(base),
                "recent_tasks": len(recent),
                "base_eff": base_eff,
                "recent_eff": recent_eff,
                "improvement": improvement,
                "note": note,
            }
        )
    out = pd.DataFrame(rows, columns=TECH_COLUMNS)
    if not out.empty:
        out = out.sort_values(["tasks", "technician"], ascending=[False, True]).reset_index(drop=True)
    return out


# ---------------------------------------------------------------------------
# 5. Excel / CSV import helpers (Maintenance — Unchanged)
# ---------------------------------------------------------------------------
IMPORT_ALIASES = {
    "unit": ["unit", "area", "machine", "line"],
    "sub_unit": ["sub_unit", "subunit", "component", "equipment"],
    "category": ["category", "component_type"],
    "size_spec": ["size_spec", "size", "spec", "specification", "part_no", "model", "bearing_no"],
    "quantity": ["quantity", "qty", "nos"],
    "last_repair_date": ["last_repair_date", "last_repair", "last_repaired", "repair_date", "date", "last_date"],
    "interval_days": ["interval_days", "interval", "pm_interval", "frequency_days"],
    "repair_type": ["repair_type", "maintenance_type", "work_type", "type"],
    "technician": ["technician", "tech", "mechanic", "done_by"],
    "supervisor": ["supervisor", "sup", "line_supervisor", "shift_supervisor", "overseen_by"],
    "start_time": ["start_time", "repair_start_time", "start", "from_time"],
    "end_time": ["end_time", "repair_end_time", "end", "to_time"],
    "std_mins": ["std_mins", "standard_time_min", "standard_time", "std_time", "standard_minutes"],
    "actual_mins": ["actual_mins", "actual_time_min", "actual_time", "actual_minutes"],
}
NOT_IN_FILE = "— not in file —"


def _norm(text: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "_", str(text).lower()).strip("_")


def auto_map_columns(columns: list[str]) -> dict[str, str | None]:
    normalised = {c: _norm(c) for c in columns}
    used: set[str] = set()
    mapping: dict[str, str | None] = {}
    for field in FIELDS:
        candidates = {_norm(field), _norm(LABELS[field])} | set(IMPORT_ALIASES.get(field, []))
        match = next((c for c in columns if c not in used and normalised[c] in candidates), None)
        mapping[field] = match
        if match:
            used.add(match)
    return mapping


def _is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    return is_na(value)


def _cell_text(value: Any) -> str:
    if _is_blank(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _canon(value: Any, options: list[str]) -> str:
    text = _cell_text(value)
    for option in options:
        if option.lower() == text.lower():
            return option
    return text


def _cell_date(value: Any) -> date | None:
    if _is_blank(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    parsed = _to_date(text)
    if parsed:
        return parsed
    ts = pd.to_datetime(text, errors="coerce", dayfirst=True)
    return None if pd.isna(ts) else ts.date()


def coerce_import_row(raw: dict[str, Any]) -> dict[str, Any]:
    out: dict[str, Any] = {f: _cell_text(raw.get(f)) for f in TEXT_REQUIRED}
    out["supervisor"] = _cell_text(raw.get("supervisor"))
    out["start_time"] = _format_time_str(raw.get("start_time"))
    out["end_time"] = _format_time_str(raw.get("end_time"))
    out["category"] = _canon(raw.get("category"), CATEGORIES)
    out["repair_type"] = _canon(raw.get("repair_type"), REPAIR_TYPES)
    for field in ("quantity", "interval_days", "std_mins", "actual_mins"):
        value = raw.get(field)
        out[field] = None if _is_blank(value) else value
    if out["actual_mins"] is None:
        dur = calc_duration_mins(out["start_time"], out["end_time"])
        if dur is not None:
            out["actual_mins"] = dur
    out["last_repair_date"] = _cell_date(raw.get("last_repair_date"))
    for f in ("scheduled_due_date", "days_early", "early_repair_note"):
        out[f] = raw.get(f)
    return out


def dedupe_key(rec: dict[str, Any]) -> tuple:
    return (
        rec["unit"].lower(),
        rec["sub_unit"].lower(),
        rec["category"],
        rec["size_spec"].lower(),
        rec["last_repair_date"],
        rec["repair_type"],
        rec["technician"].lower(),
    )


def existing_keys():
    return {dedupe_key(r) for r in raw_data().to_dict("records")}


def prepare_import(mapped: pd.DataFrame) -> tuple[list[dict], list[dict], list[dict]]:
    db_keys = existing_keys()
    file_keys: set[tuple] = set()
    valid: list[dict] = []
    dupes: list[dict] = []
    errors: list[dict] = []
    for idx, row in mapped.iterrows():
        row_no = int(idx) + 2
        try:
            clean = validate_record(coerce_import_row(row.to_dict()))
        except ValidationError as exc:
            errors.append({"row": row_no, "issues": "; ".join(exc.errors)})
            continue
        key = dedupe_key(clean)
        if key in db_keys:
            dupes.append({"row": row_no, "record": clean, "reason": "Already in database"})
        elif key in file_keys:
            dupes.append({"row": row_no, "record": clean, "reason": "Repeated earlier in this file"})
        else:
            file_keys.add(key)
            valid.append({"row": row_no, "record": clean, "reason": ""})
    return valid, dupes, errors


def build_mapped(
    upload: pd.DataFrame, mapping: dict[str, str | None], defaults: dict[str, Any]
) -> pd.DataFrame:
    data: dict[str, pd.Series] = {}
    for field in FIELDS:
        col = mapping.get(field)
        if col:
            data[field] = upload[col].astype(object)
        else:
            data[field] = pd.Series([defaults.get(field)] * len(upload), index=upload.index, dtype=object)
    return pd.DataFrame(data, index=upload.index)


def read_upload(uploaded: Any, sheet: str | None = None) -> pd.DataFrame:
    name = uploaded.name.lower()
    data = uploaded.getvalue()
    if name.endswith(".csv"):
        try:
            df = pd.read_csv(io.BytesIO(data), dtype=object, encoding="utf-8-sig")
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(data), dtype=object, encoding="latin-1")
    else:
        df = pd.read_excel(io.BytesIO(data), sheet_name=sheet or 0, engine="openpyxl", dtype=object)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")
    keep = [not (c.startswith("Unnamed") and df[c].isna().all()) for c in df.columns]
    return df.loc[:, keep]


def filter_upload(
    text: pd.DataFrame,
    keyword: str,
    search_cols: list[str],
    filter_col: str | None,
    filter_vals: list[str],
) -> pd.DataFrame:
    out = text
    keyword = (keyword or "").strip()
    if keyword:
        mask = pd.Series(False, index=out.index)
        for col in search_cols:
            mask |= out[col].str.contains(keyword, case=False, regex=False, na=False)
        out = out[mask]
    if filter_col and filter_vals:
        out = out[out[filter_col].isin(filter_vals)]
    return out


def build_template_bytes() -> bytes:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = Workbook()
    ws = wb.active
    ws.title = "Records"
    ws.append(FIELDS)
    ws.append(
        [
            "Mixing Unit",
            "Main Conveyor",
            "Bearing",
            "6205-2RS",
            4,
            today_local(),
            90,
            "PM",
            "A. Perera",
            "Sup. Silva",
            "08:00",
            "08:50",
            45,
            50,
            "",
            "",
            "",
        ]
    )
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    ws.cell(row=2, column=FIELDS.index("last_repair_date") + 1).number_format = "yyyy-mm-dd"
    for i, field in enumerate(FIELDS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = max(14, len(field) + 4)
    ws.freeze_panes = "A2"

    def col(name: str) -> str:
        return get_column_letter(FIELDS.index(name) + 1)

    def add_validation(dv: DataValidation, field: str) -> None:
        dv.add(f"{col(field)}2:{col(field)}2000")
        ws.add_data_validation(dv)

    add_validation(DataValidation(type="list", formula1='"' + ",".join(CATEGORIES) + '"'), "category")
    add_validation(DataValidation(type="list", formula1='"' + ",".join(REPAIR_TYPES) + '"'), "repair_type")
    add_validation(DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0"), "quantity")
    add_validation(DataValidation(type="whole", operator="greaterThanOrEqual", formula1="1"), "interval_days")
    add_validation(DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0"), "std_mins")
    add_validation(DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0"), "actual_mins")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 6. UI helpers & Top Reading Time / Last Checked Banner
# ---------------------------------------------------------------------------
def show_df(data: Any) -> None:
    try:
        st.dataframe(data, hide_index=True, width="stretch")
    except Exception:
        st.dataframe(data, hide_index=True, use_container_width=True)


def bar_chart(data: Any, colors: list[str] | None = None) -> None:
    if colors:
        try:
            st.bar_chart(data, color=colors)
            return
        except Exception:
            pass
    st.bar_chart(data)


def set_flash(kind: str, message: str) -> None:
    st.session_state["_flash"] = (kind, message)


def render_flash() -> None:
    flash = st.session_state.pop("_flash", None)
    if flash:
        kind, message = flash
        {"success": st.success, "error": st.error, "warning": st.warning}.get(kind, st.info)(message)


def format_errors(exc: ValidationError) -> str:
    return "Please fix the following:\n\n" + "\n".join(f"- {e}" for e in exc.errors)


def render_top_reading_banner(maint_df: pd.DataFrame | None = None) -> None:
    current_sl_time = now_local().strftime("%Y-%m-%d %I:%M %p")
    flow_who_when = "No flowrate check yet"
    flow_detail = ""
    util_stamp = "No utility entry yet"

    try:
        u_df = load_utility_data()
        if not u_df.empty:
            latest_any = u_df.iloc[0]
            util_stamp = f"{latest_any.get('reading_date', '')} @ {latest_any.get('reading_time', '')} ({latest_any.get('sub_module', 'Utility')})"

            flow_df = u_df[u_df["sub_module"] == "Flowrate"]
            if not flow_df.empty:
                lf = flow_df.iloc[0]
                who = lf.get("operator") or "—"
                d_str = lf.get("reading_date") or ""
                t_str = lf.get("reading_time") or ""
                pline = lf.get("production_line") or ""
                tot_c = lf.get("flowrate_value")
                flow_who_when = f"{who} · {d_str} @ {t_str}"
                flow_detail = (
                    f"({pline} | Total Consumption: {float(tot_c):,.1f} L/min)"
                    if pd.notna(tot_c)
                    else f"({pline})"
                )
    except Exception:
        flow_who_when = "Utility Sheet not connected yet"

    maint_stamp = "No maintenance records"
    if maint_df is not None and not maint_df.empty:
        valid_dates = maint_df["last_repair_date"].dropna()
        if not valid_dates.empty:
            latest_m = maint_df.loc[valid_dates.idxmax()]
            d_str = latest_m["last_repair_date"].strftime("%Y-%m-%d")
            t_str = latest_m.get("end_time") or latest_m.get("start_time") or ""
            maint_stamp = f"{d_str} {t_str}".strip()

    st.markdown(
        f"""
        <div style="
            background: linear-gradient(90deg, #0f172a 0%, #1e293b 100%);
            border-left: 5px solid #22c55e;
            border-radius: 10px;
            padding: 12px 18px;
            margin-bottom: 14px;
            color: #f8fafc;
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 12px;
        ">
            <div>
                <div style="font-size: 0.78rem; color: #94a3b8; text-transform: uppercase; letter-spacing: 0.06em;">
                    🌊 Last Flowrate Checked By &amp; Time
                </div>
                <div style="font-size: 1.06rem; font-weight: 700; color: #4ade80;">
                    {flow_who_when} <span style="font-size: 0.86rem; font-weight: 400; color: #e2e8f0;">{flow_detail}</span>
                </div>
            </div>
            <div>
                <div style="font-size: 0.78rem; color: #94a3b8; text-transform: uppercase; letter-spacing: 0.06em;">
                    ⚡ Latest Utility Activity
                </div>
                <div style="font-size: 0.96rem; font-weight: 600; color: #facc15;">
                    {util_stamp}
                </div>
            </div>
            <div>
                <div style="font-size: 0.78rem; color: #94a3b8; text-transform: uppercase; letter-spacing: 0.06em;">
                    🛠️ Latest Maintenance Log
                </div>
                <div style="font-size: 0.96rem; font-weight: 600; color: #38bdf8;">
                    {maint_stamp}
                </div>
            </div>
            <div style="text-align: right;">
                <div style="font-size: 0.78rem; color: #94a3b8;">Current Sri Lanka Time</div>
                <div style="font-size: 0.92rem; font-weight: 600; color: #f1f5f9;">{current_sl_time}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def add_form_defaults() -> dict[str, Any]:
    return {
        "add_unit": "",
        "add_sub_unit": "",
        "add_category": CATEGORIES[0],
        "add_size_spec": "",
        "add_quantity": 1,
        "add_last_repair_date": today_local(),
        "add_interval_days": 90,
        "add_repair_type": REPAIR_TYPES[0],
        "add_technician": "",
        "add_supervisor": "",
        "add_start_time": time(8, 0),
        "add_end_time": time(8, 30),
        "add_std_mins": 0.0,
        "add_actual_mins": 30.0,
        "add_scheduled_due_date": "",
        "add_days_early": "",
        "add_early_repair_note": "",
    }


def init_add_form() -> None:
    for key, value in add_form_defaults().items():
        st.session_state.setdefault(key, value)


def reset_add_form() -> None:
    for key, value in add_form_defaults().items():
        st.session_state[key] = value


def sync_actual_from_times() -> None:
    dur = calc_duration_mins(
        st.session_state.get("add_start_time"),
        st.session_state.get("add_end_time"),
    )
    if dur is not None:
        st.session_state["add_actual_mins"] = float(dur)


def on_save_new() -> None:
    sync_actual_from_times()
    payload = {f: st.session_state.get(f"add_{f}") for f in FIELDS}
    try:
        new_id = insert_record(payload)
    except ValidationError as exc:
        set_flash("error", format_errors(exc))
    except gspread.exceptions.GSpreadException as exc:
        set_flash("error", f"Database error: {exc}")
    else:
        reset_add_form()
        set_flash("success", f"Record #{new_id} saved.")


def preview_calc(
    last: Any, interval: Any, std: Any, actual: Any
) -> tuple[date | None, str, float | None]:
    last_date = _to_date(last)
    days = _to_int(interval)
    next_date = None
    if last_date and days is not None and 1 <= days <= MAX_INTERVAL_DAYS:
        next_date = last_date + timedelta(days=days)
    std_v, act_v = _to_float(std), _to_float(actual)
    extra = (act_v - std_v) if std_v is not None and act_v is not None else None
    return next_date, compute_status(next_date), extra


def sorted_unique(series: pd.Series) -> list[str]:
    return sorted(series.dropna().astype(str).unique().tolist(), key=str.lower)


def render_login_portal(users: Any, fallback_pw: str) -> None:
    st.title("Lalan Rubbers - Katunayake · Plant Maintenance & Utility Portal")
    with st.form("login"):
        username = st.text_input("User ID (e.g. admin / flowrate)").strip().lower()
        entered = st.text_input("Password", type="password")
        login = st.form_submit_button("Sign in", use_container_width=True)

    if login:
        if users and username in users:
            expected_pw = str(users[username].get("password", ""))
            if expected_pw and hmac.compare_digest(entered, expected_pw):
                st.session_state.authenticated = True
                st.session_state.current_user = username
                st.session_state.user_role = str(users[username].get("role", "user")).lower()
                st.rerun()
            else:
                st.error("Incorrect password")
        elif fallback_pw and hmac.compare_digest(entered, fallback_pw) and username in ("", "admin"):
            st.session_state.authenticated = True
            st.session_state.current_user = "admin"
            st.session_state.user_role = "admin"
            st.rerun()
        else:
            st.error("Invalid User ID or Password")


# ---------------------------------------------------------------------------
# Utility Section (Flowrate Checklist + Chiller + Heater + Compressor)
# ---------------------------------------------------------------------------
def _default_flowrate_table() -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "Tank": t,
                "Specification (L/min)": float(DEFAULT_TANK_SPECS.get(t, 0.0)),
                "Current Flow Rate (L/min)": 0.0,
                "Corrective Action (Accept / Adjust)": "Accept",
                "Flow Rate After Corrective Action (L/min)": 0.0,
            }
            for t in FLOWRATE_TANKS
        ]
    )


def _compute_flowrate_totals(df_in: pd.DataFrame) -> pd.DataFrame:
    out = df_in.copy()
    out["Specification (L/min)"] = pd.to_numeric(out["Specification (L/min)"], errors="coerce").fillna(0.0)
    out["Current Flow Rate (L/min)"] = pd.to_numeric(out["Current Flow Rate (L/min)"], errors="coerce").fillna(0.0)
    out["Flow Rate After Corrective Action (L/min)"] = pd.to_numeric(
        out["Flow Rate After Corrective Action (L/min)"], errors="coerce"
    ).fillna(0.0)
    out["Corrective Action (Accept / Adjust)"] = out["Corrective Action (Accept / Adjust)"].map(
        lambda v: "Adjust" if str(v).strip().lower() == "adjust" else "Accept"
    )
    out["Effective Flow (L/min)"] = np.where(
        out["Corrective Action (Accept / Adjust)"] == "Adjust",
        out["Flow Rate After Corrective Action (L/min)"],
        out["Current Flow Rate (L/min)"],
    )
    out["Variance vs Spec (L/min)"] = (out["Effective Flow (L/min)"] - out["Specification (L/min)"]).round(2)
    return out


def _render_flowrate_subtab(u_df: pd.DataFrame, current_user: str, user_role: str) -> None:
    flow_df = u_df[u_df["sub_module"] == "Flowrate"].copy() if not u_df.empty else pd.DataFrame()

    if not flow_df.empty:
        lf = flow_df.iloc[0]
        who = lf.get("operator") or "—"
        when = f"{lf.get('reading_date', '')} {lf.get('reading_time', '')}".strip()
        pline = lf.get("production_line") or "—"
        gtype = lf.get("glove_type") or "—"
        last_tot = float(lf["flowrate_value"]) if pd.notna(lf["flowrate_value"]) else 0.0
    else:
        who, when, pline, gtype, last_tot = "—", "No records yet", "—", "—", 0.0

    s1, s2, s3, s4 = st.columns(4)
    s1.metric("Last Checked By", who)
    s2.metric("Last Checked Date & Time", when)
    s3.metric("Last Line / Glove", f"{pline} · {gtype}" if pline != "—" else "—")
    s4.metric("Last Total Consumption", f"{last_tot:,.2f} L/min")

    st.markdown("---")
    mode = st.radio(
        "Flowrate Workspace Mode",
        ["📊 Summary, History, Filter & Graph", "➕ Add Flowrate Checklist Reading"],
        horizontal=True,
        key="flow_mode_radio",
    )

    if mode == "➕ Add Flowrate Checklist Reading":
        st.markdown("### ➕ Add Water Flow Rate CheckList — Katunayaka")
        h1, h2, h3, h4, h5 = st.columns(5)
        prod_line = h1.selectbox("Production Line *", PRODUCTION_LINES, key="fr_add_line")
        glove_type = h2.text_input("Glove Type *", placeholder="e.g. Nitrile / Exam / Surgical", key="fr_add_glove")
        chk_date = h3.date_input("Date *", value=today_local(), min_value=MIN_DATE, max_value=MAX_DATE, key="fr_add_date")
        chk_time = h4.time_input("Time *", value=now_local().time(), key="fr_add_time")
        checked_by = h5.text_input("Checked By *", value=current_user, key="fr_add_by")

        st.markdown("#### Tank Checklist Table")
        editor_key = f"fr_tank_editor_{st.session_state.get('fr_reset_counter', 0)}"
        base_tbl = st.session_state.get("fr_draft_tanks")
        if base_tbl is None or not isinstance(base_tbl, pd.DataFrame):
            base_tbl = _default_flowrate_table()

        edited_tbl = st.data_editor(
            base_tbl,
            hide_index=True,
            use_container_width=True,
            key=editor_key,
            column_config={
                "Tank": st.column_config.TextColumn("Tank", disabled=True),
                "Specification (L/min)": st.column_config.NumberColumn("Specification (L/min)", min_value=0.0, step=0.5, format="%.2f"),
                "Current Flow Rate (L/min)": st.column_config.NumberColumn("Current Flow Rate (L/min)", min_value=0.0, step=0.5, format="%.2f"),
                "Corrective Action (Accept / Adjust)": st.column_config.SelectboxColumn(
                    "Corrective Action (Accept / Adjust)", options=CORRECTIVE_ACTIONS, required=True
                ),
                "Flow Rate After Corrective Action (L/min)": st.column_config.NumberColumn(
                    "Flow Rate After Corrective Action (L/min)", min_value=0.0, step=0.5, format="%.2f"
                ),
            },
        )

        calc_tbl = _compute_flowrate_totals(edited_tbl)
        total_consumption = float(calc_tbl["Effective Flow (L/min)"].sum())
        adjust_count = int((calc_tbl["Corrective Action (Accept / Adjust)"] == "Adjust").sum())

        c_m1, c_m2, c_m3 = st.columns(3)
        c_m1.metric("Total Consumption (L/min)", f"{total_consumption:,.2f} L/min")
        c_m2.metric("Tanks Marked Adjust", adjust_count)
        c_m3.metric("Total Tanks Checked", len(calc_tbl))

        st.dataframe(
            calc_tbl[["Tank", "Specification (L/min)", "Effective Flow (L/min)", "Variance vs Spec (L/min)"]],
            hide_index=True,
            use_container_width=True,
        )

        if st.button("💾 Save Flowrate Checklist", type="primary", key="fr_save_btn"):
            if not glove_type.strip() or not checked_by.strip():
                st.error("Glove Type and Checked By are required.")
            else:
                tank_records = calc_tbl.to_dict("records")
                try:
                    insert_utility_entry(
                        sub_module="Flowrate",
                        reading_date=chk_date.isoformat(),
                        reading_time=chk_time.strftime("%H:%M"),
                        meter_point=f"{prod_line} — {glove_type.strip()}",
                        utility_type="Water Flowrate",
                        reading_value=round(float(calc_tbl["Current Flow Rate (L/min)"].sum()), 2),
                        flowrate_value=round(total_consumption, 2),
                        unit="L/min",
                        operator=checked_by.strip(),
                        meta_payload={
                            "production_line": prod_line,
                            "glove_type": glove_type.strip(),
                            "adjust_count": adjust_count,
                            "tank_rows": tank_records,
                        },
                    )
                except Exception as exc:
                    st.error(f"Could not save flowrate checklist: {exc}")
                else:
                    st.session_state["fr_draft_tanks"] = _default_flowrate_table()
                    st.session_state["fr_reset_counter"] = st.session_state.get("fr_reset_counter", 0) + 1
                    set_flash("success", f"Flowrate checklist saved for {prod_line} ({chk_date.isoformat()} {chk_time.strftime('%H:%M')}).")
                    st.rerun()
        return

    if flow_df.empty:
        st.info("No Flowrate checklist readings recorded yet. Switch to **➕ Add Flowrate Checklist Reading** above to enter data.")
        return

    st.markdown("### 🔎 Filter Flowrate History")
    f1, f2, f3, f4 = st.columns(4)
    sel_line = f1.selectbox("Production Line", ["All"] + PRODUCTION_LINES, key="fr_f_line")
    sel_by = f2.selectbox("Checked By", ["All"] + sorted_unique(flow_df["operator"]), key="fr_f_by")
    kw = f3.text_input("Keyword (glove type, tank…)", key="fr_f_kw")
    use_dt = f4.checkbox("Filter by Date Range", value=False, key="fr_f_use_dt")

    filt = flow_df.copy()
    if sel_line != "All":
        filt = filt[filt["production_line"] == sel_line]
    if sel_by != "All":
        filt = filt[filt["operator"] == sel_by]
    if kw.strip():
        q = kw.strip()
        mask = (
            filt["glove_type"].astype(str).str.contains(q, case=False, regex=False, na=False)
            | filt["meter_point"].astype(str).str.contains(q, case=False, regex=False, na=False)
            | filt["notes"].astype(str).str.contains(q, case=False, regex=False, na=False)
        )
        filt = filt[mask]
    if use_dt:
        d1, d2 = st.columns(2)
        ds = d1.date_input("From Date", value=today_local() - timedelta(days=14), key="fr_d_from")
        de = d2.date_input("To Date", value=today_local(), key="fr_d_to")
        if ds <= de:
            filt = filt[(filt["reading_date"] >= ds.isoformat()) & (filt["reading_date"] <= de.isoformat())]
        else:
            st.error("From Date must be on or before To Date.")

    if filt.empty:
        st.warning("No Flowrate readings match the selected filters.")
        return

    expanded_rows: list[dict[str, Any]] = []
    for _, r in filt.iterrows():
        t_list = r.get("tank_rows") or []
        if t_list:
            for tr in t_list:
                spec_v = float(tr.get("Specification (L/min)", 0.0) or 0.0)
                cur_v = float(tr.get("Current Flow Rate (L/min)", 0.0) or 0.0)
                act_mode = tr.get("Corrective Action (Accept / Adjust)", "Accept")
                aft_v = float(tr.get("Flow Rate After Corrective Action (L/min)", 0.0) or 0.0)
                eff_v = aft_v if str(act_mode).lower() == "adjust" else cur_v
                expanded_rows.append(
                    {
                        "id": r["id"],
                        "Date": r["reading_date"],
                        "Time": r["reading_time"],
                        "dt_sort": r["dt_sort"],
                        "Production Line": r["production_line"],
                        "Glove Type": r["glove_type"],
                        "Checked By": r["operator"],
                        "Tank": tr.get("Tank", ""),
                        "Specification (L/min)": spec_v,
                        "Current Flow Rate (L/min)": cur_v,
                        "Corrective Action": act_mode,
                        "Flow After Action (L/min)": aft_v,
                        "Effective Flow (L/min)": eff_v,
                        "Total Consumption (L/min)": float(r["flowrate_value"] or 0.0),
                    }
                )
        else:
            expanded_rows.append(
                {
                    "id": r["id"],
                    "Date": r["reading_date"],
                    "Time": r["reading_time"],
                    "dt_sort": r["dt_sort"],
                    "Production Line": r["production_line"] or r["meter_point"],
                    "Glove Type": r["glove_type"],
                    "Checked By": r["operator"],
                    "Tank": "All Tanks",
                    "Specification (L/min)": 0.0,
                    "Current Flow Rate (L/min)": float(r["flowrate_value"] or 0.0),
                    "Corrective Action": "Accept",
                    "Flow After Action (L/min)": float(r["flowrate_value"] or 0.0),
                    "Effective Flow (L/min)": float(r["flowrate_value"] or 0.0),
                    "Total Consumption (L/min)": float(r["flowrate_value"] or 0.0),
                }
            )

    exp_df = pd.DataFrame(expanded_rows)

    st.markdown("### 📋 Checklist Submissions History")
    sub_hist = filt[["id", "reading_date", "reading_time", "production_line", "glove_type", "flowrate_value", "operator"]].rename(
        columns={
            "reading_date": "Date",
            "reading_time": "Time",
            "production_line": "Production Line",
            "glove_type": "Glove Type",
            "flowrate_value": "Total Consumption (L/min)",
            "operator": "Checked By",
        }
    )
    show_df(sub_hist)

    st.markdown("### 🛢️ Complete Tank Readings List (Filtered)")
    sel_tank = st.selectbox("Focus Tank for Table & Curve Analysis", ["All Tanks"] + FLOWRATE_TANKS, key="fr_f_tank")
    tank_view = exp_df if sel_tank == "All Tanks" else exp_df[exp_df["Tank"] == sel_tank]

    display_tank_cols = [
        "Date",
        "Time",
        "Production Line",
        "Glove Type",
        "Checked By",
        "Tank",
        "Specification (L/min)",
        "Current Flow Rate (L/min)",
        "Corrective Action",
        "Flow After Action (L/min)",
        "Effective Flow (L/min)",
        "Total Consumption (L/min)",
    ]
    show_df(tank_view[display_tank_cols].reset_index(drop=True))

    e1, e2 = st.columns(2)
    e1.download_button(
        "⬇️ Export Filtered Tank Readings (CSV)",
        data=tank_view[display_tank_cols].to_csv(index=False).encode("utf-8-sig"),
        file_name=f"flowrate_tanks_{today_local():%Y%m%d}.csv",
        mime="text/csv",
        use_container_width=True,
    )
    e2.download_button(
        "⬇️ Export Checklist Submissions Summary (CSV)",
        data=sub_hist.to_csv(index=False).encode("utf-8-sig"),
        file_name=f"flowrate_summary_{today_local():%Y%m%d}.csv",
        mime="text/csv",
        use_container_width=True,
    )

    st.markdown("### 📈 Flowrate Curve / Line Graph Analysis")
    g_col1, g_col2 = st.columns(2)
    metric_choice = g_col1.selectbox(
        "Curve Metric",
        ["Effective Flow (L/min)", "Current Flow Rate (L/min)", "Flow After Action (L/min)", "Specification (L/min)"],
        key="fr_curve_metric",
    )
    group_choice = g_col2.selectbox(
        "Compare Curves By",
        ["Tank", "Production Line", "Checked By"],
        key="fr_curve_group",
    )

    c_df = tank_view.dropna(subset=["dt_sort"]).sort_values("dt_sort")
    if not c_df.empty:
        fig_curve = px.line(
            c_df,
            x="dt_sort",
            y=metric_choice,
            color=group_choice,
            line_shape="spline",
            markers=True,
            labels={"dt_sort": "Date & Time"},
            title=f"{metric_choice} Curve by {group_choice}",
        )
        st.plotly_chart(fig_curve, use_container_width=True)

        tank_avg = (
            exp_df.groupby("Tank", as_index=False)[["Specification (L/min)", "Effective Flow (L/min)"]]
            .mean()
            .melt(id_vars="Tank", var_name="Series", value_name="Flow (L/min)")
        )
        fig_bar = px.bar(
            tank_avg,
            x="Tank",
            y="Flow (L/min)",
            color="Series",
            barmode="group",
            title="Average Specification vs Effective Flow by Tank (L/min)",
        )
        st.plotly_chart(fig_bar, use_container_width=True)

    if user_role == "admin" and not flow_df.empty:
        with st.expander("🗑️ Admin: Delete a Flowrate Checklist Entry"):
            del_id = st.selectbox(
                "Select checklist entry to delete",
                flow_df["id"].tolist(),
                format_func=lambda x: (
                    f"{flow_df.loc[flow_df['id'] == x, 'reading_date'].iloc[0]} "
                    f"{flow_df.loc[flow_df['id'] == x, 'reading_time'].iloc[0]} · "
                    f"{flow_df.loc[flow_df['id'] == x, 'production_line'].iloc[0]} · "
                    f"By {flow_df.loc[flow_df['id'] == x, 'operator'].iloc[0]} ({x})"
                ),
                key="fr_del_sel",
            )
            if st.button("Confirm Delete Entry", key="fr_del_btn"):
                if delete_utility_reading(del_id):
                    set_flash("success", "Flowrate entry deleted.")
                    st.rerun()


def _render_equipment_subtab(
    u_df: pd.DataFrame,
    equip_name: str,
    default_unit: str,
    secondary_label: str,
    secondary_unit: str,
    current_user: str,
    user_role: str,
) -> None:
    sub_df = u_df[u_df["sub_module"] == equip_name].copy() if not u_df.empty else pd.DataFrame()
    key_prefix = equip_name.lower()

    if not sub_df.empty:
        latest = sub_df.iloc[0]
        last_by = latest.get("operator") or "—"
        last_when = f"{latest.get('reading_date', '')} {latest.get('reading_time', '')}".strip()
        avg_main = float(sub_df["flowrate_value"].dropna().mean()) if sub_df["flowrate_value"].notna().any() else 0.0
    else:
        last_by, last_when, avg_main = "—", "No records yet", 0.0

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Logs", len(sub_df))
    m2.metric("Last Checked By", last_by)
    m3.metric("Last Reading Time", last_when)
    m4.metric(f"Average Main Value ({default_unit})", f"{avg_main:,.2f}")

    st.markdown("---")
    mode = st.radio(
        f"{equip_name} Workspace",
        [f"📊 Summary, History, Filter & Graph", f"➕ Add {equip_name} Reading"],
        horizontal=True,
        key=f"{key_prefix}_mode",
    )

    if mode == f"➕ Add {equip_name} Reading":
        st.markdown(f"### ➕ Add {equip_name} Reading")
        with st.form(f"{key_prefix}_add_form", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns(4)
            r_date = c1.date_input("Date *", value=today_local(), min_value=MIN_DATE, max_value=MAX_DATE)
            r_time = c2.time_input("Time *", value=now_local().time())
            unit_id = c3.text_input(f"{equip_name} Unit / ID *", placeholder=f"e.g. {equip_name} #1")
            checked_by = c4.text_input("Checked By *", value=current_user)

            c5, c6, c7, c8 = st.columns(4)
            main_val = c5.number_input(f"Main Reading ({default_unit}) *", min_value=0.0, step=0.1, format="%.2f")
            sec_val = c6.number_input(f"{secondary_label} ({secondary_unit})", min_value=0.0, step=0.1, format="%.2f")
            status_lbl = c7.selectbox("Condition / Status", ["Normal", "Warning", "Standby", "Maintenance"])
            notes_txt = c8.text_input("Remarks / Notes", placeholder="Optional notes")

            save_btn = st.form_submit_button(f"💾 Save {equip_name} Reading", type="primary")

        if save_btn:
            if not unit_id.strip() or not checked_by.strip():
                st.error(f"{equip_name} Unit / ID and Checked By are required.")
            else:
                try:
                    insert_utility_entry(
                        sub_module=equip_name,
                        reading_date=r_date.isoformat(),
                        reading_time=r_time.strftime("%H:%M"),
                        meter_point=unit_id.strip(),
                        utility_type=f"{equip_name} Utility",
                        reading_value=round(float(sec_val), 2),
                        flowrate_value=round(float(main_val), 2),
                        unit=default_unit,
                        operator=checked_by.strip(),
                        meta_payload={
                            "secondary_label": secondary_label,
                            "secondary_unit": secondary_unit,
                            "condition": status_lbl,
                            "remark": notes_txt.strip(),
                        },
                    )
                except Exception as exc:
                    st.error(f"Could not save {equip_name} reading: {exc}")
                else:
                    set_flash("success", f"{equip_name} reading saved for {unit_id.strip()}.")
                    st.rerun()
        return

    if sub_df.empty:
        st.info(f"No {equip_name} records yet. Switch to **➕ Add {equip_name} Reading** to add data.")
        return

    st.markdown(f"### 🔎 Filter {equip_name} History")
    f1, f2, f3 = st.columns(3)
    sel_eq = f1.selectbox(f"{equip_name} Unit / ID", ["All"] + sorted_unique(sub_df["meter_point"]), key=f"{key_prefix}_f_eq")
    sel_op = f2.selectbox("Checked By", ["All"] + sorted_unique(sub_df["operator"]), key=f"{key_prefix}_f_op")
    kw = f3.text_input("Search remarks / condition", key=f"{key_prefix}_f_kw")

    filt = sub_df.copy()
    if sel_eq != "All":
        filt = filt[filt["meter_point"] == sel_eq]
    if sel_op != "All":
        filt = filt[filt["operator"] == sel_op]
    if kw.strip():
        q = kw.strip()
        filt = filt[filt["notes"].astype(str).str.contains(q, case=False, regex=False, na=False)]

    if filt.empty:
        st.warning(f"No {equip_name} records match these filters.")
        return

    filt["Condition"] = filt["meta"].map(lambda m: m.get("condition", "Normal"))
    filt["Remark"] = filt["remark"]
    hist_view = filt[
        ["id", "reading_date", "reading_time", "meter_point", "flowrate_value", "reading_value", "unit", "Condition", "operator", "Remark"]
    ].rename(
        columns={
            "reading_date": "Date",
            "reading_time": "Time",
            "meter_point": f"{equip_name} Unit",
            "flowrate_value": f"Main ({default_unit})",
            "reading_value": f"{secondary_label} ({secondary_unit})",
            "operator": "Checked By",
        }
    )
    show_df(hist_view)

    st.download_button(
        f"⬇️ Export {equip_name} History (CSV)",
        data=hist_view.to_csv(index=False).encode("utf-8-sig"),
        file_name=f"{key_prefix}_readings_{today_local():%Y%m%d}.csv",
        mime="text/csv",
    )

    c_curve = filt.dropna(subset=["dt_sort"]).sort_values("dt_sort")
    if not c_curve.empty:
        st.markdown(f"### 📈 {equip_name} Trend Curve")
        fig = px.line(
            c_curve,
            x="dt_sort",
            y="flowrate_value",
            color="meter_point",
            line_shape="spline",
            markers=True,
            labels={"dt_sort": "Date & Time", "flowrate_value": f"Main ({default_unit})", "meter_point": f"{equip_name} Unit"},
        )
        st.plotly_chart(fig, use_container_width=True)

    if user_role == "admin" and not sub_df.empty:
        with st.expander(f"🗑️ Admin: Delete a {equip_name} reading"):
            del_id = st.selectbox(
                "Select reading to delete",
                sub_df["id"].tolist(),
                format_func=lambda x: (
                    f"{sub_df.loc[sub_df['id'] == x, 'reading_date'].iloc[0]} "
                    f"{sub_df.loc[sub_df['id'] == x, 'reading_time'].iloc[0]} · "
                    f"{sub_df.loc[sub_df['id'] == x, 'meter_point'].iloc[0]} ({x})"
                ),
                key=f"{key_prefix}_del_sel",
            )
            if st.button("Confirm Delete", key=f"{key_prefix}_del_btn"):
                if delete_utility_reading(del_id):
                    set_flash("success", f"{equip_name} reading deleted.")
                    st.rerun()


def render_utility_main_section(current_user: str, user_role: str) -> None:
    st.header("⚡ Utility")
    st.caption(
        f"Backed up to Google Sheet: **{st.secrets.get('UTILITY_SHEET_NAME', 'Lalan Utility Readings DB')}** "
        f"(`{st.secrets.get('UTILITY_WORKSHEET_NAME', 'Readings')}`)"
    )

    try:
        u_df = load_utility_data()
    except Exception as exc:
        st.error(
            f"Could not connect to Utility Google Sheet ({type(exc).__name__}: {exc}). "
            "Check UTILITY_SHEET_NAME in Secrets and ensure the Service Account has Editor access."
        )
        return

    sub_tabs = st.tabs(["🌊 Flowrate", "❄️ Chiller", "🔥 Heater", "💨 Compressor"])
    with sub_tabs[0]:
        _render_flowrate_subtab(u_df, current_user, user_role)
    with sub_tabs[1]:
        _render_equipment_subtab(u_df, "Chiller", "°C", "Load / Flow", "%", current_user, user_role)
    with sub_tabs[2]:
        _render_equipment_subtab(u_df, "Heater", "°C", "Fuel / Steam", "kg/h", current_user, user_role)
    with sub_tabs[3]:
        _render_equipment_subtab(u_df, "Compressor", "bar", "Air Flow", "CFM", current_user, user_role)


# ---------------------------------------------------------------------------
# Maintenance Tabs & Main Entry (Unchanged)
# ---------------------------------------------------------------------------
def render_search_tab(df: pd.DataFrame) -> None:
    if df.empty:
        st.info("No records yet. Use the **Add Record** tab to get started.")
        return

    units = ["All"] + sorted_unique(df["unit"])
    if st.session_state.get("f_unit") not in units:
        st.session_state["f_unit"] = "All"

    r1 = st.columns(4)
    unit = r1[0].selectbox("Unit", units, key="f_unit")

    sub_source = df if unit == "All" else df[df["unit"] == unit]
    sub_units = ["All"] + sorted_unique(sub_source["sub_unit"])
    if st.session_state.get("f_sub") not in sub_units:
        st.session_state["f_sub"] = "All"
    sub_unit = r1[1].selectbox("Sub-Unit", sub_units, key="f_sub")
    category = r1[2].selectbox("Category", ["All"] + CATEGORIES, key="f_cat")
    status = r1[3].selectbox("Status", ["All"] + STATUSES, key="f_status")

    valid_dates = df["last_repair_date"].dropna()
    if valid_dates.empty:
        d_min, d_max = today_local() - timedelta(days=365), today_local()
    else:
        d_min = min(max(valid_dates.min().date(), MIN_DATE), MAX_DATE)
        d_max = min(max(valid_dates.max().date(), today_local(), MIN_DATE), MAX_DATE)

    r2 = st.columns([3, 2, 2, 2])
    keyword = r2[0].text_input("Keyword search", key="f_kw", placeholder="size/spec, technician, supervisor, repair type, unit…")
    use_dates = r2[1].checkbox("Filter by Last Repair Date", key="f_use_dates", help="Untick to show all dates.")
    start = r2[2].date_input("Start Date", value=d_min, min_value=MIN_DATE, max_value=MAX_DATE, key="f_start", disabled=not use_dates)
    end = r2[3].date_input("End Date", value=d_max, min_value=MIN_DATE, max_value=MAX_DATE, key="f_end", disabled=not use_dates)

    date_from = date_to = None
    if use_dates:
        if not isinstance(start, date) or not isinstance(end, date):
            st.info("Pick both a start and an end date.")
            return
        if start > end:
            st.error("Start Date must be on or before End Date.")
            return
        date_from, date_to = start, end

    filtered = apply_filters(df, unit, sub_unit, category, keyword, status, date_from, date_to)

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Quantity", f"{int(filtered['quantity'].sum()):,}")
    k2.metric("Overdue", int((filtered["status"] == "Overdue").sum()))
    k3.metric(f"Due Soon (≤ {DUE_SOON_DAYS} days)", int((filtered["status"] == "Due Soon").sum()))
    net_extra = float(filtered["extra_mins"].sum())
    k4.metric("Net Extra Time (min)", f"{net_extra:+,.1f}", delta=f"{net_extra:+.1f}" if net_extra else None, delta_color="inverse")

    if filtered.empty:
        st.warning("No records match the current filters.")
        return

    display = to_display(filtered)
    st.caption(f"Showing {len(display)} of {len(df)} records")
    show_df(display.style.apply(highlight_rows, axis=1))
    st.download_button("⬇️ Download filtered data (CSV)", data=display.to_csv(index=False).encode("utf-8"), file_name=f"maintenance_{today_local():%Y%m%d}.csv", mime="text/csv")


def render_pm_tab(df: pd.DataFrame) -> None:
    st.subheader("Preventive Maintenance Dashboard")
    if df.empty:
        st.info("No records yet.")
        return
    c1, c2, c3 = st.columns([3, 2, 2])
    extras = c1.multiselect("Also count these as preventive work", PM_EXTRA_TYPES, default=[], key="pm_extra")
    unit = c2.selectbox("Unit", ["All"] + sorted_unique(df["unit"]), key="pm_unit")
    category = c3.selectbox("Category", ["All"] + CATEGORIES, key="pm_cat")
    scope = pm_scope(df, extras)
    if unit != "All":
        scope = scope[scope["unit"] == unit]
    if category != "All":
        scope = scope[scope["category"] == category]
    if scope.empty:
        st.info("No PM records match these filters.")
        return
    k = pm_kpis(scope)
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Total PM Tasks", k["total"])
    m2.metric("Overdue PMs", k["overdue"])
    m3.metric(f"Due Soon PMs (≤ {DUE_SOON_DAYS} d)", k["due_soon"])
    m4.metric("PM Compliance %", fmt_pct(k["compliance"], signed=False))
    m5.metric("Avg PM Duration (min)", "N/A" if k["avg_actual"] is None else f"{k['avg_actual']:.1f}")
    variance_metric(st, scope["extra_mins"].sum())


def default_input(box: Any, field: str, key: str) -> Any:
    label = f"Default {LABELS[field]}"
    common = {"key": key, "label_visibility": "collapsed"}
    if field == "category":
        return box.selectbox(label, CATEGORIES, **common)
    if field == "repair_type":
        return box.selectbox(label, REPAIR_TYPES, **common)
    if field == "quantity":
        return box.number_input(label, min_value=0, step=1, value=1, **common)
    if field == "interval_days":
        return box.number_input(label, min_value=1, max_value=MAX_INTERVAL_DAYS, step=1, value=90, **common)
    if field in ("std_mins", "actual_mins"):
        return box.number_input(label, min_value=0.0, step=1.0, value=0.0, format="%.1f", **common)
    if field == "last_repair_date":
        return box.date_input(label, value=today_local(), min_value=MIN_DATE, max_value=MAX_DATE, **common)
    return box.text_input(label, placeholder="Same value for every row", **common)


def render_upload_lookup(up: pd.DataFrame, sig: str) -> None:
    text = up.fillna("").astype(str)
    cols = list(text.columns)
    c1, c2 = st.columns(2)
    keyword = c1.text_input("Keyword", key=f"lk_kw_{sig}")
    search_cols = c2.multiselect("Search in columns", cols, default=cols, key=f"lk_cols_{sig}")
    c3, c4 = st.columns(2)
    filter_col = c3.selectbox("Filter by column", ["— none —"] + cols, key=f"lk_col_{sig}")
    filter_vals: list[str] = []
    if filter_col != "— none —":
        options = sorted(text[filter_col].unique().tolist())[:500]
        filter_vals = c4.multiselect("Values", options, key=f"lk_vals_{sig}_{filter_col}")
    result = filter_upload(text, keyword, search_cols, None if filter_col == "— none —" else filter_col, filter_vals)
    view = result.copy()
    view.insert(0, "Row #", view.index + 2)
    show_df(view.reset_index(drop=True))


def render_upload_import(up: pd.DataFrame, sig: str) -> None:
    options = [NOT_IN_FILE] + list(up.columns)
    auto = auto_map_columns(list(up.columns))
    mapping: dict[str, str | None] = {}
    defaults: dict[str, Any] = {}
    with st.expander("Column mapping", expanded=True):
        for field in FIELDS:
            c1, c2, c3 = st.columns([2, 3, 3])
            c1.markdown(f"**{LABELS[field]}**{' *' if field in TEXT_REQUIRED else ''}")
            idx = options.index(auto[field]) if auto.get(field) in options else 0
            choice = c2.selectbox(LABELS[field], options, index=idx, key=f"map_{sig}_{field}", label_visibility="collapsed")
            mapping[field] = None if choice == NOT_IN_FILE else choice
            defaults[field] = default_input(c3, field, f"def_{sig}_{field}") if mapping[field] is None else None
    skip_dupes = st.checkbox("Skip duplicate rows", value=True, key=f"skipdup_{sig}")
    mapped = build_mapped(up, mapping, defaults)
    valid, dupes, errors = prepare_import(mapped)
    to_import = [e["record"] for e in valid] + ([] if skip_dupes else [e["record"] for e in dupes])
    if st.button(f"⬆️ Import {len(to_import)} row(s) into the database", type="primary", disabled=not to_import, key=f"imp_btn_{sig}"):
        count = insert_records(to_import)
        set_flash("success", f"Imported {count} record(s).")
        st.rerun()


def render_import_tab() -> None:
    st.subheader("Excel / CSV import & lookup")
    if OPENPYXL_OK:
        st.download_button("⬇️ Download Excel template", data=build_template_bytes(), file_name="maintenance_import_template.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    uploaded = st.file_uploader("Upload an .xlsx or .csv file", type=["xlsx", "csv"], key="imp_file")
    if uploaded is None:
        return
    sheet = None
    if uploaded.name.lower().endswith(".xlsx"):
        names = pd.ExcelFile(io.BytesIO(uploaded.getvalue()), engine="openpyxl").sheet_names
        sheet = names[0] if len(names) == 1 else st.selectbox("Sheet", names, key=f"imp_sheet_{uploaded.name}")
    up = read_upload(uploaded, sheet)
    if up.empty:
        return
    sig = f"{uploaded.name}|{uploaded.size}|{sheet}"
    tab_prev, tab_imp = st.tabs(["🔎 Preview & Lookup (read-only)", "⬆️ Import into database"])
    with tab_prev:
        render_upload_lookup(up, sig)
    with tab_imp:
        render_upload_import(up, sig)


def render_add_tab() -> None:
    st.subheader("Add a maintenance record")
    with st.container(border=True):
        c1, c2, c3 = st.columns(3)
        c1.text_input("Unit *", key="add_unit")
        c2.text_input("Sub-Unit *", key="add_sub_unit")
        c3.selectbox("Category *", CATEGORIES, key="add_category")
        c1, c2, c3 = st.columns(3)
        c1.text_input("Size / Spec *", key="add_size_spec")
        c2.text_input("Technician *", key="add_technician")
        c3.text_input("Supervisor", key="add_supervisor")
        c1, c2, c3 = st.columns(3)
        c1.selectbox("Repair Type *", REPAIR_TYPES, key="add_repair_type")
        c2.number_input("Quantity", min_value=0, step=1, key="add_quantity")
        c3.date_input("Last Repair Date", min_value=MIN_DATE, max_value=MAX_DATE, key="add_last_repair_date")
        c1, c2, c3 = st.columns(3)
        c1.time_input("Repair Start Time", key="add_start_time", on_change=sync_actual_from_times)
        c2.time_input("Repair End Time", key="add_end_time", on_change=sync_actual_from_times)
        c3.number_input("Interval (days)", min_value=1, max_value=MAX_INTERVAL_DAYS, step=1, key="add_interval_days")
        c1, c2, _ = st.columns(3)
        c1.number_input("Standard Time (min)", min_value=0.0, step=1.0, format="%.1f", key="add_std_mins")
        c2.number_input("Actual Time (min)", min_value=0.0, step=1.0, format="%.1f", key="add_actual_mins")
        st.text_input("Scheduled due date (YYYY-MM-DD, optional)", key="add_scheduled_due_date")
        st.text_input("Days early (optional if due date unknown)", key="add_days_early")
        st.text_area("Early repair reason", key="add_early_repair_note")
        st.button("💾 Save record", type="primary", on_click=on_save_new)


def render_edit_tab(df):
    if df.empty:
        return
    rid = st.selectbox("Record to edit", df.id.tolist(), format_func=lambda x: f"{df.loc[df.id == x, 'unit'].iloc[0]} · {df.loc[df.id == x, 'sub_unit'].iloc[0]} · {x}")
    rec = get_record(rid)
    if rec is None:
        return
    version = hashlib.sha256(str(rec).encode()).hexdigest()[:12]
    with st.form("edit_" + rid + version):
        payload = {f: st.text_input(LABELS[f], value=str(rec.get(f, ""))) for f in FIELDS}
        confirm = st.checkbox("Confirm deletion")
        save = st.form_submit_button("Save changes")
        delete = st.form_submit_button("Delete record")
    if save or (delete and confirm):
        if change_record(rid, validate_record(coerce_import_row(payload)) if save else {"deleted": "TRUE"}, rec):
            set_flash("success", "Record saved" if save else "Record deleted")
            st.rerun()


def variance_metric(box, value):
    box.metric("Net extra / saved minutes", f"{value:+,.1f}", delta=f"{value:+.1f} min" if value else None, delta_color="inverse")


def curve_wide(data, title):
    if not data.empty:
        long = data.reset_index().melt(id_vars=data.index.name or "index", var_name="Series", value_name="Value")
        st.plotly_chart(px.line(long, x=data.index.name or "index", y="Value", color="Series", title=title, line_shape="spline", markers=True), use_container_width=True)


def render_analytics_tab(df: pd.DataFrame) -> None:
    st.subheader("Analytics & Improvement")
    if df.empty:
        st.info("Add some records to see analytics.")
        return
    bd = df[df["repair_type"] == "Breakdown"]
    if not bd.empty:
        show_df(hotspot_table(bd, ["unit"]))
    show_df(tech_summary(df))


def graph_builder(df, key):
    st.subheader("Custom graph builder")
    if df.empty:
        return
    trend = df.groupby(pd.Grouper(key="last_repair_date", freq="W-MON"))["actual_mins"].sum()
    st.line_chart(trend)


def early_repairs(df, key):
    st.subheader("Early repairs & reason notes")
    early = df[df.days_early.fillna(0) > 0]
    if not early.empty:
        show_df(to_display(early))


def technician_curve(df, key):
    if df.empty:
        return
    summary = tech_summary(df)
    if not summary.empty:
        st.bar_chart(summary.set_index("technician")["efficiency"])


def full_pm(df):
    render_pm_tab(df)


def main():
    st.set_page_config(page_title="Plant Maintenance & Utility Tracker V3", page_icon="🛠️", layout="wide")
    users = st.secrets.get("users", {})
    fallback_pw = st.secrets.get("APP_PASSWORD", "")

    if (users or fallback_pw) and not st.session_state.get("authenticated"):
        render_login_portal(users, fallback_pw)
        return

    current_user = st.session_state.get("current_user", "admin")
    user_role = st.session_state.get("user_role", "admin")

    st.title("🛠️ Plant Maintenance & Utility Portal | V3 Cloud")

    with st.sidebar:
        st.header("Navigation & Database")
        if users or fallback_pw:
            st.caption(f"Signed in: **{current_user}** (`{user_role}`)")
        if user_role != "utility":
            main_section = st.radio(
                "Main Section",
                ["🛠️ Maintenance", "⚡ Utility"],
                key="main_section_radio",
            )
        else:
            main_section = "⚡ Utility"
        if st.button("🔄 Refresh All Data"):
            raw_data.clear()
            load_utility_data.clear()
            st.rerun()
        st.caption("Sri Lanka Time (Asia/Colombo)")
        if (users or fallback_pw) and st.button("🚪 Sign out"):
            st.session_state.clear()
            st.rerun()

    df = pd.DataFrame()
    if user_role != "utility":
        try:
            df = load_data()
        except Exception as e:
            st.error(f"Maintenance Google Sheets connection failed: {type(e).__name__}. Check secrets & sharing.")
            return
        st.sidebar.caption(f"{len(df)} active maintenance records")

    render_top_reading_banner(df if user_role != "utility" else None)
    render_flash()

    if main_section == "⚡ Utility":
        render_utility_main_section(current_user, user_role)
        return

    tabs = st.tabs(
        [
            "🔍 Main Dashboard & Search",
            "🛡️ PM Dashboard",
            "📈 Analytics & Improvement",
            "🎨 Custom Graph Builder",
            "⚡ Early Repairs",
            "✏️ Manage Data & Excel Import",
        ]
    )
    with tabs[0]:
        render_search_tab(df)
    with tabs[1]:
        full_pm(df)
    with tabs[2]:
        render_analytics_tab(df)
        technician_curve(df, "alltech")
    with tabs[3]:
        graph_builder(df, "allgraph")
    with tabs[4]:
        early_repairs(df, "allearly")
    with tabs[5]:
        if user_role == "admin":
            a, b, c = st.tabs(["Add record", "Edit / Delete", "Excel / CSV import"])
            with a:
                render_add_tab()
            with b:
                render_edit_tab(df)
            with c:
                render_import_tab()
        else:
            st.info("You can add new records here. Edit / Delete and Excel Import are for Admin users.")
            render_add_tab()


if __name__ == "__main__":
    main()
    
