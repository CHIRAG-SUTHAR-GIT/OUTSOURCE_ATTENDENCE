"""Outsource attendance pages backed by SQLite locally or MongoDB online."""

from __future__ import annotations

import calendar
import hashlib
import hmac
import json
import os
import re
import socket
import sqlite3
import sys
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta, timezone
from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

try:
    from pymongo import ASCENDING, DESCENDING, MongoClient, ReturnDocument
    from pymongo.errors import DuplicateKeyError, PyMongoError
except ImportError:  # pragma: no cover - optional until MongoDB is configured
    ASCENDING = DESCENDING = MongoClient = ReturnDocument = None
    DuplicateKeyError = PyMongoError = Exception


IST = timezone(timedelta(hours=5, minutes=30), name="IST")
DB_ENV_VAR = "DATALENS_OUTSOURCE_ATTENDANCE_DB"
ADMIN_PASSWORD_ENV_VAR = "DATALENS_ATTENDANCE_ADMIN_PASSWORD"
MONGODB_URI_ENV_VAR = "MONGODB_URI"
MONGODB_DATABASE_ENV_VAR = "MONGODB_DATABASE"
MONGODB_REQUIRED_ENV_VAR = "DATALENS_REQUIRE_MONGODB"
DEFAULT_MONGODB_DATABASE = "attendance_db"
DEFAULT_ADMIN_PASSWORD = "admin123"
ADMIN_SETTINGS_ID = "admin_auth"
WINDOWS_APP_DATA_DIR = "OutsourceAttendance"
ATTENDANCE_PERCENT_BASE_DAYS = 26
DEFAULT_AGENCY = "Real Enterprise"
VRAJ_AGENCY = "Vraj Enterprise"
AGENCIES = (DEFAULT_AGENCY, VRAJ_AGENCY)
VALID_USER_ROLES = {"observer", "outsource"}
VALID_DECISIONS = {"accepted", "rejected"}
NOTICE_DEPARTMENT = "Notice"
VALID_PENDING_STATUSES = {"assigned", "pending", "completed", "closed", "superseded"}
PENDING_EMPLOYEE_STATUSES = {"completed", "pending", "closed"}
HELPLINE_OPTIONS = tuple(f"HELPLINE {number}" for number in range(1, 17))
ALREADY_LOGGED_IN_TODAY_MESSAGE = (
    "You have already submitted your login for today. "
    "Only one login is allowed per day."
)
SHIFT_ORDER = {"M": 1, "G": 2, "E": 3, "N": 4, "O": 5}
SHIFT_LABELS = {
    "M": "Morning",
    "G": "General",
    "E": "Evening",
    "N": "Night",
    "O": "Other",
}
NOTICE_SHIFT_SCHEME = "notice_3_shift_v1"
NOTICE_SHIFT_LABELS = {
    "M": "Morning",
    "E": "Evening",
    "N": "Night",
}
SHIFT_TOTAL_COLUMNS = {
    "M": "Total M",
    "G": "Total G",
    "E": "Total E",
    "N": "Total N",
    "O": "Total O",
}
# Representative login time per shift, chosen so classify_shift() maps it back to
# the same code. Used when an admin adds attendance manually without a real time.
SHIFT_REPRESENTATIVE_TIME = {
    "M": time(8, 0),
    "G": time(10, 0),
    "E": time(14, 0),
    "N": time(20, 0),
    "O": time(17, 0),
}


def now_ist() -> datetime:
    """Return the current Indian Standard Time."""
    return datetime.now(IST)


def classify_shift(moment: datetime | time) -> tuple[str, str]:
    """Classify an IST login time into the requested shift code."""
    login_time = moment.timetz() if isinstance(moment, datetime) else moment
    hour = login_time.hour

    if 7 <= hour < 9:
        return "M", SHIFT_LABELS["M"]
    if 9 <= hour <= 12:
        return "G", SHIFT_LABELS["G"]
    if 13 <= hour <= 16:
        return "E", SHIFT_LABELS["E"]
    if 19 <= hour <= 21:
        return "N", SHIFT_LABELS["N"]
    return "O", SHIFT_LABELS["O"]


def classify_notice_shift(moment: datetime | time) -> tuple[str, str]:
    """Classify Notice work into its dedicated three-shift schedule."""
    notice_time = moment.timetz() if isinstance(moment, datetime) else moment
    hour = notice_time.hour

    if 8 <= hour < 14:
        return "M", NOTICE_SHIFT_LABELS["M"]
    if 14 <= hour < 20:
        return "E", NOTICE_SHIFT_LABELS["E"]
    return "N", NOTICE_SHIFT_LABELS["N"]


def get_default_db_path(path: str | os.PathLike[str] | None = None) -> Path:
    """Resolve the local SQLite file used for outsource attendance."""
    if path is not None:
        return Path(path)

    env_path = os.environ.get(DB_ENV_VAR)
    if env_path:
        return Path(env_path)

    if getattr(sys, "frozen", False):
        app_data_root = (
            os.environ.get("LOCALAPPDATA")
            or os.environ.get("APPDATA")
            or str(Path.home() / "AppData" / "Local")
        )
        return (
            Path(app_data_root)
            / WINDOWS_APP_DATA_DIR
            / "data"
            / "outsource_attendance.sqlite"
        )

    return Path(__file__).resolve().parent.parent / "data" / "outsource_attendance.sqlite"


def _clean_name(value: str) -> str:
    return " ".join(str(value or "").strip().split())


def _clean_text(value: str) -> str:
    return " ".join(str(value or "").strip().split())


def _clean_agency(role: str, agency: str) -> str:
    if role != "outsource":
        return ""
    if agency not in AGENCIES:
        raise ValueError("Select Real Enterprise or Vraj Enterprise.")
    return agency


def _clean_gender(value: Any) -> str:
    text = _clean_text(value).upper()
    if text in {"F", "FEMALE"}:
        return "Female"
    if text in {"M", "MALE"}:
        return "Male"
    return _clean_text(value)


def _clean_department(value: Any) -> str:
    text = _clean_text(value).upper()
    if text in {"N", "NOTICE"}:
        return "Notice"
    if text in {"C", "CALLING"}:
        return "Calling"
    return _clean_text(value)


def _is_notice_department(value: Any) -> bool:
    return _clean_department(value) == NOTICE_DEPARTMENT


def _clean_acknowledgement_number(value: Any) -> str:
    acknowledgement_number = str(value or "").strip()
    if len(acknowledgement_number) != 14 or not acknowledgement_number.isdigit():
        raise ValueError("ACK number must contain exactly 14 digits.")
    return acknowledgement_number


def _clean_helpline(value: Any) -> str:
    helpline = _clean_pc_name(str(value or ""))
    if helpline not in HELPLINE_OPTIONS:
        raise ValueError("Select a Helpline number from 1 to 16.")
    return helpline


def _clean_mobile(value: str) -> str:
    return "".join(ch for ch in str(value or "") if ch.isdigit())


def _normalize_name(value: str) -> str:
    return _clean_name(value).casefold()


def _clean_pc_name(value: str) -> str:
    return " ".join(str(value or "").strip().upper().split())


def get_local_pc_name() -> str:
    """Return the machine name for locally packaged EXE runs."""
    for value in (
        os.environ.get("COMPUTERNAME"),
        os.environ.get("HOSTNAME"),
        socket.gethostname(),
    ):
        clean_name = _clean_pc_name(value or "")
        if clean_name:
            return clean_name
    return ""


def _clean_joined_date(value: Any) -> str:
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()

    text = _clean_text(value)
    if not text:
        return ""
    for date_format in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, date_format).date().isoformat()
        except ValueError:
            continue
    return text


def _clean_required_iso_date(value: Any, label: str = "Date") -> str:
    clean_date = _clean_joined_date(value)
    if not clean_date:
        raise ValueError(f"{label} is required.")
    try:
        return datetime.strptime(clean_date, "%Y-%m-%d").date().isoformat()
    except ValueError as exc:
        raise ValueError(f"{label} must be a valid date.") from exc


def _clean_ip_address(value: Any) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return " ".join(str(value or "").strip().split())


def get_client_ip_address() -> str:
    """Best-effort client IP capture for Streamlit sessions."""
    try:
        direct_ip = _clean_ip_address(getattr(st.context, "ip_address", ""))
        if direct_ip:
            return direct_ip

        headers = getattr(st.context, "headers", {}) or {}
        header_map = {str(key).lower(): value for key, value in dict(headers).items()}
        for header_name in ("x-forwarded-for", "x-real-ip", "cf-connecting-ip"):
            header_value = _clean_ip_address(header_map.get(header_name, ""))
            if header_value:
                return _clean_ip_address(header_value.split(",")[0])
    except Exception:
        return ""
    return ""


def _coerce_ist(moment: datetime | None) -> datetime:
    if moment is None:
        return now_ist()
    if moment.tzinfo is None:
        return moment.replace(tzinfo=IST)
    return moment.astimezone(IST)


def _timestamp() -> str:
    return now_ist().isoformat(timespec="seconds")


def _optional_text(value: Any) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def _optional_datetime(value: Any) -> datetime | None:
    text = _optional_text(value)
    if not text:
        return None
    try:
        parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
    except ValueError:
        return None
    if parsed.tzinfo is None:
        return parsed.replace(tzinfo=IST)
    return parsed.astimezone(IST)


def _pending_notice_flow_outcome(row: Any) -> str:
    status = _optional_text(row.get("status")).lower()
    action_status = _optional_text(row.get("action_status")).lower()
    returned_at = _optional_text(row.get("returned_to_queue_at"))
    if status == "superseded":
        if action_status == "pending":
            return "Pending As Is -> Reassigned"
        if action_status == "returned_to_queue" or returned_at:
            return "Returned to Queue -> Reassigned"
        return "Reassigned"
    if action_status == "returned_to_queue" or (status == "pending" and returned_at):
        return "Returned to Queue"
    return {
        "assigned": "Assigned",
        "pending": "Pending As Is",
        "completed": "Completed",
        "closed": "Closed",
    }.get(status, status.replace("_", " ").title() or "Unknown")


def _pending_notice_assignment_end(row: Any) -> datetime | None:
    status = _optional_text(row.get("status")).lower()
    if status == "assigned":
        return None
    for field in (
        "action_at",
        "returned_to_queue_at",
        "superseded_at",
        "status_updated_at",
        "updated_at",
    ):
        parsed = _optional_datetime(row.get(field))
        if parsed is not None:
            return parsed
    return None


def _pending_notice_held_minutes(row: Any, reference_time: datetime | None = None) -> int:
    started = _optional_datetime(row.get("created_at"))
    if started is None:
        return 0
    ended = _pending_notice_assignment_end(row) or _coerce_ist(reference_time)
    return max(int((ended - started).total_seconds() // 60), 0)


def _duration_text(total_minutes: int) -> str:
    days, remaining_minutes = divmod(max(int(total_minutes), 0), 24 * 60)
    hours, minutes = divmod(remaining_minutes, 60)
    if days:
        return f"{days}d {hours}h {minutes}m"
    if hours:
        return f"{hours}h {minutes}m"
    return f"{minutes}m"


def _grouped_pending_notice_recipients(
    tasks: list[dict[str, Any]],
    ordered_users: list[Any],
    allocations: dict[int, int],
) -> list[Any]:
    """Fill fair quotas while minimizing splits of each original submitter's work."""
    if not tasks:
        return []

    users_by_id = {int(user["id"]): user for user in ordered_users}
    user_rank = {int(user["id"]): index for index, user in enumerate(ordered_users)}
    remaining = {
        user_id: int(allocations.get(user_id, 0)) for user_id in users_by_id
    }
    if sum(remaining.values()) != len(tasks):
        raise ValueError("Assignment quotas must match the number of ready ACKs.")

    grouped_task_indexes: dict[tuple[Any, ...], list[int]] = {}
    for index, task in enumerate(tasks):
        submitter_user_id = task.get("submitted_by_user_id")
        if submitter_user_id not in (None, ""):
            submitter_key = ("user", int(submitter_user_id))
        else:
            submitter_name = _normalize_name(task.get("submitted_by_name") or "")
            source_helpline = _clean_pc_name(task.get("source_pc_name") or "")
            submitter_key = (
                "legacy",
                submitter_name,
                source_helpline,
            )
        grouped_task_indexes.setdefault(submitter_key, []).append(index)

    assigned_user_ids: list[int | None] = [None] * len(tasks)
    deferred_fragments: list[list[int]] = []

    def assign_indexes(task_indexes: list[int], user_id: int) -> None:
        for task_index in task_indexes:
            assigned_user_ids[task_index] = user_id
        remaining[user_id] -= len(task_indexes)

    # First fill complete receiver quotas from large submitter batches. Any
    # smaller remainder is deferred so it can share one receiver instead of
    # causing later batches to fragment across several receivers.
    for group_indexes in grouped_task_indexes.values():
        cursor = 0
        while cursor < len(group_indexes):
            group_remaining = len(group_indexes) - cursor
            eligible_user_ids = [
                user_id
                for user_id, capacity in remaining.items()
                if 0 < capacity <= group_remaining
            ]
            if not eligible_user_ids:
                break
            user_id = max(
                eligible_user_ids,
                key=lambda value: (remaining[value], -user_rank[value]),
            )
            take = remaining[user_id]
            assign_indexes(group_indexes[cursor:cursor + take], user_id)
            cursor += take
        if cursor < len(group_indexes):
            deferred_fragments.append(group_indexes[cursor:])

    # Best-fit decreasing keeps small whole batches/remainders together where
    # the fixed fair quotas permit it. Splitting occurs only when no receiver
    # has enough quota left for the whole fragment.
    deferred_fragments.sort(key=lambda values: (-len(values), values[0]))
    for fragment_indexes in deferred_fragments:
        cursor = 0
        while cursor < len(fragment_indexes):
            fragment_remaining = len(fragment_indexes) - cursor
            sufficient_user_ids = [
                user_id
                for user_id, capacity in remaining.items()
                if capacity >= fragment_remaining
            ]
            if sufficient_user_ids:
                user_id = min(
                    sufficient_user_ids,
                    key=lambda value: (remaining[value], user_rank[value]),
                )
                assign_indexes(fragment_indexes[cursor:], user_id)
                cursor = len(fragment_indexes)
                continue

            available_user_ids = [
                user_id for user_id, capacity in remaining.items() if capacity > 0
            ]
            if not available_user_ids:
                raise ValueError("Unable to fill the calculated assignment quotas.")
            user_id = max(
                available_user_ids,
                key=lambda value: (remaining[value], -user_rank[value]),
            )
            take = min(fragment_remaining, remaining[user_id])
            assign_indexes(fragment_indexes[cursor:cursor + take], user_id)
            cursor += take

    if any(user_id is None for user_id in assigned_user_ids) or any(remaining.values()):
        raise ValueError("Unable to complete the fair grouped assignment.")
    return [users_by_id[int(user_id)] for user_id in assigned_user_ids]


def _month_label(month: str) -> str:
    try:
        parsed = datetime.strptime(month, "%Y-%m")
    except ValueError:
        return month
    return parsed.strftime("%B %Y")


def _month_bounds(month: str) -> tuple[str, str]:
    parsed = datetime.strptime(month, "%Y-%m")
    start = date(parsed.year, parsed.month, 1)
    if parsed.month == 12:
        end = date(parsed.year + 1, 1, 1)
    else:
        end = date(parsed.year, parsed.month + 1, 1)
    return start.isoformat(), end.isoformat()


def _year_months(year: int | str) -> list[str]:
    clean_year = int(year)
    return [f"{clean_year}-{month:02d}" for month in range(1, 13)]


def _normalized_status_filter(status_filter: str | None) -> str:
    return str(status_filter or "").strip().lower()


def _append_sql_status_filter(
    clauses: list[str],
    params: list[Any],
    status_filter: str | None,
) -> None:
    status = _normalized_status_filter(status_filter)
    if not status or status == "all":
        return
    if status == "pending":
        clauses.append("e.admin_status IS NULL AND e.observer_status IS NULL")
        return
    if status in VALID_DECISIONS:
        clauses.append(
            """
            (
                e.admin_status = ?
                OR (e.admin_status IS NULL AND e.observer_status = ?)
            )
            """
        )
        params.extend([status, status])
        return
    clauses.append("COALESCE(e.admin_status, e.observer_status, 'pending') = ?")
    params.append(status)


def _mongo_status_filter(status_filter: str | None) -> dict[str, Any]:
    status = _normalized_status_filter(status_filter)
    if not status or status == "all":
        return {}
    if status == "pending":
        return {"admin_status": None, "observer_status": None}
    if status in VALID_DECISIONS:
        return {
            "$or": [
                {"admin_status": status},
                {"admin_status": None, "observer_status": status},
            ]
        }
    return {
        "$expr": {
            "$eq": [
                {"$ifNull": ["$admin_status", {"$ifNull": ["$observer_status", "pending"]}]},
                status,
            ]
        }
    }


def _entry_group_key(row: Any) -> tuple[int, str] | None:
    user_id = getattr(row, "outsource_user_id", None)
    login_date = getattr(row, "login_date", None)
    if pd.isna(user_id) or pd.isna(login_date) or not str(login_date):
        return None
    return int(user_id), str(login_date)


def _pending_bulk_decision_ids(
    pending_entries: pd.DataFrame,
    accepted_entries: pd.DataFrame,
) -> tuple[list[int], list[int]]:
    if pending_entries.empty:
        return [], []

    accepted_keys = {
        key
        for row in accepted_entries.itertuples(index=False)
        if (key := _entry_group_key(row)) is not None
    }
    sorted_pending = pending_entries.sort_values(
        by=["login_time_ist", "id"],
        ascending=[True, True],
        kind="stable",
    )

    pending_by_key: dict[tuple[int, str], list[int]] = {}
    for row in sorted_pending.itertuples(index=False):
        key = _entry_group_key(row)
        if key is None:
            continue
        pending_by_key.setdefault(key, []).append(int(row.id))

    accept_ids: list[int] = []
    reject_ids: list[int] = []
    for key, entry_ids in pending_by_key.items():
        if key in accepted_keys:
            reject_ids.extend(entry_ids)
            continue
        accept_ids.append(entry_ids[0])
        reject_ids.extend(entry_ids[1:])
    return accept_ids, reject_ids


def _get_config_value(key: str, default: str = "") -> str:
    env_value = os.environ.get(key)
    if env_value:
        return env_value
    try:
        value = st.secrets.get(key, default)
    except Exception:
        return default
    return str(value) if value is not None else default


def _is_truthy(value: str) -> bool:
    return str(value or "").strip().lower() in {"1", "true", "yes", "y", "on"}


def is_mongodb_required() -> bool:
    return _is_truthy(_get_config_value(MONGODB_REQUIRED_ENV_VAR))


def hash_password(password: str) -> str:
    return hashlib.sha256(str(password or "").encode("utf-8")).hexdigest()


def verify_password(password: str, password_hash: str | None) -> bool:
    if not password_hash:
        return False
    return hmac.compare_digest(hash_password(password), str(password_hash))


def get_admin_password_hash() -> str:
    return hash_password(_get_config_value(ADMIN_PASSWORD_ENV_VAR, DEFAULT_ADMIN_PASSWORD))


@dataclass
class AttendanceService:
    """Small SQLite service for outsource login attendance."""

    db_path: str | os.PathLike[str] | None = None

    def __post_init__(self) -> None:
        self.db_path = get_default_db_path(self.db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.storage_label = f"SQLite database: {self.db_path}"
        self.initialize()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=15)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON")
        conn.execute("PRAGMA busy_timeout = 15000")
        return conn

    def get_admin_password_hash(self) -> str:
        return get_admin_password_hash()

    def initialize(self) -> None:
        """Create database tables if they do not exist."""
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    normalized_name TEXT NOT NULL,
                    mobile TEXT,
                    normalized_mobile TEXT,
                    password_hash TEXT,
                    role TEXT NOT NULL CHECK (role IN ('observer', 'outsource')),
                    agency TEXT,
                    designation TEXT,
                    gender TEXT,
                    department TEXT,
                    joined_date TEXT,
                    study TEXT,
                    details TEXT,
                    active INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT NOT NULL,
                    created_by TEXT,
                    updated_at TEXT NOT NULL
                );

                CREATE UNIQUE INDEX IF NOT EXISTS idx_att_users_role_name
                ON users(role, normalized_name);

                CREATE INDEX IF NOT EXISTS idx_att_users_role_active_name
                ON users(role, active, name COLLATE NOCASE);

                CREATE TABLE IF NOT EXISTS login_entries (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    outsource_user_id INTEGER NOT NULL,
                    outsource_name TEXT NOT NULL,
                    pc_name TEXT NOT NULL,
                    ip_address TEXT,
                    login_time_ist TEXT NOT NULL,
                    login_date TEXT NOT NULL,
                    shift_code TEXT NOT NULL,
                    shift_name TEXT NOT NULL,
                    created_at TEXT NOT NULL,
                    observer_status TEXT CHECK (
                        observer_status IN ('accepted', 'rejected') OR observer_status IS NULL
                    ),
                    observer_by TEXT,
                    observer_decided_at TEXT,
                    observer_remarks TEXT,
                    admin_status TEXT CHECK (
                        admin_status IN ('accepted', 'rejected') OR admin_status IS NULL
                    ),
                    admin_by TEXT,
                    admin_decided_at TEXT,
                    admin_remarks TEXT,
                    FOREIGN KEY(outsource_user_id) REFERENCES users(id)
                );

                CREATE INDEX IF NOT EXISTS idx_att_entries_login_date
                ON login_entries(login_date);

                CREATE INDEX IF NOT EXISTS idx_att_entries_date_time_id
                ON login_entries(login_date, login_time_ist DESC, id DESC);

                CREATE INDEX IF NOT EXISTS idx_att_entries_user_date
                ON login_entries(outsource_user_id, login_date);

                CREATE INDEX IF NOT EXISTS idx_att_entries_user_date_time_id
                ON login_entries(outsource_user_id, login_date, login_time_ist DESC, id DESC);

                CREATE INDEX IF NOT EXISTS idx_att_entries_status_date
                ON login_entries(admin_status, observer_status, login_date);

                CREATE TABLE IF NOT EXISTS cl_entries (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    outsource_user_id INTEGER NOT NULL,
                    outsource_name TEXT NOT NULL,
                    cl_date TEXT NOT NULL,
                    remarks TEXT,
                    created_at TEXT NOT NULL,
                    created_by TEXT,
                    updated_at TEXT NOT NULL,
                    updated_by TEXT,
                    FOREIGN KEY(outsource_user_id) REFERENCES users(id)
                );

                CREATE UNIQUE INDEX IF NOT EXISTS idx_att_cl_user_date
                ON cl_entries(outsource_user_id, cl_date);

                CREATE INDEX IF NOT EXISTS idx_att_cl_date
                ON cl_entries(cl_date);

                CREATE TABLE IF NOT EXISTS pending_notice_submissions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    outsource_user_id INTEGER NOT NULL,
                    outsource_name TEXT NOT NULL,
                    pc_name TEXT NOT NULL,
                    submission_date TEXT NOT NULL,
                    shift_code TEXT NOT NULL,
                    shift_name TEXT NOT NULL,
                    shift_scheme TEXT NOT NULL DEFAULT 'notice_3_shift_v1',
                    acknowledgement_number TEXT,
                    pending_count INTEGER NOT NULL CHECK (pending_count >= 0),
                    remarks TEXT NOT NULL,
                    created_at TEXT NOT NULL,
                    FOREIGN KEY(outsource_user_id) REFERENCES users(id)
                );

                DROP INDEX IF EXISTS idx_pending_notice_submission_once;

                CREATE INDEX IF NOT EXISTS idx_pending_notice_submission_date_shift
                ON pending_notice_submissions(submission_date, shift_code, created_at DESC);

                CREATE TABLE IF NOT EXISTS pending_notice_items (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    submission_id INTEGER NOT NULL,
                    item_number INTEGER NOT NULL,
                    status TEXT NOT NULL DEFAULT 'unassigned' CHECK (
                        status IN ('unassigned', 'assigned', 'pending', 'completed', 'closed')
                    ),
                    current_assignment_id INTEGER,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    FOREIGN KEY(submission_id) REFERENCES pending_notice_submissions(id)
                );

                CREATE UNIQUE INDEX IF NOT EXISTS idx_pending_notice_item_number
                ON pending_notice_items(submission_id, item_number);

                CREATE INDEX IF NOT EXISTS idx_pending_notice_item_status
                ON pending_notice_items(status, id);

                CREATE TABLE IF NOT EXISTS pending_notice_batches (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    assignment_date TEXT NOT NULL,
                    new_pending_count INTEGER NOT NULL,
                    carry_forward_count INTEGER NOT NULL,
                    total_count INTEGER NOT NULL,
                    selected_employee_ids TEXT NOT NULL,
                    selected_employee_names TEXT NOT NULL,
                    assigned_by_role TEXT NOT NULL,
                    assigned_by TEXT NOT NULL,
                    created_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_pending_notice_batch_date
                ON pending_notice_batches(assignment_date, id DESC);

                CREATE TABLE IF NOT EXISTS pending_notice_assignments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER,
                    item_id INTEGER NOT NULL,
                    assignee_user_id INTEGER NOT NULL,
                    assignee_name TEXT NOT NULL,
                    assignment_date TEXT NOT NULL,
                    assigned_by_role TEXT NOT NULL,
                    assigned_by TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'assigned' CHECK (
                        status IN ('assigned', 'pending', 'completed', 'closed', 'superseded')
                    ),
                    remarks TEXT,
                    status_updated_at TEXT,
                    status_updated_by TEXT,
                    returned_to_queue_at TEXT,
                    returned_to_queue_by TEXT,
                    action_status TEXT,
                    action_at TEXT,
                    action_by TEXT,
                    superseded_at TEXT,
                    superseded_by TEXT,
                    created_at TEXT NOT NULL,
                    updated_at TEXT NOT NULL,
                    FOREIGN KEY(batch_id) REFERENCES pending_notice_batches(id),
                    FOREIGN KEY(item_id) REFERENCES pending_notice_items(id),
                    FOREIGN KEY(assignee_user_id) REFERENCES users(id)
                );

                CREATE INDEX IF NOT EXISTS idx_pending_notice_assignment_assignee_status
                ON pending_notice_assignments(assignee_user_id, status, assignment_date);

                CREATE INDEX IF NOT EXISTS idx_pending_notice_assignment_item
                ON pending_notice_assignments(item_id, id DESC);

                CREATE TABLE IF NOT EXISTS audit_log (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    event_type TEXT NOT NULL,
                    actor_role TEXT,
                    actor_name TEXT,
                    entry_id INTEGER,
                    user_id INTEGER,
                    details TEXT,
                    created_at TEXT NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_att_audit_created_at
                ON audit_log(created_at);
                """
            )
            self._migrate_user_columns(conn)
            self._migrate_login_entry_columns(conn)
            self._migrate_pending_notice_columns(conn)

    def _migrate_user_columns(self, conn: sqlite3.Connection) -> None:
        existing_columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(users)").fetchall()
        }
        migrations = {
            "mobile": "ALTER TABLE users ADD COLUMN mobile TEXT",
            "normalized_mobile": "ALTER TABLE users ADD COLUMN normalized_mobile TEXT",
            "password_hash": "ALTER TABLE users ADD COLUMN password_hash TEXT",
            "agency": "ALTER TABLE users ADD COLUMN agency TEXT",
            "designation": "ALTER TABLE users ADD COLUMN designation TEXT",
            "gender": "ALTER TABLE users ADD COLUMN gender TEXT",
            "department": "ALTER TABLE users ADD COLUMN department TEXT",
            "joined_date": "ALTER TABLE users ADD COLUMN joined_date TEXT",
            "study": "ALTER TABLE users ADD COLUMN study TEXT",
            "details": "ALTER TABLE users ADD COLUMN details TEXT",
        }
        for column, statement in migrations.items():
            if column not in existing_columns:
                conn.execute(statement)
        conn.execute(
            "UPDATE users SET agency = ? WHERE role = 'outsource' AND TRIM(COALESCE(agency, '')) = ''",
            (DEFAULT_AGENCY,),
        )

        conn.execute(
            """
            CREATE UNIQUE INDEX IF NOT EXISTS idx_att_users_role_mobile
            ON users(role, normalized_mobile)
            WHERE normalized_mobile IS NOT NULL AND normalized_mobile <> ''
            """
        )

    def _migrate_login_entry_columns(self, conn: sqlite3.Connection) -> None:
        existing_columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(login_entries)").fetchall()
        }
        if "ip_address" not in existing_columns:
            conn.execute("ALTER TABLE login_entries ADD COLUMN ip_address TEXT")

    def _migrate_pending_notice_columns(self, conn: sqlite3.Connection) -> None:
        existing_columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(pending_notice_submissions)").fetchall()
        }
        if "acknowledgement_number" not in existing_columns:
            conn.execute(
                "ALTER TABLE pending_notice_submissions ADD COLUMN acknowledgement_number TEXT"
            )
        if "shift_scheme" not in existing_columns:
            conn.execute(
                "ALTER TABLE pending_notice_submissions ADD COLUMN shift_scheme TEXT"
            )
        conn.execute(
            """
            UPDATE pending_notice_submissions
            SET shift_code = CASE
                    WHEN CAST(SUBSTR(created_at, 12, 2) AS INTEGER) >= 8
                     AND CAST(SUBSTR(created_at, 12, 2) AS INTEGER) < 14 THEN 'M'
                    WHEN CAST(SUBSTR(created_at, 12, 2) AS INTEGER) >= 14
                     AND CAST(SUBSTR(created_at, 12, 2) AS INTEGER) < 20 THEN 'E'
                    ELSE 'N'
                END,
                shift_name = CASE
                    WHEN CAST(SUBSTR(created_at, 12, 2) AS INTEGER) >= 8
                     AND CAST(SUBSTR(created_at, 12, 2) AS INTEGER) < 14 THEN 'Morning'
                    WHEN CAST(SUBSTR(created_at, 12, 2) AS INTEGER) >= 14
                     AND CAST(SUBSTR(created_at, 12, 2) AS INTEGER) < 20 THEN 'Evening'
                    ELSE 'Night'
                END,
                shift_scheme = ?
            WHERE COALESCE(shift_scheme, '') <> ?
            """,
            (NOTICE_SHIFT_SCHEME, NOTICE_SHIFT_SCHEME),
        )
        conn.execute("DROP INDEX IF EXISTS idx_pending_notice_submission_once")
        conn.execute(
            """
            CREATE UNIQUE INDEX IF NOT EXISTS idx_pending_notice_acknowledgement_number
            ON pending_notice_submissions(acknowledgement_number)
            WHERE acknowledgement_number IS NOT NULL AND acknowledgement_number <> ''
            """
        )
        assignment_columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(pending_notice_assignments)").fetchall()
        }
        if "returned_to_queue_at" not in assignment_columns:
            conn.execute(
                "ALTER TABLE pending_notice_assignments ADD COLUMN returned_to_queue_at TEXT"
            )
        if "returned_to_queue_by" not in assignment_columns:
            conn.execute(
                "ALTER TABLE pending_notice_assignments ADD COLUMN returned_to_queue_by TEXT"
            )
        assignment_migrations = {
            "action_status": "ALTER TABLE pending_notice_assignments ADD COLUMN action_status TEXT",
            "action_at": "ALTER TABLE pending_notice_assignments ADD COLUMN action_at TEXT",
            "action_by": "ALTER TABLE pending_notice_assignments ADD COLUMN action_by TEXT",
            "superseded_at": "ALTER TABLE pending_notice_assignments ADD COLUMN superseded_at TEXT",
            "superseded_by": "ALTER TABLE pending_notice_assignments ADD COLUMN superseded_by TEXT",
        }
        for column, statement in assignment_migrations.items():
            if column not in assignment_columns:
                conn.execute(statement)
        legacy_action_events = conn.execute(
            """
            SELECT actor_name, details, created_at
            FROM audit_log
            WHERE event_type = 'pending_notice_status_updated'
            ORDER BY id
            """
        ).fetchall()
        for event in legacy_action_events:
            match = re.search(
                r"Assignment #(\d+).* changed to (pending|completed|closed)\.",
                str(event["details"] or ""),
            )
            if match:
                conn.execute(
                    """
                    UPDATE pending_notice_assignments
                    SET action_status = ?, action_at = ?, action_by = ?
                    WHERE id = ? AND action_status IS NULL
                    """,
                    (
                        match.group(2), event["created_at"], event["actor_name"],
                        int(match.group(1)),
                    ),
                )
        conn.execute(
            """
            UPDATE pending_notice_assignments
            SET action_status = status,
                action_at = status_updated_at,
                action_by = status_updated_by
            WHERE action_status IS NULL
              AND status IN ('pending', 'completed', 'closed')
            """
        )
        conn.execute(
            """
            UPDATE pending_notice_assignments
            SET action_status = 'returned_to_queue',
                action_at = returned_to_queue_at,
                action_by = returned_to_queue_by
            WHERE action_status IS NULL
              AND returned_to_queue_at IS NOT NULL
            """
        )
        conn.execute(
            """
            UPDATE pending_notice_assignments
            SET action_status = 'pending',
                action_at = status_updated_at,
                action_by = status_updated_by
            WHERE action_status IS NULL
              AND status = 'superseded'
              AND TRIM(COALESCE(remarks, '')) <> ''
            """
        )
        conn.execute(
            """
            UPDATE pending_notice_assignments
            SET superseded_at = status_updated_at,
                superseded_by = status_updated_by
            WHERE status = 'superseded'
              AND superseded_at IS NULL
            """
        )

    def reset_all_data(self) -> None:
        """Remove all attendance data and reset local integer IDs."""
        with self._connect() as conn:
            conn.execute("DELETE FROM audit_log")
            conn.execute("DELETE FROM pending_notice_assignments")
            conn.execute("DELETE FROM pending_notice_batches")
            conn.execute("DELETE FROM pending_notice_items")
            conn.execute("DELETE FROM pending_notice_submissions")
            conn.execute("DELETE FROM cl_entries")
            conn.execute("DELETE FROM login_entries")
            conn.execute("DELETE FROM users")
            conn.execute(
                """DELETE FROM sqlite_sequence WHERE name IN (
                    'audit_log', 'pending_notice_assignments', 'pending_notice_batches',
                    'pending_notice_items', 'pending_notice_submissions',
                    'cl_entries', 'login_entries', 'users'
                )"""
            )

    def _log_event(
        self,
        conn: sqlite3.Connection,
        event_type: str,
        actor_role: str | None = None,
        actor_name: str | None = None,
        entry_id: int | None = None,
        user_id: int | None = None,
        details: str | None = None,
    ) -> None:
        conn.execute(
            """
            INSERT INTO audit_log (
                event_type, actor_role, actor_name, entry_id, user_id, details, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (event_type, actor_role, actor_name, entry_id, user_id, details, _timestamp()),
        )

    def add_user(
        self,
        name: str,
        role: str,
        mobile: str,
        password: str = "",
        designation: str = "",
        joined_date: Any = "",
        details: str = "",
        gender: str = "",
        department: str = "",
        study: str = "",
        created_by: str = "Admin",
        agency: str = DEFAULT_AGENCY,
    ) -> int:
        """Add an observer or outsource user."""
        role = str(role or "").strip().lower()
        clean_name = _clean_name(name)
        clean_mobile = _clean_mobile(mobile)
        if role not in VALID_USER_ROLES:
            raise ValueError("User role must be observer or outsource.")
        if not clean_name:
            raise ValueError("User name is required.")
        if not clean_mobile:
            raise ValueError("Mobile number is required.")

        created_by = _clean_name(created_by) or "Admin"
        normalized = _normalize_name(clean_name)
        password_hash = None
        if role == "observer":
            password_hash = hash_password(str(password or "").strip() or clean_mobile)
        timestamp = _timestamp()
        clean_department = _clean_department(department or designation)
        clean_gender = _clean_gender(gender)
        clean_joined_date = _clean_joined_date(joined_date)
        clean_study = _clean_text(study)

        with self._connect() as conn:
            try:
                cursor = conn.execute(
                    """
                    INSERT INTO users (
                        name, normalized_name, mobile, normalized_mobile, password_hash,
                        role, agency, designation, gender, department, joined_date, study,
                        details, active, created_at, created_by, updated_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?, ?)
                    """,
                    (
                        clean_name,
                        normalized,
                        clean_mobile,
                        clean_mobile,
                        password_hash,
                        role,
                        _clean_agency(role, agency),
                        _clean_text(designation) or clean_department,
                        clean_gender,
                        clean_department,
                        clean_joined_date,
                        clean_study,
                        str(details or "").strip(),
                        timestamp,
                        created_by,
                        timestamp,
                    ),
                )
                user_id = int(cursor.lastrowid)
                self._log_event(
                    conn,
                    "user_created",
                    actor_role="admin",
                    actor_name=created_by,
                    user_id=user_id,
                    details=f"{role} user {clean_name} created with mobile {clean_mobile}",
                )
                return user_id
            except sqlite3.IntegrityError as exc:
                row = conn.execute(
                    """
                    SELECT id, active FROM users
                    WHERE role = ? AND normalized_name = ?
                    """,
                    (role, normalized),
                ).fetchone()
                if row and not bool(row["active"]):
                    conn.execute(
                        """
                        UPDATE users
                        SET active = 1,
                            name = ?,
                            mobile = ?,
                            normalized_mobile = ?,
                            password_hash = ?,
                            agency = ?,
                            designation = ?,
                            gender = ?,
                            department = ?,
                            joined_date = ?,
                            study = ?,
                            details = ?,
                            updated_at = ?
                        WHERE id = ?
                        """,
                        (
                            clean_name,
                            clean_mobile,
                            clean_mobile,
                            password_hash,
                            _clean_agency(role, agency),
                            _clean_text(designation) or clean_department,
                            clean_gender,
                            clean_department,
                            clean_joined_date,
                            clean_study,
                            str(details or "").strip(),
                            timestamp,
                            row["id"],
                        ),
                    )
                    self._log_event(
                        conn,
                        "user_reactivated",
                        actor_role="admin",
                        actor_name=created_by,
                        user_id=int(row["id"]),
                        details=f"{role} user {clean_name} reactivated with updated login details",
                    )
                    return int(row["id"])
                raise ValueError(
                    f"Active {role} user already exists with this name or mobile number."
                ) from exc

    def update_user_profile(
        self,
        user_id: int,
        name: str,
        mobile: str,
        role: str,
        designation: str = "",
        joined_date: Any = "",
        details: str = "",
        gender: str = "",
        department: str = "",
        study: str = "",
        password: str = "",
        actor_name: str = "Admin",
        agency: str | None = None,
    ) -> None:
        """Update user details and optionally reset the login password."""
        role = str(role or "").strip().lower()
        clean_name = _clean_name(name)
        clean_mobile = _clean_mobile(mobile)
        if role not in VALID_USER_ROLES:
            raise ValueError("User role must be observer or outsource.")
        if not clean_name:
            raise ValueError("User name is required.")
        if not clean_mobile:
            raise ValueError("Mobile number is required.")

        clean_department = _clean_department(department or designation)
        set_clauses = [
            "name = ?",
            "normalized_name = ?",
            "mobile = ?",
            "normalized_mobile = ?",
            "role = ?",
            "designation = ?",
            "gender = ?",
            "department = ?",
            "joined_date = ?",
            "study = ?",
            "details = ?",
            "updated_at = ?",
        ]
        values: list[Any] = [
            clean_name,
            _normalize_name(clean_name),
            clean_mobile,
            clean_mobile,
            role,
            _clean_text(designation) or clean_department,
            _clean_gender(gender),
            clean_department,
            _clean_joined_date(joined_date),
            _clean_text(study),
            str(details or "").strip(),
            _timestamp(),
        ]
        if agency is not None or role == "observer":
            set_clauses.append("agency = ?")
            values.append(_clean_agency(role, agency or ""))
        else:
            set_clauses.append("agency = COALESCE(NULLIF(agency, ''), ?)")
            values.append(DEFAULT_AGENCY)
        if role == "observer" and str(password or "").strip():
            set_clauses.insert(4, "password_hash = ?")
            values.insert(4, hash_password(password))
        elif role == "outsource":
            set_clauses.insert(4, "password_hash = NULL")
        values.append(user_id)

        with self._connect() as conn:
            row = conn.execute("SELECT id FROM users WHERE id = ?", (user_id,)).fetchone()
            if row is None:
                raise ValueError("User not found.")
            try:
                conn.execute(
                    f"""
                    UPDATE users
                    SET {", ".join(set_clauses)}
                    WHERE id = ?
                    """,
                    values,
                )
            except sqlite3.IntegrityError as exc:
                raise ValueError("Another user already has this name or mobile number.") from exc

            self._log_event(
                conn,
                "user_profile_updated",
                actor_role="admin",
                actor_name=_clean_name(actor_name) or "Admin",
                user_id=user_id,
                details=f"{role} user {clean_name} profile updated",
            )

    def set_user_active(self, user_id: int, active: bool, actor_name: str = "Admin") -> None:
        timestamp = _timestamp()
        with self._connect() as conn:
            row = conn.execute("SELECT id, name, role FROM users WHERE id = ?", (user_id,)).fetchone()
            if row is None:
                raise ValueError("User not found.")
            conn.execute(
                "UPDATE users SET active = ?, updated_at = ? WHERE id = ?",
                (1 if active else 0, timestamp, user_id),
            )
            action = "user_reactivated" if active else "user_deactivated"
            self._log_event(
                conn,
                action,
                actor_role="admin",
                actor_name=_clean_name(actor_name) or "Admin",
                user_id=user_id,
                details=f"{row['role']} user {row['name']} {'activated' if active else 'deactivated'}",
            )

    def list_users(self, role: str | None = None, active: bool | None = None) -> pd.DataFrame:
        clauses: list[str] = []
        params: list[Any] = []
        if role:
            clauses.append("role = ?")
            params.append(role)
        if active is not None:
            clauses.append("active = ?")
            params.append(1 if active else 0)

        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        query = f"""
            SELECT
                id,
                name,
                mobile,
                role,
                agency,
                designation,
                gender,
                department,
                joined_date,
                study,
                details,
                active,
                CASE WHEN password_hash IS NULL OR password_hash = '' THEN 0 ELSE 1 END AS has_password,
                created_at,
                created_by,
                updated_at
            FROM users
            {where}
            ORDER BY role, active DESC, name COLLATE NOCASE
        """
        with self._connect() as conn:
            df = pd.read_sql_query(query, conn, params=params)
        if not df.empty:
            df["active"] = df["active"].astype(bool)
            df["has_password"] = df["has_password"].astype(bool)
        return df

    def authenticate_user(
        self,
        user_id: int,
        password: str,
        role: str,
    ) -> dict[str, Any] | None:
        """Return an active user if the password matches."""
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT id, name, mobile, role, designation, department, password_hash
                FROM users
                WHERE id = ? AND role = ? AND active = 1
                """,
                (user_id, role),
            ).fetchone()
            if row is None or not verify_password(password, row["password_hash"]):
                return None

            self._log_event(
                conn,
                "user_login",
                actor_role=role,
                actor_name=row["name"],
                user_id=int(row["id"]),
                details=f"{role} login successful",
            )
            return {
                "id": int(row["id"]),
                "name": row["name"],
                "mobile": row["mobile"] or "",
                "role": row["role"],
                "designation": row["designation"] or row["department"] or "",
                "department": row["department"] or row["designation"] or "",
            }

    def authenticate_outsource_user(
        self,
        user_id: int,
        mobile: str,
    ) -> dict[str, Any] | None:
        """Return an active outsource user when the mobile number matches."""
        clean_mobile = _clean_mobile(mobile)
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT id, name, mobile, role, designation, department
                FROM users
                WHERE id = ?
                    AND role = 'outsource'
                    AND active = 1
                    AND normalized_mobile = ?
                """,
                (user_id, clean_mobile),
            ).fetchone()
            if row is None:
                return None

            self._log_event(
                conn,
                "user_login",
                actor_role="outsource",
                actor_name=row["name"],
                user_id=int(row["id"]),
                details="outsource mobile verification successful",
            )
            return {
                "id": int(row["id"]),
                "name": row["name"],
                "mobile": row["mobile"] or "",
                "role": row["role"],
                "designation": row["designation"] or row["department"] or "",
                "department": row["department"] or row["designation"] or "",
            }

    def submit_login(
        self,
        outsource_user_id: int,
        pc_name: str,
        login_at: datetime | None = None,
        ip_address: str = "",
    ) -> int:
        """Submit a login entry from the outsource page."""
        clean_pc = _clean_pc_name(pc_name)
        if not clean_pc:
            raise ValueError("PC name is required.")

        login_time = _coerce_ist(login_at)
        shift_code, shift_name = classify_shift(login_time)
        timestamp = _timestamp()
        clean_ip = _clean_ip_address(ip_address)

        with self._connect() as conn:
            user = conn.execute(
                """
                SELECT id, name FROM users
                WHERE id = ? AND role = 'outsource' AND active = 1
                """,
                (outsource_user_id,),
            ).fetchone()
            if user is None:
                raise ValueError("Select an active outsource user.")

            existing = conn.execute(
                """
                SELECT 1 FROM login_entries
                WHERE outsource_user_id = ? AND login_date = ?
                LIMIT 1
                """,
                (int(user["id"]), login_time.date().isoformat()),
            ).fetchone()
            if existing is not None:
                raise ValueError(ALREADY_LOGGED_IN_TODAY_MESSAGE)

            cursor = conn.execute(
                """
                INSERT INTO login_entries (
                    outsource_user_id, outsource_name, pc_name, ip_address, login_time_ist,
                    login_date, shift_code, shift_name, created_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    int(user["id"]),
                    user["name"],
                    clean_pc,
                    clean_ip,
                    login_time.isoformat(timespec="seconds"),
                    login_time.date().isoformat(),
                    shift_code,
                    shift_name,
                    timestamp,
                ),
            )
            entry_id = int(cursor.lastrowid)
            self._log_event(
                conn,
                "login_submitted",
                actor_role="outsource",
                actor_name=user["name"],
                entry_id=entry_id,
                user_id=int(user["id"]),
                details=f"{user['name']} submitted login from {clean_pc} as {shift_code} IP {clean_ip or 'unknown'}",
            )
            return entry_id

    def add_manual_login(
        self,
        outsource_user_id: int,
        login_date: Any,
        shift_code: str = "G",
        remarks: str = "",
        actor_name: str = "Admin",
    ) -> int:
        """Admin-add an accepted attendance entry for a user on a given date."""
        clean_date = _clean_required_iso_date(login_date, "Login date")
        shift_code = str(shift_code or "").strip().upper()
        if shift_code not in SHIFT_LABELS:
            raise ValueError("Select a valid shift.")
        shift_name = SHIFT_LABELS[shift_code]
        actor_name = _clean_name(actor_name) or "Admin"
        clean_remarks = str(remarks or "").strip()
        login_time = datetime.combine(
            date.fromisoformat(clean_date),
            SHIFT_REPRESENTATIVE_TIME[shift_code],
            tzinfo=IST,
        )
        timestamp = _timestamp()

        with self._connect() as conn:
            user = conn.execute(
                """
                SELECT id, name FROM users
                WHERE id = ? AND role = 'outsource' AND active = 1
                """,
                (outsource_user_id,),
            ).fetchone()
            if user is None:
                raise ValueError("Select an active outsource user.")

            existing = conn.execute(
                """
                SELECT 1 FROM login_entries
                WHERE outsource_user_id = ? AND login_date = ?
                LIMIT 1
                """,
                (int(user["id"]), clean_date),
            ).fetchone()
            if existing is not None:
                raise ValueError("An attendance entry already exists for this user on this date.")

            cursor = conn.execute(
                """
                INSERT INTO login_entries (
                    outsource_user_id, outsource_name, pc_name, ip_address, login_time_ist,
                    login_date, shift_code, shift_name, created_at,
                    admin_status, admin_by, admin_decided_at, admin_remarks
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'accepted', ?, ?, ?)
                """,
                (
                    int(user["id"]),
                    user["name"],
                    "ADMIN ENTRY",
                    "",
                    login_time.isoformat(timespec="seconds"),
                    clean_date,
                    shift_code,
                    shift_name,
                    timestamp,
                    actor_name,
                    timestamp,
                    clean_remarks or "Added manually by admin.",
                ),
            )
            entry_id = int(cursor.lastrowid)
            self._log_event(
                conn,
                "admin_manual_login",
                actor_role="admin",
                actor_name=actor_name,
                entry_id=entry_id,
                user_id=int(user["id"]),
                details=f"Attendance added for {user['name']} on {clean_date} as {shift_code}",
            )
            return entry_id

    def update_entry_shift(
        self,
        entry_id: int,
        shift_code: str,
        actor_name: str = "Admin",
    ) -> None:
        """Admin override of the shift recorded on an existing login entry."""
        shift_code = str(shift_code or "").strip().upper()
        if shift_code not in SHIFT_LABELS:
            raise ValueError("Select a valid shift.")
        shift_name = SHIFT_LABELS[shift_code]
        actor_name = _clean_name(actor_name) or "Admin"

        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT id, outsource_user_id, outsource_name, shift_code
                FROM login_entries
                WHERE id = ?
                """,
                (entry_id,),
            ).fetchone()
            if row is None:
                raise ValueError("Entry not found.")

            conn.execute(
                "UPDATE login_entries SET shift_code = ?, shift_name = ? WHERE id = ?",
                (shift_code, shift_name, entry_id),
            )
            self._log_event(
                conn,
                "admin_shift_changed",
                actor_role="admin",
                actor_name=actor_name,
                entry_id=int(entry_id),
                user_id=int(row["outsource_user_id"]),
                details=(
                    f"Shift for {row['outsource_name']} changed "
                    f"from {row['shift_code']} to {shift_code}"
                ),
            )

    def decide_entry(
        self,
        entry_id: int,
        decision: str,
        actor_role: str,
        actor_name: str,
        remarks: str = "",
    ) -> None:
        """Accept or reject a login entry as observer or admin."""
        decision = str(decision or "").strip().lower()
        actor_role = str(actor_role or "").strip().lower()
        actor_name = _clean_name(actor_name) or actor_role.title()
        remarks = str(remarks or "").strip()

        if decision not in VALID_DECISIONS:
            raise ValueError("Decision must be accepted or rejected.")
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Actor role must be observer or admin.")

        timestamp = _timestamp()
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT id, observer_status, admin_status FROM login_entries
                WHERE id = ?
                """,
                (entry_id,),
            ).fetchone()
            if row is None:
                raise ValueError("Entry not found.")
            if actor_role == "observer" and (row["observer_status"] or row["admin_status"]):
                raise ValueError("Observer can decide only pending entries.")

            if actor_role == "admin":
                conn.execute(
                    """
                    UPDATE login_entries
                    SET admin_status = ?, admin_by = ?, admin_decided_at = ?, admin_remarks = ?
                    WHERE id = ?
                    """,
                    (decision, actor_name, timestamp, remarks, entry_id),
                )
            else:
                conn.execute(
                    """
                    UPDATE login_entries
                    SET observer_status = ?, observer_by = ?, observer_decided_at = ?,
                        observer_remarks = ?
                    WHERE id = ?
                    """,
                    (decision, actor_name, timestamp, remarks, entry_id),
                )

            self._log_event(
                conn,
                f"{actor_role}_{decision}",
                actor_role=actor_role,
                actor_name=actor_name,
                entry_id=entry_id,
                details=remarks or None,
            )

    def accept_pending_reject_duplicates(
        self,
        actor_role: str,
        actor_name: str,
        month: str | None = None,
        outsource_user_id: int | None = None,
    ) -> dict[str, int]:
        actor_role = str(actor_role or "").strip().lower()
        actor_name = _clean_name(actor_name) or actor_role.title()
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Actor role must be observer or admin.")

        pending_entries = self.list_entries(
            month=month,
            status_filter="pending",
            outsource_user_id=outsource_user_id,
        )
        accepted_entries = self.list_entries(
            month=month,
            status_filter="accepted",
            outsource_user_id=outsource_user_id,
        )
        accept_ids, reject_ids = _pending_bulk_decision_ids(pending_entries, accepted_entries)

        for entry_id in accept_ids:
            self.decide_entry(
                entry_id=entry_id,
                decision="accepted",
                actor_role=actor_role,
                actor_name=actor_name,
                remarks="Bulk accepted pending entry.",
            )
        for entry_id in reject_ids:
            self.decide_entry(
                entry_id=entry_id,
                decision="rejected",
                actor_role=actor_role,
                actor_name=actor_name,
                remarks="Bulk rejected duplicate pending entry.",
            )

        return {
            "pending": int(len(pending_entries)),
            "accepted": len(accept_ids),
            "rejected": len(reject_ids),
        }

    def submit_pending_notice(
        self,
        outsource_user_id: int,
        acknowledgement_number: str,
        remarks: str,
        pc_name: str,
        submitted_at: datetime | None = None,
    ) -> int:
        """Save one 14-digit pending ACK as one Notice work item."""
        clean_acknowledgement_number = _clean_acknowledgement_number(acknowledgement_number)
        clean_remarks = str(remarks or "").strip()
        clean_pc = _clean_helpline(pc_name)
        if not clean_remarks:
            raise ValueError("Remarks are required for the pending acknowledgement.")

        submitted_time = _coerce_ist(submitted_at)
        shift_code, shift_name = classify_notice_shift(submitted_time)
        timestamp = _timestamp()
        with self._connect() as conn:
            user = conn.execute(
                """
                SELECT id, name, department, designation
                FROM users
                WHERE id = ? AND role = 'outsource' AND active = 1
                """,
                (int(outsource_user_id),),
            ).fetchone()
            if user is None or not _is_notice_department(
                user["department"] or user["designation"]
            ):
                raise ValueError("Pending acknowledgements are available only to active Notice employees.")

            try:
                cursor = conn.execute(
                    """
                    INSERT INTO pending_notice_submissions (
                        outsource_user_id, outsource_name, pc_name, submission_date,
                        shift_code, shift_name, shift_scheme, acknowledgement_number,
                        pending_count, remarks, created_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?)
                    """,
                    (
                        int(user["id"]),
                        user["name"],
                        clean_pc,
                        submitted_time.date().isoformat(),
                        shift_code,
                        shift_name,
                        NOTICE_SHIFT_SCHEME,
                        clean_acknowledgement_number,
                        clean_remarks,
                        timestamp,
                    ),
                )
            except sqlite3.IntegrityError as exc:
                raise ValueError(
                    "This 14-digit ACK number has already been submitted."
                ) from exc

            submission_id = int(cursor.lastrowid)
            conn.execute(
                """
                INSERT INTO pending_notice_items (
                    submission_id, item_number, status, created_at, updated_at
                )
                VALUES (?, 1, 'unassigned', ?, ?)
                """,
                (submission_id, timestamp, timestamp),
            )
            self._log_event(
                conn,
                "pending_notice_submitted",
                actor_role="outsource",
                actor_name=user["name"],
                user_id=int(user["id"]),
                details=(
                    f"Pending ACK {clean_acknowledgement_number}, report #{submission_id}, "
                    f"shift {shift_code}, {clean_pc}. Remarks: {clean_remarks}"
                ),
            )
            return submission_id

    def list_pending_notice_submissions(
        self,
        submission_date: Any | None = None,
        shift_code: str | None = None,
        outsource_user_id: int | None = None,
        limit: int | None = None,
    ) -> pd.DataFrame:
        clauses: list[str] = []
        params: list[Any] = []
        if submission_date is not None:
            clauses.append("s.submission_date = ?")
            params.append(_clean_required_iso_date(submission_date, "Submission date"))
        if shift_code:
            clauses.append("s.shift_code = ?")
            params.append(str(shift_code).strip().upper())
        if outsource_user_id:
            clauses.append("s.outsource_user_id = ?")
            params.append(int(outsource_user_id))
        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        limit_clause = ""
        if limit is not None:
            limit_clause = "LIMIT ?"
            params.append(max(int(limit), 0))
        with self._connect() as conn:
            df = pd.read_sql_query(
                f"""
                SELECT
                    s.id, s.outsource_user_id, s.outsource_name,
                    COALESCE(u.active, 0) AS outsource_active,
                    s.pc_name, s.submission_date, s.shift_code, s.shift_name,
                    s.acknowledgement_number, s.pending_count, s.remarks, s.created_at
                FROM pending_notice_submissions s
                LEFT JOIN users u ON u.id = s.outsource_user_id
                {where}
                ORDER BY s.submission_date DESC, s.created_at DESC, s.id DESC
                {limit_clause}
                """,
                conn,
                params=params,
            )
        if not df.empty:
            df["outsource_active"] = df["outsource_active"].astype(bool)
        return df.reset_index(drop=True)

    def get_pending_notice_metrics(self, as_of_date: Any | None = None) -> dict[str, int]:
        clean_date = _clean_required_iso_date(as_of_date or now_ist().date(), "Dashboard date")
        with self._connect() as conn:
            reports = conn.execute(
                """
                SELECT COUNT(*) AS reports,
                       COUNT(DISTINCT outsource_user_id) AS reporters,
                       COALESCE(SUM(pending_count), 0) AS submitted
                FROM pending_notice_submissions
                WHERE submission_date = ?
                """,
                (clean_date,),
            ).fetchone()
            queue = conn.execute(
                """
                SELECT
                    COALESCE(SUM(CASE
                        WHEN i.status = 'unassigned' AND s.submission_date = ? THEN 1 ELSE 0
                    END), 0) AS new_pending,
                    COALESCE(SUM(CASE
                        WHEN i.status = 'unassigned' AND s.submission_date < ? THEN 1
                        WHEN i.status = 'pending' AND a.assignment_date <= ? THEN 1
                        WHEN i.status = 'assigned' AND a.assignment_date < ? THEN 1
                        ELSE 0
                    END), 0) AS carry_forward,
                    COALESCE(SUM(CASE
                        WHEN i.status = 'assigned' AND a.assignment_date = ? THEN 1
                        ELSE 0
                    END), 0) AS assigned_today,
                    COALESCE(SUM(CASE WHEN i.status = 'completed' THEN 1 ELSE 0 END), 0) AS completed,
                    COALESCE(SUM(CASE WHEN i.status = 'closed' THEN 1 ELSE 0 END), 0) AS closed,
                    COALESCE(SUM(CASE
                        WHEN i.status IN ('unassigned', 'assigned', 'pending') THEN 1 ELSE 0
                    END), 0) AS outstanding
                FROM pending_notice_items i
                JOIN pending_notice_submissions s ON s.id = i.submission_id
                LEFT JOIN pending_notice_assignments a ON a.id = i.current_assignment_id
                WHERE s.submission_date <= ?
                """,
                (clean_date, clean_date, clean_date, clean_date, clean_date, clean_date),
            ).fetchone()
        new_pending = int(queue["new_pending"] or 0)
        carry_forward = int(queue["carry_forward"] or 0)
        return {
            "reports_today": int(reports["reports"] or 0),
            "reporters_today": int(reports["reporters"] or 0),
            "submitted_today": int(reports["submitted"] or 0),
            "new_pending": new_pending,
            "carry_forward": carry_forward,
            "ready_to_assign": new_pending + carry_forward,
            "assigned_today": int(queue["assigned_today"] or 0),
            "completed": int(queue["completed"] or 0),
            "closed": int(queue["closed"] or 0),
            "outstanding": int(queue["outstanding"] or 0),
        }

    def get_pending_employee_totals(self, active: bool | None = True) -> pd.DataFrame:
        clauses = [
            "u.role = 'outsource'",
            "UPPER(COALESCE(NULLIF(TRIM(u.department), ''), u.designation, '')) IN ('NOTICE', 'N')",
        ]
        params: list[Any] = []
        if active is not None:
            clauses.append("u.active = ?")
            params.append(1 if active else 0)
        with self._connect() as conn:
            df = pd.read_sql_query(
                f"""
                SELECT
                    u.id AS outsource_user_id,
                    u.name AS outsource_name,
                    u.active,
                    COALESCE(SUM(CASE WHEN a.status = 'completed' THEN 1 ELSE 0 END), 0)
                        AS completed_count,
                    COALESCE(SUM(CASE WHEN a.status = 'closed' THEN 1 ELSE 0 END), 0)
                        AS closed_count,
                    COALESCE(SUM(CASE WHEN a.status IN ('completed', 'closed') THEN 1 ELSE 0 END), 0)
                        AS handled_total,
                    COALESCE(SUM(CASE WHEN a.status IN ('assigned', 'pending') THEN 1 ELSE 0 END), 0)
                        AS open_count
                FROM users u
                LEFT JOIN pending_notice_assignments a ON a.assignee_user_id = u.id
                WHERE {' AND '.join(clauses)}
                GROUP BY u.id, u.name, u.active
                ORDER BY handled_total ASC, u.name COLLATE NOCASE
                """,
                conn,
                params=params,
            )
        if not df.empty:
            df["active"] = df["active"].astype(bool)
        return df.reset_index(drop=True)

    def auto_assign_pending_notice(
        self,
        assignee_user_ids: list[int],
        actor_role: str,
        actor_name: str,
        assignment_date: Any | None = None,
    ) -> dict[str, Any]:
        actor_role = str(actor_role or "").strip().lower()
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Only an observer or admin can run automatic assignment.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        clean_date = _clean_required_iso_date(assignment_date or now_ist().date(), "Assignment date")
        selected_ids = list(dict.fromkeys(int(user_id) for user_id in assignee_user_ids))
        if not selected_ids:
            raise ValueError("Select at least one Notice employee for assignment.")

        timestamp = _timestamp()
        placeholders = ", ".join("?" for _ in selected_ids)
        with self._connect() as conn:
            conn.execute("BEGIN IMMEDIATE")
            users = conn.execute(
                f"""
                SELECT id, name
                FROM users
                WHERE id IN ({placeholders})
                  AND role = 'outsource'
                  AND active = 1
                  AND UPPER(COALESCE(NULLIF(TRIM(department), ''), designation, '')) IN ('NOTICE', 'N')
                ORDER BY name COLLATE NOCASE, id
                """,
                selected_ids,
            ).fetchall()
            if len(users) != len(selected_ids):
                raise ValueError("Every selected assignee must be an active Notice employee.")

            tasks = [
                dict(row)
                for row in conn.execute(
                    """
                    SELECT
                        i.id, i.status, i.current_assignment_id,
                        s.id AS submission_id,
                        s.outsource_user_id AS submitted_by_user_id,
                        s.outsource_name AS submitted_by_name,
                        s.pc_name AS source_pc_name,
                        s.submission_date, a.assignment_date AS current_assignment_date
                    FROM pending_notice_items i
                    JOIN pending_notice_submissions s ON s.id = i.submission_id
                    LEFT JOIN pending_notice_assignments a ON a.id = i.current_assignment_id
                    WHERE s.submission_date <= ?
                      AND (
                        i.status = 'unassigned'
                        OR (
                            i.status = 'pending'
                            AND a.assignment_date <= ?
                        )
                        OR (
                            i.status = 'assigned'
                            AND a.assignment_date < ?
                        )
                    )
                    ORDER BY s.submission_date, s.id, i.item_number, i.id
                    """,
                    (clean_date, clean_date, clean_date),
                ).fetchall()
            ]
            if not tasks:
                raise ValueError("There are no new or carried-forward pending items to assign.")

            totals = {
                int(row["assignee_user_id"]): int(row["handled_total"] or 0)
                for row in conn.execute(
                    f"""
                    SELECT assignee_user_id,
                           SUM(CASE WHEN status IN ('completed', 'closed') THEN 1 ELSE 0 END)
                               AS handled_total
                    FROM pending_notice_assignments
                    WHERE assignee_user_id IN ({placeholders})
                    GROUP BY assignee_user_id
                    """,
                    selected_ids,
                ).fetchall()
            }
            ordered_users = sorted(
                users,
                key=lambda row: (
                    totals.get(int(row["id"]), 0),
                    str(row["name"]).casefold(),
                    int(row["id"]),
                ),
            )
            base_count, remainder = divmod(len(tasks), len(ordered_users))
            allocations = {
                int(row["id"]): base_count + (1 if index < remainder else 0)
                for index, row in enumerate(ordered_users)
            }
            recipients = _grouped_pending_notice_recipients(
                tasks,
                ordered_users,
                allocations,
            )

            new_count = sum(
                1
                for task in tasks
                if task["status"] == "unassigned" and task["submission_date"] == clean_date
            )
            carry_count = len(tasks) - new_count
            batch_cursor = conn.execute(
                """
                INSERT INTO pending_notice_batches (
                    assignment_date, new_pending_count, carry_forward_count, total_count,
                    selected_employee_ids, selected_employee_names,
                    assigned_by_role, assigned_by, created_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    clean_date,
                    new_count,
                    carry_count,
                    len(tasks),
                    json.dumps([int(row["id"]) for row in ordered_users]),
                    json.dumps([str(row["name"]) for row in ordered_users]),
                    actor_role,
                    actor_name,
                    timestamp,
                ),
            )
            batch_id = int(batch_cursor.lastrowid)

            for task, assignee in zip(tasks, recipients):
                if task["current_assignment_id"]:
                    conn.execute(
                        """
                        UPDATE pending_notice_assignments
                        SET status = 'superseded', updated_at = ?,
                            status_updated_at = ?, status_updated_by = ?,
                            superseded_at = ?, superseded_by = ?
                        WHERE id = ?
                        """,
                        (
                            timestamp, timestamp, actor_name,
                            timestamp, actor_name, int(task["current_assignment_id"]),
                        ),
                    )
                assignment_cursor = conn.execute(
                    """
                    INSERT INTO pending_notice_assignments (
                        batch_id, item_id, assignee_user_id, assignee_name,
                        assignment_date, assigned_by_role, assigned_by,
                        status, created_at, updated_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, 'assigned', ?, ?)
                    """,
                    (
                        batch_id,
                        int(task["id"]),
                        int(assignee["id"]),
                        str(assignee["name"]),
                        clean_date,
                        actor_role,
                        actor_name,
                        timestamp,
                        timestamp,
                    ),
                )
                assignment_id = int(assignment_cursor.lastrowid)
                conn.execute(
                    """
                    UPDATE pending_notice_items
                    SET status = 'assigned', current_assignment_id = ?, updated_at = ?
                    WHERE id = ?
                    """,
                    (assignment_id, timestamp, int(task["id"])),
                )

            allocation_details = {
                str(row["name"]): allocations[int(row["id"])] for row in ordered_users
            }
            self._log_event(
                conn,
                "pending_notice_auto_assigned",
                actor_role=actor_role,
                actor_name=actor_name,
                details=(
                    f"Batch #{batch_id}: {len(tasks)} item(s), {new_count} new, "
                    f"{carry_count} carried; allocations {json.dumps(allocation_details)}"
                ),
            )
        return {
            "batch_id": batch_id,
            "total": len(tasks),
            "new_pending": new_count,
            "carry_forward": carry_count,
            "allocations": allocation_details,
        }

    def list_pending_notice_assignments(
        self,
        assignee_user_id: int | None = None,
        status_filter: str | None = None,
        assignment_date: Any | None = None,
        current_only: bool = True,
        limit: int | None = None,
    ) -> pd.DataFrame:
        clauses: list[str] = []
        params: list[Any] = []
        if current_only:
            clauses.append("i.current_assignment_id = a.id")
        if assignee_user_id:
            clauses.append("a.assignee_user_id = ?")
            params.append(int(assignee_user_id))
        status = str(status_filter or "").strip().lower()
        if status == "open":
            clauses.append("a.status IN ('assigned', 'pending')")
        elif status in {"handled", "completed"}:
            clauses.append("a.status IN ('completed', 'closed')")
        elif status and status != "all":
            clauses.append("a.status = ?")
            params.append(status)
        if assignment_date is not None:
            clauses.append("a.assignment_date = ?")
            params.append(_clean_required_iso_date(assignment_date, "Assignment date"))
        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        limit_clause = ""
        if limit is not None:
            limit_clause = "LIMIT ?"
            params.append(max(int(limit), 0))
        with self._connect() as conn:
            df = pd.read_sql_query(
                f"""
                SELECT
                    a.id, a.batch_id, a.item_id,
                    a.assignee_user_id, a.assignee_name, a.assignment_date,
                    a.assigned_by_role, a.assigned_by, a.status, a.remarks,
                    a.status_updated_at, a.status_updated_by,
                    a.returned_to_queue_at, a.returned_to_queue_by,
                    a.action_status, a.action_at, a.action_by,
                    a.superseded_at, a.superseded_by,
                    a.created_at, a.updated_at,
                    s.id AS submission_id, s.submission_date, s.shift_code, s.shift_name,
                    s.created_at AS submission_created_at,
                    s.outsource_user_id AS submitted_by_user_id,
                    s.outsource_name AS submitted_by_name,
                    s.pc_name AS source_pc_name,
                    s.acknowledgement_number AS source_acknowledgement_number,
                    s.remarks AS source_remarks,
                    i.item_number
                FROM pending_notice_assignments a
                JOIN pending_notice_items i ON i.id = a.item_id
                JOIN pending_notice_submissions s ON s.id = i.submission_id
                {where}
                ORDER BY a.assignment_date DESC, a.id DESC
                {limit_clause}
                """,
                conn,
                params=params,
            )
        return df.reset_index(drop=True)

    def revert_all_assigned_pending_notice(
        self,
        actor_role: str,
        actor_name: str,
    ) -> dict[str, Any]:
        """Return every current assigned ACK to the ready queue and retain its history."""
        actor_role = str(actor_role or "").strip().lower()
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Only an observer or admin can return assigned ACKs to the queue.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        timestamp = _timestamp()
        queue_note = f"Returned to ready queue by {actor_name}."

        with self._connect() as conn:
            conn.execute("BEGIN IMMEDIATE")
            rows = conn.execute(
                """
                SELECT a.id, a.item_id, a.assignee_user_id, a.assignee_name
                FROM pending_notice_assignments a
                JOIN pending_notice_items i ON i.id = a.item_id
                WHERE i.current_assignment_id = a.id
                  AND i.status = 'assigned'
                  AND a.status = 'assigned'
                ORDER BY a.id
                """
            ).fetchall()
            if not rows:
                return {"reverted": 0, "assignment_ids": [], "reverted_at": timestamp}

            assignment_ids = [int(row["id"]) for row in rows]
            item_ids = [int(row["item_id"]) for row in rows]
            assignment_placeholders = ", ".join("?" for _ in assignment_ids)
            item_placeholders = ", ".join("?" for _ in item_ids)
            conn.execute(
                f"""
                UPDATE pending_notice_assignments
                SET status = 'pending',
                    remarks = CASE
                        WHEN TRIM(COALESCE(remarks, '')) = '' THEN ?
                        ELSE TRIM(remarks) || ' ' || ?
                    END,
                    status_updated_at = ?, status_updated_by = ?,
                    returned_to_queue_at = ?, returned_to_queue_by = ?,
                    action_status = 'returned_to_queue',
                    action_at = ?, action_by = ?,
                    updated_at = ?
                WHERE id IN ({assignment_placeholders})
                """,
                (
                    queue_note,
                    queue_note,
                    timestamp,
                    actor_name,
                    timestamp,
                    actor_name,
                    timestamp,
                    actor_name,
                    timestamp,
                    *assignment_ids,
                ),
            )
            conn.execute(
                f"""
                UPDATE pending_notice_items
                SET status = 'pending', updated_at = ?
                WHERE id IN ({item_placeholders})
                """,
                (timestamp, *item_ids),
            )
            assignee_counts: dict[str, int] = {}
            for row in rows:
                name = str(row["assignee_name"])
                assignee_counts[name] = assignee_counts.get(name, 0) + 1
            self._log_event(
                conn,
                "pending_notice_assignments_returned_to_queue",
                actor_role=actor_role,
                actor_name=actor_name,
                details=(
                    f"Returned {len(rows)} current assignment(s) to the ready queue; "
                    f"previous assignees {json.dumps(assignee_counts)}"
                ),
            )

        return {
            "reverted": len(rows),
            "assignment_ids": assignment_ids,
            "reverted_at": timestamp,
        }

    def list_pending_notice_items(
        self,
        status_filter: str | None = "outstanding",
        limit: int | None = None,
    ) -> pd.DataFrame:
        clauses: list[str] = []
        params: list[Any] = []
        status = str(status_filter or "").strip().lower()
        if status in {"outstanding", "open"}:
            clauses.append("i.status IN ('unassigned', 'assigned', 'pending')")
        elif status and status != "all":
            clauses.append("i.status = ?")
            params.append(status)
        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        limit_clause = ""
        if limit is not None:
            limit_clause = "LIMIT ?"
            params.append(max(int(limit), 0))
        with self._connect() as conn:
            df = pd.read_sql_query(
                f"""
                SELECT
                    i.id AS item_id, i.item_number, i.status, i.current_assignment_id,
                    s.id AS submission_id, s.submission_date, s.shift_code, s.shift_name,
                    s.outsource_user_id AS submitted_by_user_id,
                    s.outsource_name AS submitted_by_name,
                    s.pc_name AS source_pc_name,
                    s.acknowledgement_number AS source_acknowledgement_number,
                    s.remarks AS source_remarks,
                    a.assignee_user_id, a.assignee_name, a.assignment_date,
                    i.created_at, i.updated_at
                FROM pending_notice_items i
                JOIN pending_notice_submissions s ON s.id = i.submission_id
                LEFT JOIN pending_notice_assignments a ON a.id = i.current_assignment_id
                {where}
                ORDER BY s.submission_date, s.id, i.item_number, i.id
                {limit_clause}
                """,
                conn,
                params=params,
            )
        return df.reset_index(drop=True)

    def export_pending_notice_flow_workbook(
        self,
        date_from: Any,
        date_to: Any,
    ) -> bytes:
        """Export every selected ACK and its complete assignment journey."""
        clean_from = _clean_required_iso_date(date_from, "From date")
        clean_to = _clean_required_iso_date(date_to, "To date")
        if clean_from > clean_to:
            raise ValueError("From date cannot be after To date.")

        all_items = self.list_pending_notice_items(status_filter="all")
        all_assignments = self.list_pending_notice_assignments(
            status_filter="all",
            current_only=False,
        )
        selected_item_ids: set[int] = set()
        if not all_items.empty:
            source_dates = all_items["submission_date"].fillna("").astype(str)
            source_match = (source_dates >= clean_from) & (source_dates <= clean_to)
            selected_item_ids.update(
                all_items.loc[source_match, "item_id"].astype(int).tolist()
            )
        if not all_assignments.empty:
            assignment_dates = all_assignments["assignment_date"].fillna("").astype(str)
            assignment_match = (
                (assignment_dates >= clean_from) & (assignment_dates <= clean_to)
            )
            selected_item_ids.update(
                all_assignments.loc[assignment_match, "item_id"].astype(int).tolist()
            )

        items = (
            all_items[all_items["item_id"].astype(int).isin(selected_item_ids)].copy()
            if selected_item_ids and not all_items.empty
            else all_items.iloc[0:0].copy()
        )
        assignments = (
            all_assignments[
                all_assignments["item_id"].astype(int).isin(selected_item_ids)
            ].copy()
            if selected_item_ids and not all_assignments.empty
            else all_assignments.iloc[0:0].copy()
        )
        if not assignments.empty:
            assignments = assignments.sort_values(
                by=["item_id", "created_at", "id"],
                ascending=[True, True, True],
            )
            assignments["attempt_number"] = (
                assignments.groupby("item_id").cumcount() + 1
            )
        generated_at = now_ist()

        workbook = Workbook()
        workbook.calculation.calcMode = "auto"
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        overview = workbook.active
        overview.title = "Overview"
        register = workbook.create_sheet("ACK Register")
        flow = workbook.create_sheet("Assignment Flow")

        title_fill = PatternFill("solid", fgColor="202923")
        accent_fill = PatternFill("solid", fgColor="2F7D62")
        soft_fill = PatternFill("solid", fgColor="E9F2ED")
        header_fill = PatternFill("solid", fgColor="DCE7E0")
        amber_fill = PatternFill("solid", fgColor="FFF1CC")
        red_fill = PatternFill("solid", fgColor="F9DDDA")
        green_fill = PatternFill("solid", fgColor="DDF2E5")
        light_border = Border(bottom=Side(style="thin", color="D8DED9"))

        overview.merge_cells("A1:H1")
        overview["A1"] = "Notice ACK Audit Export"
        overview["A1"].fill = title_fill
        overview["A1"].font = Font(color="FFFFFF", bold=True, size=16)
        overview["A1"].alignment = Alignment(vertical="center")
        overview.row_dimensions[1].height = 30
        overview.merge_cells("A2:H2")
        overview["A2"] = (
            f"Selected dates: {clean_from} to {clean_to} | "
            f"Generated: {generated_at.strftime('%Y-%m-%d %H:%M IST')}"
        )
        overview["A2"].font = Font(color="526057", italic=True, size=10)
        overview["A2"].alignment = Alignment(vertical="center")

        register_headers = [
            "ACK Number", "Submission Date", "Submitted At", "Submitter", "Helpline", "Shift",
            "Source Remarks", "Current Status", "Latest Assignee",
            "Assignment Attempts", "First Assigned At", "Latest Event At",
            "Total Held Minutes", "Total Held Duration", "Complete Journey",
        ]
        register.append(register_headers)
        item_by_id = {
            int(row["item_id"]): row for row in items.to_dict("records")
        }
        assignment_groups = (
            {
                int(item_id): frame.to_dict("records")
                for item_id, frame in assignments.groupby("item_id", sort=False)
            }
            if not assignments.empty
            else {}
        )
        status_labels = {
            "unassigned": "Ready / Unassigned",
            "assigned": "Assigned",
            "pending": "Pending As Is",
            "completed": "Completed",
            "closed": "Closed",
        }

        def excel_datetime(value: Any) -> datetime | None:
            parsed = _optional_datetime(value)
            return parsed.replace(tzinfo=None) if parsed else None

        def excel_date(value: Any) -> date | None:
            text = _optional_text(value)
            try:
                return date.fromisoformat(text[:10]) if text else None
            except ValueError:
                return None

        for item_id, item in sorted(
            item_by_id.items(),
            key=lambda pair: (
                _optional_text(pair[1].get("submission_date")),
                _optional_text(pair[1].get("source_acknowledgement_number")),
            ),
        ):
            item_assignments = assignment_groups.get(item_id, [])
            journey_parts: list[str] = []
            total_minutes = 0
            latest_event: datetime | None = None
            for assignment in item_assignments:
                held_minutes = _pending_notice_held_minutes(assignment, generated_at)
                total_minutes += held_minutes
                outcome = _pending_notice_flow_outcome(assignment)
                journey_parts.append(
                    f"{_optional_text(assignment.get('assignee_name'))} "
                    f"[{_duration_text(held_minutes)}] {outcome}"
                )
                event_time = (
                    _pending_notice_assignment_end(assignment)
                    or _optional_datetime(assignment.get("created_at"))
                )
                if event_time is not None and (
                    latest_event is None or event_time > latest_event
                ):
                    latest_event = event_time
            first_assignment = item_assignments[0] if item_assignments else {}
            latest_assignment = item_assignments[-1] if item_assignments else {}
            current_status = _optional_text(item.get("status")).lower()
            current_status_label = status_labels.get(
                current_status,
                current_status.replace("_", " ").title() or "Unknown",
            )
            if (
                current_status == "pending"
                and _optional_text(latest_assignment.get("action_status"))
                == "returned_to_queue"
            ):
                current_status_label = "Returned to Queue"
            register.append(
                [
                    _optional_text(item.get("source_acknowledgement_number")),
                    excel_date(item.get("submission_date")),
                    excel_datetime(item.get("created_at")),
                    _optional_text(item.get("submitted_by_name")),
                    _optional_text(item.get("source_pc_name")),
                    " - ".join(
                        part for part in (
                            _optional_text(item.get("shift_code")),
                            _optional_text(item.get("shift_name")),
                        ) if part
                    ),
                    _optional_text(item.get("source_remarks")),
                    current_status_label,
                    _optional_text(latest_assignment.get("assignee_name")),
                    len(item_assignments),
                    excel_datetime(first_assignment.get("created_at")),
                    latest_event.replace(tzinfo=None) if latest_event else None,
                    total_minutes,
                    _duration_text(total_minutes),
                    " -> ".join(journey_parts) or "Not assigned yet",
                ]
            )

        flow_headers = [
            "ACK Number", "Attempt", "Assignment Date", "Assigned At", "Assigned To",
            "Assigned By Role", "Assigned By", "Outcome", "Employee / System Remarks",
            "Action At", "Action By", "Returned At", "Returned By", "Reassigned At",
            "Reassigned By", "Held Minutes", "Held Duration", "Current Assignment",
            "Source Submission Date", "Source Submitted At", "Submitter", "Helpline", "Shift",
            "Source Remarks",
            "Assignment Event In Selected Range",
        ]
        flow.append(flow_headers)
        for assignment in assignments.to_dict("records"):
            item = item_by_id.get(int(assignment["item_id"]), {})
            held_minutes = _pending_notice_held_minutes(assignment, generated_at)
            assignment_date = _optional_text(assignment.get("assignment_date"))
            flow.append(
                [
                    _optional_text(assignment.get("source_acknowledgement_number")),
                    int(assignment.get("attempt_number") or 0),
                    excel_date(assignment_date),
                    excel_datetime(assignment.get("created_at")),
                    _optional_text(assignment.get("assignee_name")),
                    _optional_text(assignment.get("assigned_by_role")).title(),
                    _optional_text(assignment.get("assigned_by")),
                    _pending_notice_flow_outcome(assignment),
                    _optional_text(assignment.get("remarks")),
                    excel_datetime(assignment.get("action_at")),
                    _optional_text(assignment.get("action_by")),
                    excel_datetime(assignment.get("returned_to_queue_at")),
                    _optional_text(assignment.get("returned_to_queue_by")),
                    excel_datetime(assignment.get("superseded_at")),
                    _optional_text(assignment.get("superseded_by")),
                    held_minutes,
                    _duration_text(held_minutes),
                    (
                        "Yes"
                        if int(item.get("current_assignment_id") or 0)
                        == int(assignment.get("id") or 0)
                        else "No"
                    ),
                    excel_date(assignment.get("submission_date")),
                    excel_datetime(assignment.get("submission_created_at")),
                    _optional_text(assignment.get("submitted_by_name")),
                    _optional_text(assignment.get("source_pc_name")),
                    " - ".join(
                        part for part in (
                            _optional_text(assignment.get("shift_code")),
                            _optional_text(assignment.get("shift_name")),
                        ) if part
                    ),
                    _optional_text(assignment.get("source_remarks")),
                    "Yes" if clean_from <= assignment_date <= clean_to else "No",
                ]
            )

        register_end = max(register.max_row, 2)
        flow_end = max(flow.max_row, 2)
        overview_values = [
            ("ACKs included", f"=COUNTA('ACK Register'!A2:A{register_end})"),
            ("Assignment events", f"=COUNTA('Assignment Flow'!A2:A{flow_end})"),
            ("Completed", f'=COUNTIF(\'ACK Register\'!H2:H{register_end},"Completed")'),
            ("Closed", f'=COUNTIF(\'ACK Register\'!H2:H{register_end},"Closed")'),
        ]
        for index, (label, formula) in enumerate(overview_values):
            label_column = 1 + index * 2
            overview.cell(row=4, column=label_column, value=label)
            overview.cell(row=5, column=label_column, value=formula)
            overview.cell(row=4, column=label_column).fill = soft_fill
            overview.cell(row=5, column=label_column).fill = soft_fill
            overview.cell(row=4, column=label_column).font = Font(
                color="526057", bold=True, size=9
            )
            overview.cell(row=5, column=label_column).font = Font(
                color="15221A", bold=True, size=16
            )
            overview.merge_cells(
                start_row=4,
                start_column=label_column,
                end_row=4,
                end_column=label_column + 1,
            )
            overview.merge_cells(
                start_row=5,
                start_column=label_column,
                end_row=5,
                end_column=label_column + 1,
            )
        overview.merge_cells("A8:H8")
        overview["A8"] = "How the date filter works"
        overview["A8"].fill = accent_fill
        overview["A8"].font = Font(color="FFFFFF", bold=True)
        overview.merge_cells("A9:H10")
        overview["A9"] = (
            "The export includes every ACK submitted or assigned during the selected dates. "
            "For each included ACK, the Assignment Flow sheet keeps its complete lifetime "
            "journey, including events outside the selected range, so no handoff is broken."
        )
        overview["A9"].alignment = Alignment(wrap_text=True, vertical="top")
        overview.merge_cells("A12:H12")
        overview["A12"] = "Workbook contents"
        overview["A12"].fill = header_fill
        overview["A12"].font = Font(bold=True, color="202923")
        overview["A13"] = "ACK Register"
        overview["B13"] = "One row per ACK with the current result and complete journey."
        overview["A14"] = "Assignment Flow"
        overview["B14"] = "One row per assignment attempt with every actor and timestamp."
        overview.merge_cells("B13:H13")
        overview.merge_cells("B14:H14")

        def style_data_sheet(
            worksheet: Any,
            widths: list[int],
            table_name: str,
        ) -> None:
            worksheet.sheet_view.showGridLines = False
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions
            for cell in worksheet[1]:
                cell.fill = title_fill
                cell.font = Font(color="FFFFFF", bold=True, size=9)
                cell.alignment = Alignment(wrap_text=True, vertical="center")
            worksheet.row_dimensions[1].height = 30
            for row in worksheet.iter_rows(min_row=2):
                for cell in row:
                    cell.border = light_border
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
            for column, width in enumerate(widths, start=1):
                worksheet.column_dimensions[get_column_letter(column)].width = width
            if worksheet.max_row > 1:
                table = Table(
                    displayName=table_name,
                    ref=f"A1:{get_column_letter(worksheet.max_column)}{worksheet.max_row}",
                )
                table.tableStyleInfo = TableStyleInfo(
                    name="TableStyleMedium4",
                    showFirstColumn=False,
                    showLastColumn=False,
                    showRowStripes=True,
                    showColumnStripes=False,
                )
                worksheet.add_table(table)

        style_data_sheet(
            register,
            [18, 14, 20, 24, 15, 16, 42, 20, 24, 12, 20, 20, 14, 18, 55],
            "NoticeAckRegister",
        )
        style_data_sheet(
            flow,
            [18, 9, 14, 20, 24, 16, 22, 30, 42, 20, 22, 20, 22, 20, 22,
             14, 16, 14, 18, 20, 24, 15, 16, 42, 16],
            "NoticeAssignmentFlow",
        )
        for worksheet in (register, flow):
            for column in range(1, worksheet.max_column + 1):
                header = worksheet.cell(row=1, column=column).value
                if header == "ACK Number":
                    for cell in worksheet.iter_cols(
                        min_col=column,
                        max_col=column,
                        min_row=2,
                        max_row=worksheet.max_row,
                    ):
                        for value_cell in cell:
                            value_cell.number_format = "@"
                if header in {
                    "Submission Date", "Assignment Date", "Source Submission Date"
                }:
                    for row_number in range(2, worksheet.max_row + 1):
                        worksheet.cell(row=row_number, column=column).number_format = "yyyy-mm-dd"
                if header in {
                    "Submitted At", "Source Submitted At", "First Assigned At",
                    "Latest Event At", "Assigned At", "Action At", "Returned At",
                    "Reassigned At",
                }:
                    for row_number in range(2, worksheet.max_row + 1):
                        worksheet.cell(row=row_number, column=column).number_format = (
                            "yyyy-mm-dd hh:mm"
                        )
        for row_number in range(2, register.max_row + 1):
            status_cell = register.cell(row=row_number, column=8)
            if status_cell.value == "Completed":
                status_cell.fill = green_fill
            elif status_cell.value == "Closed":
                status_cell.fill = red_fill
            elif status_cell.value in {
                "Pending As Is", "Returned to Queue", "Ready / Unassigned"
            }:
                status_cell.fill = amber_fill
        for row_number in range(2, flow.max_row + 1):
            outcome_cell = flow.cell(row=row_number, column=8)
            outcome = str(outcome_cell.value or "")
            if outcome == "Completed":
                outcome_cell.fill = green_fill
            elif outcome == "Closed":
                outcome_cell.fill = red_fill
            elif "Pending" in outcome or "Returned" in outcome:
                outcome_cell.fill = amber_fill

        overview.sheet_view.showGridLines = False
        overview.column_dimensions["A"].width = 21
        for column in "BCDEFGH":
            overview.column_dimensions[column].width = 15
        overview.row_dimensions[9].height = 32
        overview.freeze_panes = "A4"

        output = BytesIO()
        workbook.save(output)
        output.seek(0)
        return output.getvalue()

    def update_pending_notice_assignment(
        self,
        assignment_id: int,
        status: str,
        actor_role: str,
        actor_name: str,
        remarks: str = "",
        employee_user_id: int | None = None,
    ) -> None:
        clean_status = str(status or "").strip().lower()
        actor_role = str(actor_role or "").strip().lower()
        clean_remarks = str(remarks or "").strip()
        if clean_status not in PENDING_EMPLOYEE_STATUSES:
            raise ValueError("Status must be Completed, Pending As Is, or Closed.")
        if actor_role not in {"outsource", "observer", "admin"}:
            raise ValueError("Only the assigned employee, observer, or admin can update this item.")
        if clean_status in {"pending", "closed"} and not clean_remarks:
            raise ValueError("Remarks are required when an item remains pending or is closed.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        timestamp = _timestamp()

        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT a.id, a.item_id, a.assignee_user_id, a.assignee_name,
                       a.status, i.current_assignment_id
                FROM pending_notice_assignments a
                JOIN pending_notice_items i ON i.id = a.item_id
                WHERE a.id = ?
                """,
                (int(assignment_id),),
            ).fetchone()
            if row is None:
                raise ValueError("Assigned pending item not found.")
            if int(row["current_assignment_id"] or 0) != int(row["id"]):
                raise ValueError("This assignment is no longer current.")
            if actor_role == "outsource":
                if employee_user_id is None or int(row["assignee_user_id"]) != int(employee_user_id):
                    raise ValueError("You can update only pending items assigned to you.")
                if row["status"] != "assigned":
                    raise ValueError("This pending item has already been updated.")

            conn.execute(
                """
                UPDATE pending_notice_assignments
                SET status = ?, remarks = ?, status_updated_at = ?,
                    status_updated_by = ?, action_status = ?, action_at = ?,
                    action_by = ?, updated_at = ?
                WHERE id = ?
                """,
                (
                    clean_status, clean_remarks, timestamp, actor_name,
                    clean_status, timestamp, actor_name, timestamp, int(row["id"]),
                ),
            )
            conn.execute(
                "UPDATE pending_notice_items SET status = ?, updated_at = ? WHERE id = ?",
                (clean_status, timestamp, int(row["item_id"])),
            )
            self._log_event(
                conn,
                "pending_notice_status_updated",
                actor_role=actor_role,
                actor_name=actor_name,
                user_id=int(row["assignee_user_id"]),
                details=(
                    f"Assignment #{row['id']} for {row['assignee_name']} changed to "
                    f"{clean_status}. Remarks: {clean_remarks or 'None'}"
                ),
            )

    def resolve_submitted_pending_notice_item(
        self,
        item_id: int,
        status: str,
        actor_role: str,
        actor_name: str,
        remarks: str = "",
        employee_user_id: int | None = None,
    ) -> None:
        """Finalize an outstanding ACK by its original submitter or management."""
        clean_status = str(status or "").strip().lower()
        actor_role = str(actor_role or "").strip().lower()
        clean_remarks = str(remarks or "").strip()
        if clean_status not in {"completed", "closed"}:
            raise ValueError("Submitted ACKs can be resolved only as Completed or Closed.")
        if actor_role not in {"outsource", "observer", "admin"}:
            raise ValueError("Only the original submitter, observer, or admin can resolve this ACK.")
        if clean_status == "closed" and not clean_remarks:
            raise ValueError("Remarks are required when an ACK is closed.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        timestamp = _timestamp()

        with self._connect() as conn:
            conn.execute("BEGIN IMMEDIATE")
            item = conn.execute(
                """
                SELECT
                    i.id, i.status, i.current_assignment_id,
                    s.outsource_user_id AS submitted_by_user_id,
                    s.outsource_name AS submitted_by_name,
                    s.acknowledgement_number,
                    a.assignee_user_id, a.assignee_name
                FROM pending_notice_items i
                JOIN pending_notice_submissions s ON s.id = i.submission_id
                LEFT JOIN pending_notice_assignments a ON a.id = i.current_assignment_id
                WHERE i.id = ?
                """,
                (int(item_id),),
            ).fetchone()
            if item is None:
                raise ValueError("Pending ACK not found.")
            if item["status"] not in {"unassigned", "assigned", "pending"}:
                raise ValueError("This ACK has already been completed or closed.")
            if actor_role == "outsource" and (
                employee_user_id is None
                or int(item["submitted_by_user_id"]) != int(employee_user_id)
            ):
                raise ValueError("You can resolve only ACKs that you originally submitted.")

            current_assignment_id = int(item["current_assignment_id"] or 0)
            if current_assignment_id:
                conn.execute(
                    """
                    UPDATE pending_notice_assignments
                    SET status = ?, remarks = ?, status_updated_at = ?,
                        status_updated_by = ?, action_status = ?, action_at = ?,
                        action_by = ?, updated_at = ?
                    WHERE id = ?
                    """,
                    (
                        clean_status,
                        clean_remarks,
                        timestamp,
                        actor_name,
                        clean_status,
                        timestamp,
                        actor_name,
                        timestamp,
                        current_assignment_id,
                    ),
                )
            conn.execute(
                """
                UPDATE pending_notice_items
                SET status = ?, updated_at = ?
                WHERE id = ?
                """,
                (clean_status, timestamp, int(item["id"])),
            )
            previous_assignee = _optional_text(item["assignee_name"]) or "Unassigned"
            self._log_event(
                conn,
                "pending_notice_original_submission_resolved",
                actor_role=actor_role,
                actor_name=actor_name,
                user_id=int(item["submitted_by_user_id"]),
                details=(
                    f"ACK {item['acknowledgement_number']} resolved as {clean_status} by "
                    f"{actor_name}; original submitter {item['submitted_by_name']}; "
                    f"previous assignee {previous_assignee}. "
                    f"Remarks: {clean_remarks or 'None'}"
                ),
            )

    def admin_assign_pending_notice_item(
        self,
        item_id: int,
        assignee_user_id: int,
        actor_name: str = "Admin",
        assignment_date: Any | None = None,
        actor_role: str = "admin",
    ) -> int:
        """Observer/admin manual assignment or reassignment of one outstanding item."""
        actor_role = str(actor_role or "").strip().lower()
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Only an observer or admin can manually assign Notice ACKs.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        clean_date = _clean_required_iso_date(assignment_date or now_ist().date(), "Assignment date")
        timestamp = _timestamp()
        with self._connect() as conn:
            user = conn.execute(
                """
                SELECT id, name FROM users
                WHERE id = ? AND role = 'outsource' AND active = 1
                  AND UPPER(COALESCE(NULLIF(TRIM(department), ''), designation, '')) IN ('NOTICE', 'N')
                """,
                (int(assignee_user_id),),
            ).fetchone()
            if user is None:
                raise ValueError("Select an active Notice employee.")
            item = conn.execute(
                """
                SELECT i.id, i.status, i.current_assignment_id, s.submission_date
                FROM pending_notice_items i
                JOIN pending_notice_submissions s ON s.id = i.submission_id
                WHERE i.id = ?
                """,
                (int(item_id),),
            ).fetchone()
            if item is None:
                raise ValueError("Pending item not found.")
            if item["status"] not in {"unassigned", "assigned", "pending"}:
                raise ValueError("Only an outstanding item can be assigned or reassigned.")
            if item["submission_date"] > clean_date:
                raise ValueError("Assignment date cannot be earlier than the source submission date.")
            if item["current_assignment_id"]:
                conn.execute(
                    """
                    UPDATE pending_notice_assignments
                    SET status = 'superseded', status_updated_at = ?,
                        status_updated_by = ?, superseded_at = ?,
                        superseded_by = ?, updated_at = ?
                    WHERE id = ?
                    """,
                    (
                        timestamp, actor_name, timestamp, actor_name,
                        timestamp, int(item["current_assignment_id"]),
                    ),
                )
            cursor = conn.execute(
                """
                INSERT INTO pending_notice_assignments (
                    batch_id, item_id, assignee_user_id, assignee_name,
                    assignment_date, assigned_by_role, assigned_by,
                    status, created_at, updated_at
                )
                VALUES (NULL, ?, ?, ?, ?, ?, ?, 'assigned', ?, ?)
                """,
                (
                    int(item["id"]), int(user["id"]), user["name"], clean_date,
                    actor_role, actor_name, timestamp, timestamp,
                ),
            )
            assignment_id = int(cursor.lastrowid)
            conn.execute(
                """
                UPDATE pending_notice_items
                SET status = 'assigned', current_assignment_id = ?, updated_at = ?
                WHERE id = ?
                """,
                (assignment_id, timestamp, int(item["id"])),
            )
            self._log_event(
                conn,
                "pending_notice_manual_assignment",
                actor_role=actor_role,
                actor_name=actor_name,
                user_id=int(user["id"]),
                details=f"Item #{item['id']} manually assigned to {user['name']}",
            )
            return assignment_id

    def add_cl_entry(
        self,
        outsource_user_id: int,
        cl_date: Any,
        remarks: str = "",
        actor_name: str = "Admin",
    ) -> int:
        """Add a manually approved CL day for an outsource user."""
        clean_date = _clean_required_iso_date(cl_date, "CL date")
        actor_name = _clean_name(actor_name) or "Admin"
        clean_remarks = str(remarks or "").strip()
        timestamp = _timestamp()

        with self._connect() as conn:
            user = conn.execute(
                """
                SELECT id, name FROM users
                WHERE id = ? AND role = 'outsource' AND active = 1
                """,
                (outsource_user_id,),
            ).fetchone()
            if user is None:
                raise ValueError("Select an active outsource user.")

            try:
                cursor = conn.execute(
                    """
                    INSERT INTO cl_entries (
                        outsource_user_id, outsource_name, cl_date, remarks,
                        created_at, created_by, updated_at, updated_by
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        int(user["id"]),
                        user["name"],
                        clean_date,
                        clean_remarks,
                        timestamp,
                        actor_name,
                        timestamp,
                        actor_name,
                    ),
                )
            except sqlite3.IntegrityError as exc:
                raise ValueError("CL already exists for this user and date.") from exc

            cl_id = int(cursor.lastrowid)
            self._log_event(
                conn,
                "cl_created",
                actor_role="admin",
                actor_name=actor_name,
                user_id=int(user["id"]),
                details=f"CL added for {user['name']} on {clean_date}",
            )
            return cl_id

    def update_cl_entry(
        self,
        cl_id: int,
        outsource_user_id: int,
        cl_date: Any,
        remarks: str = "",
        actor_name: str = "Admin",
    ) -> None:
        """Update a manually approved CL day."""
        clean_date = _clean_required_iso_date(cl_date, "CL date")
        actor_name = _clean_name(actor_name) or "Admin"
        clean_remarks = str(remarks or "").strip()
        timestamp = _timestamp()

        with self._connect() as conn:
            existing = conn.execute(
                "SELECT id FROM cl_entries WHERE id = ?",
                (cl_id,),
            ).fetchone()
            if existing is None:
                raise ValueError("CL entry not found.")

            user = conn.execute(
                """
                SELECT id, name FROM users
                WHERE id = ? AND role = 'outsource' AND active = 1
                """,
                (outsource_user_id,),
            ).fetchone()
            if user is None:
                raise ValueError("Select an active outsource user.")

            try:
                conn.execute(
                    """
                    UPDATE cl_entries
                    SET outsource_user_id = ?,
                        outsource_name = ?,
                        cl_date = ?,
                        remarks = ?,
                        updated_at = ?,
                        updated_by = ?
                    WHERE id = ?
                    """,
                    (
                        int(user["id"]),
                        user["name"],
                        clean_date,
                        clean_remarks,
                        timestamp,
                        actor_name,
                        int(cl_id),
                    ),
                )
            except sqlite3.IntegrityError as exc:
                raise ValueError("CL already exists for this user and date.") from exc

            self._log_event(
                conn,
                "cl_updated",
                actor_role="admin",
                actor_name=actor_name,
                user_id=int(user["id"]),
                details=f"CL updated for {user['name']} on {clean_date}",
            )

    def delete_cl_entry(self, cl_id: int, actor_name: str = "Admin") -> None:
        """Delete a manually approved CL day."""
        actor_name = _clean_name(actor_name) or "Admin"
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT id, outsource_user_id, outsource_name, cl_date
                FROM cl_entries
                WHERE id = ?
                """,
                (cl_id,),
            ).fetchone()
            if row is None:
                raise ValueError("CL entry not found.")

            conn.execute("DELETE FROM cl_entries WHERE id = ?", (cl_id,))
            self._log_event(
                conn,
                "cl_deleted",
                actor_role="admin",
                actor_name=actor_name,
                user_id=int(row["outsource_user_id"]),
                details=f"CL deleted for {row['outsource_name']} on {row['cl_date']}",
            )

    def list_cl_entries(
        self,
        month: str | None = None,
        outsource_user_id: int | None = None,
    ) -> pd.DataFrame:
        clauses: list[str] = []
        params: list[Any] = []
        if month:
            start_date, end_date = _month_bounds(month)
            clauses.append("c.cl_date >= ? AND c.cl_date < ?")
            params.extend([start_date, end_date])
        if outsource_user_id:
            clauses.append("c.outsource_user_id = ?")
            params.append(outsource_user_id)

        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        query = f"""
            SELECT
                c.id,
                c.outsource_user_id,
                c.outsource_name,
                COALESCE(u.active, 0) AS outsource_active,
                c.cl_date,
                c.remarks,
                c.created_at,
                c.created_by,
                c.updated_at,
                c.updated_by
            FROM cl_entries c
            LEFT JOIN users u ON u.id = c.outsource_user_id
            {where}
            ORDER BY c.cl_date DESC, c.id DESC
        """
        with self._connect() as conn:
            df = pd.read_sql_query(query, conn, params=params)
        if not df.empty:
            df["outsource_active"] = df["outsource_active"].astype(bool)
        return df.reset_index(drop=True)

    def list_entries(
        self,
        month: str | None = None,
        status_filter: str | None = None,
        outsource_user_id: int | None = None,
        limit: int | None = None,
    ) -> pd.DataFrame:
        clauses: list[str] = []
        params: list[Any] = []
        if month:
            start_date, end_date = _month_bounds(month)
            clauses.append("e.login_date >= ? AND e.login_date < ?")
            params.extend([start_date, end_date])
        if outsource_user_id:
            clauses.append("e.outsource_user_id = ?")
            params.append(outsource_user_id)
        _append_sql_status_filter(clauses, params, status_filter)

        where = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        limit_clause = ""
        if limit is not None:
            limit_clause = "LIMIT ?"
            params.append(max(int(limit), 0))
        query = f"""
            SELECT
                e.id,
                e.outsource_user_id,
                e.outsource_name,
                COALESCE(u.active, 0) AS outsource_active,
                e.pc_name,
                e.ip_address,
                e.login_time_ist,
                e.login_date,
                e.shift_code,
                e.shift_name,
                e.created_at,
                e.observer_status,
                e.observer_by,
                e.observer_decided_at,
                e.observer_remarks,
                e.admin_status,
                e.admin_by,
                e.admin_decided_at,
                e.admin_remarks
            FROM login_entries e
            LEFT JOIN users u ON u.id = e.outsource_user_id
            {where}
            ORDER BY e.login_time_ist DESC, e.id DESC
            {limit_clause}
        """
        with self._connect() as conn:
            df = pd.read_sql_query(query, conn, params=params)

        df = self._with_status_columns(df)
        return df.reset_index(drop=True)

    def _with_status_columns(self, df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            for column in ["effective_status", "decision_source", "decided_by", "final_remarks"]:
                df[column] = []
            return df

        df = df.copy()
        df["effective_status"] = df["admin_status"].fillna(df["observer_status"]).fillna("pending")
        df["decision_source"] = "Pending"
        df.loc[df["observer_status"].notna(), "decision_source"] = "Observer"
        df.loc[df["admin_status"].notna(), "decision_source"] = "Admin Override"
        df["decided_by"] = df["admin_by"].fillna(df["observer_by"]).fillna("")
        df["final_remarks"] = df["admin_remarks"].fillna(df["observer_remarks"]).fillna("")
        return df

    def get_available_months(self) -> list[str]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT DISTINCT substr(login_date, 1, 7) AS month
                FROM login_entries
                UNION
                SELECT DISTINCT substr(cl_date, 1, 7) AS month
                FROM cl_entries
                ORDER BY month DESC
                """
            ).fetchall()
        return [row["month"] for row in rows if row["month"]]

    def get_summary_metrics(self) -> dict[str, int]:
        today = now_ist().date().isoformat()
        with self._connect() as conn:
            entry_counts = conn.execute(
                """
                SELECT
                    SUM(CASE
                        WHEN admin_status IS NULL AND observer_status IS NULL THEN 1
                        ELSE 0
                    END) AS pending,
                    SUM(CASE
                        WHEN admin_status = 'accepted'
                            OR (admin_status IS NULL AND observer_status = 'accepted') THEN 1
                        ELSE 0
                    END) AS accepted,
                    SUM(CASE
                        WHEN admin_status = 'rejected'
                            OR (admin_status IS NULL AND observer_status = 'rejected') THEN 1
                        ELSE 0
                    END) AS rejected,
                    SUM(CASE WHEN login_date = ? THEN 1 ELSE 0 END) AS today_logins
                FROM login_entries
                """,
                (today,),
            ).fetchone()
            user_counts = {
                row["role"]: int(row["count"])
                for row in conn.execute(
                    """
                    SELECT role, COUNT(*) AS count
                    FROM users
                    GROUP BY role
                    """
                ).fetchall()
            }

        return {
            "pending": int(entry_counts["pending"] or 0),
            "accepted": int(entry_counts["accepted"] or 0),
            "rejected": int(entry_counts["rejected"] or 0),
            "today_logins": int(entry_counts["today_logins"] or 0),
            "observer_users": user_counts.get("observer", 0),
            "outsource_users": user_counts.get("outsource", 0),
        }

    def build_raw_attendance_df(self, month: str | None = None) -> pd.DataFrame:
        entries = self.list_entries(month=month)
        if entries.empty:
            return pd.DataFrame(
                columns=[
                    "Entry ID",
                    "Outsource Name",
                    "PC Name",
                    "IP Address",
                    "Login Time (IST)",
                    "Login Date",
                    "Shift",
                    "Observer Status",
                    "Observer By",
                    "Observer Remarks",
                    "Admin Status",
                    "Admin By",
                    "Admin Remarks",
                    "Final Status",
                    "Decision Source",
                    "Final Remarks",
                ]
            )

        raw = entries.copy()
        if "ip_address" not in raw.columns:
            raw["ip_address"] = ""
        raw["ip_address"] = raw["ip_address"].map(_display_ip_address)
        raw["Shift"] = raw["shift_code"] + " - " + raw["shift_name"]
        raw = raw.rename(
            columns={
                "id": "Entry ID",
                "outsource_name": "Outsource Name",
                "pc_name": "PC Name",
                "ip_address": "IP Address",
                "login_time_ist": "Login Time (IST)",
                "login_date": "Login Date",
                "observer_status": "Observer Status",
                "observer_by": "Observer By",
                "observer_remarks": "Observer Remarks",
                "admin_status": "Admin Status",
                "admin_by": "Admin By",
                "admin_remarks": "Admin Remarks",
                "effective_status": "Final Status",
                "decision_source": "Decision Source",
                "final_remarks": "Final Remarks",
            }
        )
        return raw[
            [
                "Entry ID",
                "Outsource Name",
                "PC Name",
                "IP Address",
                "Login Time (IST)",
                "Login Date",
                "Shift",
                "Observer Status",
                "Observer By",
                "Observer Remarks",
                "Admin Status",
                "Admin By",
                "Admin Remarks",
                "Final Status",
                "Decision Source",
                "Final Remarks",
            ]
        ]

    def build_monthly_attendance_df(self, month: str) -> pd.DataFrame:
        parsed = datetime.strptime(month, "%Y-%m")
        days_in_month = calendar.monthrange(parsed.year, parsed.month)[1]
        day_columns = [
            f"{day:02d} {date(parsed.year, parsed.month, day).strftime('%a')}"
            for day in range(1, days_in_month + 1)
        ]

        entries = self.list_entries(month=month)
        cl_entries = self.list_cl_entries(month=month)
        users = self.list_users(role="outsource")
        names: list[str] = []
        if not users.empty:
            names.extend(users["name"].tolist())
        if not entries.empty:
            names.extend(entries["outsource_name"].dropna().tolist())
        if not cl_entries.empty:
            names.extend(cl_entries["outsource_name"].dropna().tolist())
        unique_names = sorted(dict.fromkeys(names), key=str.casefold)

        accepted_dates: set[tuple[str, str]] = set()
        pending_dates: set[tuple[str, str]] = set()
        cl_dates: set[tuple[str, str]] = set()
        accepted_shifts: dict[tuple[str, str], set[str]] = {}
        if not entries.empty:
            accepted_entries = entries[entries["effective_status"] == "accepted"]
            for row in accepted_entries.itertuples(index=False):
                name = str(getattr(row, "outsource_name") or "")
                login_date = str(getattr(row, "login_date") or "")
                if not name or not login_date:
                    continue
                key = (name, login_date)
                accepted_dates.add(key)
                shift_code = getattr(row, "shift_code", None)
                if pd.notna(shift_code) and str(shift_code):
                    accepted_shifts.setdefault(key, set()).add(str(shift_code))

            pending_entries = entries[entries["effective_status"] == "pending"]
            for row in pending_entries.itertuples(index=False):
                name = str(getattr(row, "outsource_name") or "")
                login_date = str(getattr(row, "login_date") or "")
                if name and login_date:
                    pending_dates.add((name, login_date))

        if not cl_entries.empty:
            for row in cl_entries.itertuples(index=False):
                name = str(getattr(row, "outsource_name") or "")
                cl_date = str(getattr(row, "cl_date") or "")
                if name and cl_date:
                    cl_dates.add((name, cl_date))

        rows: list[dict[str, Any]] = []
        for name in unique_names:
            row: dict[str, Any] = {"Name": name}
            present_days = 0
            cl_days = 0
            shift_counts = {code: 0 for code in SHIFT_TOTAL_COLUMNS}

            for day, column in enumerate(day_columns, start=1):
                current_date = date(parsed.year, parsed.month, day).isoformat()
                marker = ""
                key = (name, current_date)
                if key in accepted_dates:
                    shifts = sorted(
                        accepted_shifts.get(key, set()),
                        key=lambda code: SHIFT_ORDER.get(code, 99),
                    )
                    marker = "/".join(shifts)
                    present_days += 1
                    for shift_code in shifts:
                        if shift_code in shift_counts:
                            shift_counts[shift_code] += 1
                elif key in cl_dates:
                    marker = "CL"
                    cl_days += 1
                elif key in pending_dates:
                    marker = "P"
                row[column] = marker
            for shift_code, column_name in SHIFT_TOTAL_COLUMNS.items():
                row[column_name] = shift_counts[shift_code]
            row["Present Days"] = present_days
            row["CL"] = cl_days
            row["Total"] = present_days + cl_days
            row["Attendance %"] = round(
                min(row["Total"], ATTENDANCE_PERCENT_BASE_DAYS)
                / ATTENDANCE_PERCENT_BASE_DAYS
                * 100,
                2,
            )
            rows.append(row)

        total_columns = [
            *SHIFT_TOTAL_COLUMNS.values(),
            "Present Days",
            "CL",
            "Total",
            "Attendance %",
        ]
        return pd.DataFrame(rows, columns=["Name", *day_columns, *total_columns])

    def build_daily_summary_df(self, month: str) -> pd.DataFrame:
        parsed = datetime.strptime(month, "%Y-%m")
        days_in_month = calendar.monthrange(parsed.year, parsed.month)[1]
        entries = self.list_entries(month=month)
        cl_entries = self.list_cl_entries(month=month)
        rows: list[dict[str, Any]] = []
        total_by_date: dict[str, int] = {}
        status_by_date: dict[tuple[str, str], int] = {}
        shift_by_date: dict[tuple[str, str], int] = {}
        cl_by_date: dict[str, int] = {}

        if not entries.empty:
            total_by_date = entries.groupby("login_date").size().astype(int).to_dict()
            status_by_date = (
                entries.groupby(["login_date", "effective_status"])
                .size()
                .astype(int)
                .to_dict()
            )
            accepted_entries = entries[entries["effective_status"] == "accepted"]
            if not accepted_entries.empty:
                shift_by_date = (
                    accepted_entries.groupby(["login_date", "shift_code"])
                    .size()
                    .astype(int)
                    .to_dict()
                )
        if not cl_entries.empty:
            cl_by_date = cl_entries.groupby("cl_date").size().astype(int).to_dict()

        for day in range(1, days_in_month + 1):
            current = date(parsed.year, parsed.month, day)
            current_key = current.isoformat()
            rows.append(
                {
                    "Date": current_key,
                    "Day": current.strftime("%A"),
                    "Total Logins": total_by_date.get(current_key, 0),
                    "Accepted": status_by_date.get((current_key, "accepted"), 0),
                    "Rejected": status_by_date.get((current_key, "rejected"), 0),
                    "Pending": status_by_date.get((current_key, "pending"), 0),
                    "CL": cl_by_date.get(current_key, 0),
                    "Morning": shift_by_date.get((current_key, "M"), 0),
                    "General": shift_by_date.get((current_key, "G"), 0),
                    "Evening": shift_by_date.get((current_key, "E"), 0),
                    "Night": shift_by_date.get((current_key, "N"), 0),
                    "Other": shift_by_date.get((current_key, "O"), 0),
                }
            )

        return pd.DataFrame(rows)

    def build_yearly_summary_df(self, year: int | str) -> pd.DataFrame:
        rows: list[dict[str, Any]] = []
        summary_columns = [
            "Month",
            "Name",
            *SHIFT_TOTAL_COLUMNS.values(),
            "Present Days",
            "CL",
            "Total",
            "Attendance %",
        ]

        for month in _year_months(year):
            matrix = self.build_monthly_attendance_df(month)
            if matrix.empty:
                continue
            for _, row in matrix.iterrows():
                rows.append(
                    {
                        "Month": _month_label(month),
                        "Name": row.get("Name", ""),
                        **{
                            column: row.get(column, 0)
                            for column in [
                                *SHIFT_TOTAL_COLUMNS.values(),
                                "Present Days",
                                "CL",
                                "Total",
                                "Attendance %",
                            ]
                        },
                    }
                )

        return pd.DataFrame(rows, columns=summary_columns)

    def _build_yearly_monthly_source_df(self, year: int | str) -> pd.DataFrame:
        day_columns = [f"{day:02d}" for day in range(1, 32)]
        total_columns = [
            *SHIFT_TOTAL_COLUMNS.values(),
            "Present Days",
            "CL",
            "Total",
            "Attendance %",
        ]
        source_columns = ["Month", "Name", *day_columns, *total_columns]
        rows: list[dict[str, Any]] = []

        for month in _year_months(year):
            matrix = self.build_monthly_attendance_df(month)
            if matrix.empty:
                continue

            month_day_columns = {
                str(column)[:2]: str(column)
                for column in matrix.columns
                if len(str(column)) >= 2 and str(column)[:2].isdigit()
            }
            for _, row in matrix.iterrows():
                record: dict[str, Any] = {
                    "Month": month,
                    "Name": row.get("Name", ""),
                }
                for day in day_columns:
                    record[day] = row.get(month_day_columns.get(day, ""), "")
                for column in total_columns:
                    record[column] = row.get(column, 0)
                rows.append(record)

        return pd.DataFrame(rows, columns=source_columns)

    @staticmethod
    def _write_dataframe(
        worksheet: Any,
        dataframe: pd.DataFrame,
        start_row: int = 1,
        start_col: int = 1,
    ) -> None:
        for col_index, column_name in enumerate(dataframe.columns, start=start_col):
            worksheet.cell(start_row, col_index, column_name)

        for row_offset, (_, row) in enumerate(dataframe.iterrows(), start=1):
            for col_offset, column_name in enumerate(dataframe.columns):
                value = row.get(column_name, "")
                if pd.isna(value):
                    value = ""
                worksheet.cell(start_row + row_offset, start_col + col_offset, value)

    def export_yearly_attendance_workbook(self, year: int | str) -> bytes:
        clean_year = int(year)
        summary_df = self.build_yearly_summary_df(clean_year)
        source_df = self._build_yearly_monthly_source_df(clean_year)

        workbook = Workbook()
        summary_ws = workbook.active
        summary_ws.title = "Yearly Summary"
        monthly_ws = workbook.create_sheet("Monthly Attendance")
        source_ws = workbook.create_sheet("_Monthly Source")
        source_ws.sheet_state = "hidden"

        self._write_dataframe(summary_ws, summary_df, start_row=3)
        self._write_dataframe(source_ws, source_df, start_row=1)

        visible_columns = [column for column in source_df.columns if column != "Month"]
        monthly_ws["A1"] = "Monthly Attendance - Outsource Attendance"
        monthly_ws["A2"] = "Select Month"
        monthly_ws["B2"] = f"{clean_year}-01"
        month_values = ",".join(_year_months(clean_year))
        month_validation = DataValidation(
            type="list",
            formula1=f'"{month_values}"',
            allow_blank=False,
        )
        monthly_ws.add_data_validation(month_validation)
        month_validation.add(monthly_ws["B2"])

        monthly_ws["A3"] = "Name"
        for day in range(1, 32):
            cell = monthly_ws.cell(3, day + 1)
            cell.value = (
                f'=IF({day}<=DAY(EOMONTH(DATE(LEFT($B$2,4),RIGHT($B$2,2),1),0)),'
                f'TEXT(DATE(LEFT($B$2,4),RIGHT($B$2,2),{day}),"dd ddd"),"")'
            )
        for offset, column_name in enumerate(visible_columns[32:], start=33):
            monthly_ws.cell(3, offset, column_name)

        source_last_row = max(len(source_df) + 1, 2)
        source_last_col = get_column_letter(len(source_df.columns))
        monthly_ws["A4"] = (
            f"=FILTER('_Monthly Source'!$B$2:${source_last_col}${source_last_row},"
            f"'_Monthly Source'!$A$2:$A${source_last_row}=$B$2,"
            f'"No data")'
        )

        self._style_yearly_workbook(workbook, clean_year, len(visible_columns), len(source_df))

        try:
            workbook.calculation.fullCalcOnLoad = True
            workbook.calculation.forceFullCalc = True
        except AttributeError:
            pass

        output = BytesIO()
        workbook.save(output)
        output.seek(0)
        return output.getvalue()

    def get_audit_log(self, limit: int = 500) -> pd.DataFrame:
        with self._connect() as conn:
            return pd.read_sql_query(
                """
                SELECT
                    id AS "Audit ID",
                    event_type AS "Event",
                    actor_role AS "Actor Role",
                    actor_name AS "Actor Name",
                    entry_id AS "Entry ID",
                    user_id AS "User ID",
                    details AS "Details",
                    created_at AS "Created At"
                FROM audit_log
                ORDER BY created_at DESC, id DESC
                LIMIT ?
                """,
                conn,
                params=[limit],
            )

    def export_attendance_workbook(self, month: str) -> bytes:
        output = BytesIO()
        users = self.list_users()
        monthly = self.build_monthly_attendance_df(month)
        vraj_names = users.loc[(users["role"] == "outsource") & (users["agency"] == VRAJ_AGENCY), "name"]
        # Historical names without a current profile belong to the original agency.
        is_vraj = monthly["Name"].isin(vraj_names)
        sheets = {
            "Login Register": self.build_raw_attendance_df(month),
            DEFAULT_AGENCY: monthly.loc[~is_vraj],
            VRAJ_AGENCY: monthly.loc[is_vraj],
            "Daily Summary": self.build_daily_summary_df(month),
            "CL Register": self.list_cl_entries(month=month),
            "User Master": users,
            "Audit Log": self.get_audit_log(limit=5000),
        }

        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            for sheet_name, df in sheets.items():
                df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=2)
            self._style_workbook(writer.book, month)

        output.seek(0)
        return output.getvalue()

    def _style_workbook(self, workbook: Any, month: str) -> None:
        title_fill = PatternFill("solid", fgColor="111827")
        subtitle_fill = PatternFill("solid", fgColor="E8EEF7")
        header_fill = PatternFill("solid", fgColor="C9DAF8")
        border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1"),
        )
        status_fill = {
            "accepted": PatternFill("solid", fgColor="D9EAD3"),
            "rejected": PatternFill("solid", fgColor="F4CCCC"),
            "pending": PatternFill("solid", fgColor="FFF2CC"),
            "P": PatternFill("solid", fgColor="FFF2CC"),
            "R": PatternFill("solid", fgColor="F4CCCC"),
            "CL": PatternFill("solid", fgColor="D9EAD3"),
        }
        shift_fill = {
            "M": PatternFill("solid", fgColor="D9EAD3"),
            "G": PatternFill("solid", fgColor="D9EAF7"),
            "E": PatternFill("solid", fgColor="FCE5CD"),
            "N": PatternFill("solid", fgColor="D9D2E9"),
            "O": PatternFill("solid", fgColor="EADCF8"),
        }

        for worksheet in workbook.worksheets:
            max_column = max(worksheet.max_column, 1)
            worksheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_column)
            worksheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_column)
            worksheet["A1"] = f"{worksheet.title} - Outsource Attendance"
            subtitle = (
                f"Month: {_month_label(month)} | Generated: "
                f"{now_ist().strftime('%d-%m-%Y %H:%M IST')}"
            )
            if worksheet.title in AGENCIES:
                worksheet["A1"] = f"Monthly Attendance - {worksheet.title}"
                subtitle += " | M 07-08, G 09-12, E 13-16, N 19-21, O other, CL casual leave"
            worksheet["A2"] = subtitle
            worksheet["A1"].fill = title_fill
            worksheet["A1"].font = Font(color="FFFFFF", bold=True, size=15)
            worksheet["A1"].alignment = Alignment(horizontal="center")
            worksheet["A2"].fill = subtitle_fill
            worksheet["A2"].font = Font(color="334155", italic=True)
            worksheet["A2"].alignment = Alignment(horizontal="center")

            for cell in worksheet[3]:
                cell.fill = header_fill
                cell.font = Font(bold=True, color="111827")
                cell.border = border
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for row in worksheet.iter_rows(min_row=4):
                for cell in row:
                    cell.border = border
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
                    value = str(cell.value or "")
                    lower_value = value.lower()
                    if lower_value in status_fill:
                        cell.fill = status_fill[lower_value]
                    elif value in status_fill:
                        cell.fill = status_fill[value]
                    elif value in shift_fill:
                        cell.fill = shift_fill[value]
                    elif "/" in value and all(part in shift_fill for part in value.split("/")):
                        cell.fill = PatternFill("solid", fgColor="E2F0D9")

            for index, column_cells in enumerate(worksheet.columns, start=1):
                values = [str(cell.value or "") for cell in column_cells]
                width = min(max(max((len(value) for value in values), default=8) + 2, 10), 34)
                if worksheet.title in AGENCIES and index > 1:
                    header = str(column_cells[2].value or "") if len(column_cells) >= 3 else ""
                    width = (
                        16
                        if header
                        in {
                            *SHIFT_TOTAL_COLUMNS.values(),
                            "Present Days",
                            "Attendance %",
                        }
                        else 11
                    )
                worksheet.column_dimensions[get_column_letter(index)].width = width

            worksheet.freeze_panes = "A4"
            worksheet.sheet_view.showGridLines = False
            if worksheet.max_row >= 3:
                worksheet.auto_filter.ref = f"A3:{get_column_letter(max_column)}{worksheet.max_row}"

    def _style_yearly_workbook(
        self,
        workbook: Any,
        year: int,
        monthly_visible_columns: int,
        source_row_count: int,
    ) -> None:
        title_fill = PatternFill("solid", fgColor="111827")
        subtitle_fill = PatternFill("solid", fgColor="E8EEF7")
        header_fill = PatternFill("solid", fgColor="C9DAF8")
        selector_fill = PatternFill("solid", fgColor="FFF2CC")
        border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1"),
        )

        summary_ws = workbook["Yearly Summary"]
        summary_max_col = max(summary_ws.max_column, 1)
        summary_ws.merge_cells(
            start_row=1,
            start_column=1,
            end_row=1,
            end_column=summary_max_col,
        )
        summary_ws.merge_cells(
            start_row=2,
            start_column=1,
            end_row=2,
            end_column=summary_max_col,
        )
        summary_ws["A1"] = "Yearly Summary - Outsource Attendance"
        summary_ws["A2"] = (
            f"Year: {year} | Generated: {now_ist().strftime('%d-%m-%Y %H:%M IST')}"
        )
        summary_ws["A1"].fill = title_fill
        summary_ws["A1"].font = Font(color="FFFFFF", bold=True, size=15)
        summary_ws["A1"].alignment = Alignment(horizontal="center")
        summary_ws["A2"].fill = subtitle_fill
        summary_ws["A2"].font = Font(color="334155", italic=True)
        summary_ws["A2"].alignment = Alignment(horizontal="center")

        for worksheet in [summary_ws, workbook["Monthly Attendance"]]:
            max_column = max(worksheet.max_column, monthly_visible_columns)
            for cell in worksheet[3]:
                cell.fill = header_fill
                cell.font = Font(bold=True, color="111827")
                cell.border = border
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            if worksheet.title == "Yearly Summary":
                data_last_row = max(worksheet.max_row, 4)
                worksheet.freeze_panes = "A4"
                if worksheet.max_row >= 3 and worksheet.max_column >= 1:
                    worksheet.auto_filter.ref = (
                        f"A3:{get_column_letter(worksheet.max_column)}{worksheet.max_row}"
                    )
            else:
                data_last_row = max(4 + max(source_row_count // 12, 1), 4)
                worksheet.merge_cells(
                    start_row=1,
                    start_column=1,
                    end_row=1,
                    end_column=max_column,
                )
                worksheet["A1"].fill = title_fill
                worksheet["A1"].font = Font(color="FFFFFF", bold=True, size=15)
                worksheet["A1"].alignment = Alignment(horizontal="center")
                worksheet["A2"].fill = selector_fill
                worksheet["A2"].font = Font(bold=True, color="111827")
                worksheet["B2"].fill = selector_fill
                worksheet["B2"].font = Font(bold=True, color="111827")
                worksheet["B2"].alignment = Alignment(horizontal="center")
                worksheet.freeze_panes = "A4"

            for row in worksheet.iter_rows(min_row=4, max_row=data_last_row, max_col=max_column):
                for cell in row:
                    cell.border = border
                    cell.alignment = Alignment(vertical="top", wrap_text=True)

            for index in range(1, max_column + 1):
                header = str(worksheet.cell(3, index).value or "")
                if index == 1:
                    width = 34
                elif worksheet.title == "Monthly Attendance" and 2 <= index <= 32:
                    width = 11
                elif header in {
                    *SHIFT_TOTAL_COLUMNS.values(),
                    "Present Days",
                    "Attendance %",
                }:
                    width = 16
                else:
                    width = 12
                worksheet.column_dimensions[get_column_letter(index)].width = width

            worksheet.sheet_view.showGridLines = False

        source_ws = workbook["_Monthly Source"]
        source_ws.sheet_view.showGridLines = False


class MongoAttendanceService(AttendanceService):
    """MongoDB Atlas-backed attendance service with the SQLite service API."""

    def __init__(self, uri: str, database_name: str = DEFAULT_MONGODB_DATABASE) -> None:
        if MongoClient is None:
            raise RuntimeError("pymongo is required for MongoDB attendance storage.")
        self.uri = uri
        self.database_name = database_name or DEFAULT_MONGODB_DATABASE
        self.client = MongoClient(uri, serverSelectionTimeoutMS=8000)
        self.db = self.client[self.database_name]
        self.users = self.db["attendance_users"]
        self.entries = self.db["attendance_login_entries"]
        self.cl_entries = self.db["attendance_cl_entries"]
        self.pending_submissions = self.db["pending_notice_submissions"]
        self.pending_items = self.db["pending_notice_items"]
        self.pending_batches = self.db["pending_notice_batches"]
        self.pending_assignments = self.db["pending_notice_assignments"]
        self.audit = self.db["attendance_audit_log"]
        self.counters = self.db["attendance_counters"]
        self.settings = self.db["attendance_settings"]
        self.storage_label = f"MongoDB database: {self.database_name}"
        self.initialize()

    def initialize(self) -> None:
        self.client.admin.command("ping")
        self.users.create_index(
            [("role", ASCENDING), ("normalized_name", ASCENDING)],
            unique=True,
            name="idx_att_users_role_name",
        )
        self.users.create_index(
            [("role", ASCENDING), ("active", DESCENDING), ("name", ASCENDING)],
            name="idx_att_users_role_active_name",
        )
        self.users.create_index(
            [("role", ASCENDING), ("normalized_mobile", ASCENDING)],
            unique=True,
            sparse=True,
            name="idx_att_users_role_mobile",
        )
        self.entries.create_index([("login_date", ASCENDING)], name="idx_att_entries_login_date")
        self.entries.create_index(
            [("login_date", ASCENDING), ("login_time_ist", DESCENDING), ("id", DESCENDING)],
            name="idx_att_entries_date_time_id",
        )
        self.entries.create_index(
            [("outsource_user_id", ASCENDING), ("login_date", ASCENDING)],
            name="idx_att_entries_user_date",
        )
        self.entries.create_index(
            [
                ("outsource_user_id", ASCENDING),
                ("login_date", ASCENDING),
                ("login_time_ist", DESCENDING),
                ("id", DESCENDING),
            ],
            name="idx_att_entries_user_date_time_id",
        )
        self.entries.create_index(
            [("admin_status", ASCENDING), ("observer_status", ASCENDING), ("login_date", ASCENDING)],
            name="idx_att_entries_status_date",
        )
        self.cl_entries.create_index(
            [("outsource_user_id", ASCENDING), ("cl_date", ASCENDING)],
            unique=True,
            name="idx_att_cl_user_date",
        )
        self.cl_entries.create_index([("cl_date", ASCENDING)], name="idx_att_cl_date")
        if "idx_pending_notice_submission_once" in self.pending_submissions.index_information():
            self.pending_submissions.drop_index("idx_pending_notice_submission_once")
        self.pending_submissions.create_index(
            [("acknowledgement_number", ASCENDING)],
            unique=True,
            sparse=True,
            name="idx_pending_notice_acknowledgement_number",
        )
        self.pending_submissions.create_index(
            [("submission_date", ASCENDING), ("shift_code", ASCENDING), ("created_at", DESCENDING)],
            name="idx_pending_notice_submission_date_shift",
        )
        for legacy_notice in self.pending_submissions.find(
            {"shift_scheme": {"$ne": NOTICE_SHIFT_SCHEME}},
            {"_id": 1, "created_at": 1},
        ):
            submitted_time = _optional_datetime(legacy_notice.get("created_at"))
            shift_code, shift_name = classify_notice_shift(
                submitted_time or now_ist()
            )
            self.pending_submissions.update_one(
                {"_id": legacy_notice["_id"]},
                {
                    "$set": {
                        "shift_code": shift_code,
                        "shift_name": shift_name,
                        "shift_scheme": NOTICE_SHIFT_SCHEME,
                    }
                },
            )
        self.pending_items.create_index(
            [("submission_id", ASCENDING), ("item_number", ASCENDING)],
            unique=True,
            name="idx_pending_notice_item_number",
        )
        self.pending_items.create_index(
            [("status", ASCENDING), ("id", ASCENDING)],
            name="idx_pending_notice_item_status",
        )
        self.pending_batches.create_index(
            [("assignment_date", ASCENDING), ("id", DESCENDING)],
            name="idx_pending_notice_batch_date",
        )
        self.pending_assignments.create_index(
            [("assignee_user_id", ASCENDING), ("status", ASCENDING), ("assignment_date", ASCENDING)],
            name="idx_pending_notice_assignment_assignee_status",
        )
        self.pending_assignments.create_index(
            [("item_id", ASCENDING), ("id", DESCENDING)],
            name="idx_pending_notice_assignment_item",
        )
        self.audit.create_index([("created_at", DESCENDING)], name="idx_att_audit_created_at")

    def get_admin_password_hash(self) -> str:
        row = self.settings.find_one({"_id": ADMIN_SETTINGS_ID}, {"password_hash": 1})
        password_hash = row.get("password_hash") if row else None
        return str(password_hash) if password_hash else super().get_admin_password_hash()

    def reset_all_data(self) -> None:
        self.audit.delete_many({})
        self.pending_assignments.delete_many({})
        self.pending_batches.delete_many({})
        self.pending_items.delete_many({})
        self.pending_submissions.delete_many({})
        self.cl_entries.delete_many({})
        self.entries.delete_many({})
        self.users.delete_many({})
        self.counters.delete_many({})

    def _next_id(self, name: str) -> int:
        row = self.counters.find_one_and_update(
            {"_id": name},
            {"$inc": {"seq": 1}},
            upsert=True,
            return_document=ReturnDocument.AFTER,
        )
        return int(row["seq"])

    def _log_event(
        self,
        _conn: Any,
        event_type: str,
        actor_role: str | None = None,
        actor_name: str | None = None,
        entry_id: int | None = None,
        user_id: int | None = None,
        details: str | None = None,
    ) -> None:
        self.audit.insert_one(
            {
                "id": self._next_id("audit_log"),
                "event_type": event_type,
                "actor_role": actor_role,
                "actor_name": actor_name,
                "entry_id": entry_id,
                "user_id": user_id,
                "details": details,
                "created_at": _timestamp(),
            }
        )

    @staticmethod
    def _docs_to_df(docs: list[dict[str, Any]]) -> pd.DataFrame:
        df = pd.DataFrame(docs)
        if "_id" in df.columns:
            df = df.drop(columns=["_id"])
        return df

    def add_user(
        self,
        name: str,
        role: str,
        mobile: str,
        password: str = "",
        designation: str = "",
        joined_date: Any = "",
        details: str = "",
        gender: str = "",
        department: str = "",
        study: str = "",
        created_by: str = "Admin",
        agency: str = DEFAULT_AGENCY,
    ) -> int:
        role = str(role or "").strip().lower()
        clean_name = _clean_name(name)
        clean_mobile = _clean_mobile(mobile)
        if role not in VALID_USER_ROLES:
            raise ValueError("User role must be observer or outsource.")
        if not clean_name:
            raise ValueError("User name is required.")
        if not clean_mobile:
            raise ValueError("Mobile number is required.")

        timestamp = _timestamp()
        password_hash = hash_password(str(password or "").strip() or clean_mobile) if role == "observer" else None
        clean_department = _clean_department(department or designation)
        doc = {
            "id": self._next_id("users"),
            "name": clean_name,
            "normalized_name": _normalize_name(clean_name),
            "mobile": clean_mobile,
            "normalized_mobile": clean_mobile,
            "password_hash": password_hash,
            "role": role,
            "agency": _clean_agency(role, agency),
            "designation": _clean_text(designation) or clean_department,
            "gender": _clean_gender(gender),
            "department": clean_department,
            "joined_date": _clean_joined_date(joined_date),
            "study": _clean_text(study),
            "details": str(details or "").strip(),
            "active": True,
            "created_at": timestamp,
            "created_by": _clean_name(created_by) or "Admin",
            "updated_at": timestamp,
        }
        try:
            self.users.insert_one(doc)
        except DuplicateKeyError as exc:
            raise ValueError("Active user already exists with this name or mobile number.") from exc

        self._log_event(
            None,
            "user_created",
            actor_role="admin",
            actor_name=doc["created_by"],
            user_id=doc["id"],
            details=f"{role} user {clean_name} created with mobile {clean_mobile}",
        )
        return int(doc["id"])

    def update_user_profile(
        self,
        user_id: int,
        name: str,
        mobile: str,
        role: str,
        designation: str = "",
        joined_date: Any = "",
        details: str = "",
        gender: str = "",
        department: str = "",
        study: str = "",
        password: str = "",
        actor_name: str = "Admin",
        agency: str | None = None,
    ) -> None:
        role = str(role or "").strip().lower()
        clean_name = _clean_name(name)
        clean_mobile = _clean_mobile(mobile)
        if role not in VALID_USER_ROLES:
            raise ValueError("User role must be observer or outsource.")
        if not clean_name:
            raise ValueError("User name is required.")
        if not clean_mobile:
            raise ValueError("Mobile number is required.")

        clean_department = _clean_department(department or designation)
        update_doc: dict[str, Any] = {
            "name": clean_name,
            "normalized_name": _normalize_name(clean_name),
            "mobile": clean_mobile,
            "normalized_mobile": clean_mobile,
            "role": role,
            "designation": _clean_text(designation) or clean_department,
            "gender": _clean_gender(gender),
            "department": clean_department,
            "joined_date": _clean_joined_date(joined_date),
            "study": _clean_text(study),
            "details": str(details or "").strip(),
            "updated_at": _timestamp(),
        }
        if agency is not None or role == "observer":
            update_doc["agency"] = _clean_agency(role, agency or "")
        if role == "observer" and str(password or "").strip():
            update_doc["password_hash"] = hash_password(password)
        if role == "outsource":
            update_doc["password_hash"] = None

        try:
            result = self.users.update_one({"id": int(user_id)}, {"$set": update_doc})
        except DuplicateKeyError as exc:
            raise ValueError("Another user already has this name or mobile number.") from exc
        if result.matched_count == 0:
            raise ValueError("User not found.")

        self._log_event(
            None,
            "user_profile_updated",
            actor_role="admin",
            actor_name=_clean_name(actor_name) or "Admin",
            user_id=int(user_id),
            details=f"{role} user {clean_name} profile updated",
        )

    def set_user_active(self, user_id: int, active: bool, actor_name: str = "Admin") -> None:
        row = self.users.find_one({"id": int(user_id)})
        if row is None:
            raise ValueError("User not found.")
        self.users.update_one(
            {"id": int(user_id)},
            {"$set": {"active": bool(active), "updated_at": _timestamp()}},
        )
        self._log_event(
            None,
            "user_reactivated" if active else "user_deactivated",
            actor_role="admin",
            actor_name=_clean_name(actor_name) or "Admin",
            user_id=int(user_id),
            details=f"{row['role']} user {row['name']} {'activated' if active else 'deactivated'}",
        )

    def list_users(self, role: str | None = None, active: bool | None = None) -> pd.DataFrame:
        query: dict[str, Any] = {}
        if role:
            query["role"] = role
        if active is not None:
            query["active"] = bool(active)
        docs = list(self.users.find(query).sort([("role", ASCENDING), ("active", DESCENDING), ("name", ASCENDING)]))
        df = self._docs_to_df(docs)
        columns = [
            "id", "name", "mobile", "role", "agency", "designation", "gender", "department",
            "joined_date", "study", "details",
            "active", "has_password", "created_at", "created_by", "updated_at",
        ]
        if df.empty:
            return pd.DataFrame(columns=columns)
        df["active"] = df["active"].astype(bool)
        df["has_password"] = df.get("password_hash", pd.Series([None] * len(df))).fillna("").astype(bool)
        df["agency"] = df.get("agency", pd.Series(index=df.index, dtype=str)).fillna("")
        df.loc[(df["role"] == "outsource") & (df["agency"] == ""), "agency"] = DEFAULT_AGENCY
        return df.reindex(columns=columns)

    def authenticate_user(self, user_id: int, password: str, role: str) -> dict[str, Any] | None:
        row = self.users.find_one({"id": int(user_id), "role": role, "active": True})
        if row is None or not verify_password(password, row.get("password_hash")):
            return None
        self._log_event(
            None,
            "user_login",
            actor_role=role,
            actor_name=row["name"],
            user_id=int(row["id"]),
            details=f"{role} login successful",
        )
        return {
            "id": int(row["id"]),
            "name": row["name"],
            "mobile": row.get("mobile", ""),
            "role": row["role"],
            "designation": row.get("designation") or row.get("department", ""),
            "department": row.get("department") or row.get("designation", ""),
        }

    def authenticate_outsource_user(self, user_id: int, mobile: str) -> dict[str, Any] | None:
        row = self.users.find_one(
            {
                "id": int(user_id),
                "role": "outsource",
                "active": True,
                "normalized_mobile": _clean_mobile(mobile),
            }
        )
        if row is None:
            return None
        self._log_event(
            None,
            "user_login",
            actor_role="outsource",
            actor_name=row["name"],
            user_id=int(row["id"]),
            details="outsource mobile verification successful",
        )
        return {
            "id": int(row["id"]),
            "name": row["name"],
            "mobile": row.get("mobile", ""),
            "role": row["role"],
            "designation": row.get("designation") or row.get("department", ""),
            "department": row.get("department") or row.get("designation", ""),
        }

    def submit_login(
        self,
        outsource_user_id: int,
        pc_name: str,
        login_at: datetime | None = None,
        ip_address: str = "",
    ) -> int:
        clean_pc = _clean_pc_name(pc_name)
        if not clean_pc:
            raise ValueError("PC name is required.")
        user = self.users.find_one({"id": int(outsource_user_id), "role": "outsource", "active": True})
        if user is None:
            raise ValueError("Select an active outsource user.")

        login_time = _coerce_ist(login_at)
        existing = self.entries.find_one(
            {
                "outsource_user_id": int(user["id"]),
                "login_date": login_time.date().isoformat(),
            }
        )
        if existing is not None:
            raise ValueError(ALREADY_LOGGED_IN_TODAY_MESSAGE)

        shift_code, shift_name = classify_shift(login_time)
        entry_id = self._next_id("login_entries")
        clean_ip = _clean_ip_address(ip_address)
        self.entries.insert_one(
            {
                "id": entry_id,
                "outsource_user_id": int(user["id"]),
                "outsource_name": user["name"],
                "pc_name": clean_pc,
                "ip_address": clean_ip,
                "login_time_ist": login_time.isoformat(timespec="seconds"),
                "login_date": login_time.date().isoformat(),
                "shift_code": shift_code,
                "shift_name": shift_name,
                "created_at": _timestamp(),
                "observer_status": None,
                "observer_by": None,
                "observer_decided_at": None,
                "observer_remarks": None,
                "admin_status": None,
                "admin_by": None,
                "admin_decided_at": None,
                "admin_remarks": None,
            }
        )
        self._log_event(
            None,
            "login_submitted",
            actor_role="outsource",
            actor_name=user["name"],
            entry_id=entry_id,
            user_id=int(user["id"]),
            details=f"{user['name']} submitted login from {clean_pc} as {shift_code} IP {clean_ip or 'unknown'}",
        )
        return entry_id

    def add_manual_login(
        self,
        outsource_user_id: int,
        login_date: Any,
        shift_code: str = "G",
        remarks: str = "",
        actor_name: str = "Admin",
    ) -> int:
        clean_date = _clean_required_iso_date(login_date, "Login date")
        shift_code = str(shift_code or "").strip().upper()
        if shift_code not in SHIFT_LABELS:
            raise ValueError("Select a valid shift.")
        shift_name = SHIFT_LABELS[shift_code]
        actor_name = _clean_name(actor_name) or "Admin"
        clean_remarks = str(remarks or "").strip()
        login_time = datetime.combine(
            date.fromisoformat(clean_date),
            SHIFT_REPRESENTATIVE_TIME[shift_code],
            tzinfo=IST,
        )

        user = self.users.find_one(
            {"id": int(outsource_user_id), "role": "outsource", "active": True}
        )
        if user is None:
            raise ValueError("Select an active outsource user.")

        existing = self.entries.find_one(
            {"outsource_user_id": int(user["id"]), "login_date": clean_date}
        )
        if existing is not None:
            raise ValueError("An attendance entry already exists for this user on this date.")

        timestamp = _timestamp()
        entry_id = self._next_id("login_entries")
        self.entries.insert_one(
            {
                "id": entry_id,
                "outsource_user_id": int(user["id"]),
                "outsource_name": user["name"],
                "pc_name": "ADMIN ENTRY",
                "ip_address": "",
                "login_time_ist": login_time.isoformat(timespec="seconds"),
                "login_date": clean_date,
                "shift_code": shift_code,
                "shift_name": shift_name,
                "created_at": timestamp,
                "observer_status": None,
                "observer_by": None,
                "observer_decided_at": None,
                "observer_remarks": None,
                "admin_status": "accepted",
                "admin_by": actor_name,
                "admin_decided_at": timestamp,
                "admin_remarks": clean_remarks or "Added manually by admin.",
            }
        )
        self._log_event(
            None,
            "admin_manual_login",
            actor_role="admin",
            actor_name=actor_name,
            entry_id=entry_id,
            user_id=int(user["id"]),
            details=f"Attendance added for {user['name']} on {clean_date} as {shift_code}",
        )
        return entry_id

    def update_entry_shift(
        self,
        entry_id: int,
        shift_code: str,
        actor_name: str = "Admin",
    ) -> None:
        shift_code = str(shift_code or "").strip().upper()
        if shift_code not in SHIFT_LABELS:
            raise ValueError("Select a valid shift.")
        shift_name = SHIFT_LABELS[shift_code]
        actor_name = _clean_name(actor_name) or "Admin"

        row = self.entries.find_one({"id": int(entry_id)})
        if row is None:
            raise ValueError("Entry not found.")

        self.entries.update_one(
            {"id": int(entry_id)},
            {"$set": {"shift_code": shift_code, "shift_name": shift_name}},
        )
        self._log_event(
            None,
            "admin_shift_changed",
            actor_role="admin",
            actor_name=actor_name,
            entry_id=int(entry_id),
            user_id=int(row["outsource_user_id"]),
            details=(
                f"Shift for {row.get('outsource_name')} changed "
                f"from {row.get('shift_code')} to {shift_code}"
            ),
        )

    def decide_entry(
        self,
        entry_id: int,
        decision: str,
        actor_role: str,
        actor_name: str,
        remarks: str = "",
    ) -> None:
        decision = str(decision or "").strip().lower()
        actor_role = str(actor_role or "").strip().lower()
        actor_name = _clean_name(actor_name) or actor_role.title()
        remarks = str(remarks or "").strip()
        if decision not in VALID_DECISIONS:
            raise ValueError("Decision must be accepted or rejected.")
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Actor role must be observer or admin.")

        row = self.entries.find_one({"id": int(entry_id)})
        if row is None:
            raise ValueError("Entry not found.")
        if actor_role == "observer" and (row.get("observer_status") or row.get("admin_status")):
            raise ValueError("Observer can decide only pending entries.")

        timestamp = _timestamp()
        if actor_role == "admin":
            update_doc = {
                "admin_status": decision,
                "admin_by": actor_name,
                "admin_decided_at": timestamp,
                "admin_remarks": remarks,
            }
        else:
            update_doc = {
                "observer_status": decision,
                "observer_by": actor_name,
                "observer_decided_at": timestamp,
                "observer_remarks": remarks,
            }
        self.entries.update_one({"id": int(entry_id)}, {"$set": update_doc})
        self._log_event(
            None,
            f"{actor_role}_{decision}",
            actor_role=actor_role,
            actor_name=actor_name,
            entry_id=int(entry_id),
            details=remarks or None,
        )

    def submit_pending_notice(
        self,
        outsource_user_id: int,
        acknowledgement_number: str,
        remarks: str,
        pc_name: str,
        submitted_at: datetime | None = None,
    ) -> int:
        clean_acknowledgement_number = _clean_acknowledgement_number(acknowledgement_number)
        clean_remarks = str(remarks or "").strip()
        clean_pc = _clean_helpline(pc_name)
        if not clean_remarks:
            raise ValueError("Remarks are required for the pending acknowledgement.")
        user = self.users.find_one(
            {"id": int(outsource_user_id), "role": "outsource", "active": True}
        )
        if user is None or not _is_notice_department(
            user.get("department") or user.get("designation")
        ):
            raise ValueError("Pending acknowledgements are available only to active Notice employees.")

        submitted_time = _coerce_ist(submitted_at)
        shift_code, shift_name = classify_notice_shift(submitted_time)
        timestamp = _timestamp()
        submission_id = self._next_id("pending_notice_submissions")
        submission_doc = {
            "id": submission_id,
            "outsource_user_id": int(user["id"]),
            "outsource_name": user["name"],
            "pc_name": clean_pc,
            "submission_date": submitted_time.date().isoformat(),
            "shift_code": shift_code,
            "shift_name": shift_name,
            "shift_scheme": NOTICE_SHIFT_SCHEME,
            "acknowledgement_number": clean_acknowledgement_number,
            "pending_count": 1,
            "remarks": clean_remarks,
            "created_at": timestamp,
        }
        try:
            self.pending_submissions.insert_one(submission_doc)
        except DuplicateKeyError as exc:
            raise ValueError(
                "This 14-digit ACK number has already been submitted."
            ) from exc

        try:
            self.pending_items.insert_one(
                {
                    "id": self._next_id("pending_notice_items"),
                    "submission_id": submission_id,
                    "submission_date": submission_doc["submission_date"],
                    "item_number": 1,
                    "status": "unassigned",
                    "current_assignment_id": None,
                    "current_assignment_date": None,
                    "created_at": timestamp,
                    "updated_at": timestamp,
                }
            )
        except Exception:
            self.pending_items.delete_many({"submission_id": submission_id})
            self.pending_submissions.delete_one({"id": submission_id})
            raise

        self._log_event(
            None,
            "pending_notice_submitted",
            actor_role="outsource",
            actor_name=user["name"],
            user_id=int(user["id"]),
            details=(
                f"Pending ACK {clean_acknowledgement_number}, report #{submission_id}, "
                f"shift {shift_code}, {clean_pc}. Remarks: {clean_remarks}"
            ),
        )
        return submission_id

    def list_pending_notice_submissions(
        self,
        submission_date: Any | None = None,
        shift_code: str | None = None,
        outsource_user_id: int | None = None,
        limit: int | None = None,
    ) -> pd.DataFrame:
        query: dict[str, Any] = {}
        if submission_date is not None:
            query["submission_date"] = _clean_required_iso_date(submission_date, "Submission date")
        if shift_code:
            query["shift_code"] = str(shift_code).strip().upper()
        if outsource_user_id:
            query["outsource_user_id"] = int(outsource_user_id)
        cursor = self.pending_submissions.find(query).sort(
            [("submission_date", DESCENDING), ("created_at", DESCENDING), ("id", DESCENDING)]
        )
        if limit is not None:
            cursor = cursor.limit(max(int(limit), 0))
        df = self._docs_to_df(list(cursor))
        columns = [
            "id", "outsource_user_id", "outsource_name", "outsource_active",
            "pc_name", "submission_date", "shift_code", "shift_name",
            "acknowledgement_number", "pending_count", "remarks", "created_at",
        ]
        if df.empty:
            return pd.DataFrame(columns=columns)
        active_by_id = {
            int(row["id"]): bool(row.get("active"))
            for row in self.users.find(
                {"id": {"$in": [int(value) for value in df["outsource_user_id"].tolist()]}},
                {"_id": 0, "id": 1, "active": 1},
            )
        }
        df["outsource_active"] = [
            active_by_id.get(int(value), False) for value in df["outsource_user_id"]
        ]
        return df.reindex(columns=columns).reset_index(drop=True)

    def get_pending_notice_metrics(self, as_of_date: Any | None = None) -> dict[str, int]:
        clean_date = _clean_required_iso_date(as_of_date or now_ist().date(), "Dashboard date")
        reports = list(self.pending_submissions.find({"submission_date": clean_date}))
        items = list(self.pending_items.find({"submission_date": {"$lte": clean_date}}))
        new_pending = sum(
            1 for item in items
            if item.get("status") == "unassigned" and item.get("submission_date") == clean_date
        )
        carry_forward = sum(
            1 for item in items
            if (
                item.get("status") == "unassigned" and item.get("submission_date") < clean_date
            ) or (
                item.get("status") == "pending"
                and str(item.get("current_assignment_date") or "") <= clean_date
            ) or (
                item.get("status") == "assigned"
                and str(item.get("current_assignment_date") or "") < clean_date
            )
        )
        assigned_today = sum(
            1 for item in items
            if item.get("status") == "assigned"
            and item.get("current_assignment_date") == clean_date
        )
        return {
            "reports_today": len(reports),
            "reporters_today": len({int(row["outsource_user_id"]) for row in reports}),
            "submitted_today": sum(int(row.get("pending_count", 0)) for row in reports),
            "new_pending": new_pending,
            "carry_forward": carry_forward,
            "ready_to_assign": new_pending + carry_forward,
            "assigned_today": assigned_today,
            "completed": sum(1 for item in items if item.get("status") == "completed"),
            "closed": sum(1 for item in items if item.get("status") == "closed"),
            "outstanding": sum(
                1 for item in items
                if item.get("status") in {"unassigned", "assigned", "pending"}
            ),
        }

    def get_pending_employee_totals(self, active: bool | None = True) -> pd.DataFrame:
        user_query: dict[str, Any] = {"role": "outsource"}
        if active is not None:
            user_query["active"] = bool(active)
        users = [
            row for row in self.users.find(user_query)
            if _is_notice_department(row.get("department") or row.get("designation"))
        ]
        handled_counts: dict[int, dict[str, int]] = {}
        for row in self.pending_assignments.find(
            {"status": {"$in": ["assigned", "pending", "completed", "closed"]}}
        ):
            user_id = int(row["assignee_user_id"])
            counts = handled_counts.setdefault(
                user_id, {"completed_count": 0, "closed_count": 0, "open_count": 0}
            )
            status = row.get("status")
            if status == "completed":
                counts["completed_count"] += 1
            elif status == "closed":
                counts["closed_count"] += 1
            elif status in {"assigned", "pending"}:
                counts["open_count"] += 1
        docs = []
        for user in users:
            counts = handled_counts.get(
                int(user["id"]), {"completed_count": 0, "closed_count": 0, "open_count": 0}
            )
            docs.append(
                {
                    "outsource_user_id": int(user["id"]),
                    "outsource_name": user["name"],
                    "active": bool(user.get("active")),
                    **counts,
                    "handled_total": counts["completed_count"] + counts["closed_count"],
                }
            )
        columns = [
            "outsource_user_id", "outsource_name", "active", "completed_count",
            "closed_count", "handled_total", "open_count",
        ]
        return pd.DataFrame(docs, columns=columns).sort_values(
            by=["handled_total", "outsource_name"], ignore_index=True
        ) if docs else pd.DataFrame(columns=columns)

    def auto_assign_pending_notice(
        self,
        assignee_user_ids: list[int],
        actor_role: str,
        actor_name: str,
        assignment_date: Any | None = None,
    ) -> dict[str, Any]:
        actor_role = str(actor_role or "").strip().lower()
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Only an observer or admin can run automatic assignment.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        clean_date = _clean_required_iso_date(assignment_date or now_ist().date(), "Assignment date")
        selected_ids = list(dict.fromkeys(int(user_id) for user_id in assignee_user_ids))
        if not selected_ids:
            raise ValueError("Select at least one Notice employee for assignment.")
        users = list(
            self.users.find({"id": {"$in": selected_ids}, "role": "outsource", "active": True})
        )
        valid_users = [
            row for row in users
            if _is_notice_department(row.get("department") or row.get("designation"))
        ]
        if len(valid_users) != len(selected_ids):
            raise ValueError("Every selected assignee must be an active Notice employee.")

        tasks = list(
            self.pending_items.find(
                {
                    "submission_date": {"$lte": clean_date},
                    "$or": [
                        {"status": "unassigned"},
                        {
                            "status": "pending",
                            "current_assignment_date": {"$lte": clean_date},
                        },
                        {
                            "status": "assigned",
                            "current_assignment_date": {"$lt": clean_date},
                        },
                    ],
                }
            ).sort([("submission_date", ASCENDING), ("submission_id", ASCENDING), ("item_number", ASCENDING)])
        )
        if not tasks:
            raise ValueError("There are no new or carried-forward pending items to assign.")

        submission_ids = sorted({int(task["submission_id"]) for task in tasks})
        submissions_by_id = {
            int(row["id"]): row
            for row in self.pending_submissions.find(
                {"id": {"$in": submission_ids}},
                {
                    "_id": 0,
                    "id": 1,
                    "outsource_user_id": 1,
                    "outsource_name": 1,
                    "pc_name": 1,
                },
            )
        }
        for task in tasks:
            source = submissions_by_id.get(int(task["submission_id"]), {})
            task["submitted_by_user_id"] = source.get("outsource_user_id")
            task["submitted_by_name"] = source.get("outsource_name", "")
            task["source_pc_name"] = source.get("pc_name", "")

        totals = {user_id: 0 for user_id in selected_ids}
        for row in self.pending_assignments.find(
            {
                "assignee_user_id": {"$in": selected_ids},
                "status": {"$in": ["completed", "closed"]},
            },
            {"_id": 0, "assignee_user_id": 1},
        ):
            totals[int(row["assignee_user_id"])] += 1
        ordered_users = sorted(
            valid_users,
            key=lambda row: (
                totals.get(int(row["id"]), 0),
                str(row["name"]).casefold(),
                int(row["id"]),
            ),
        )
        base_count, remainder = divmod(len(tasks), len(ordered_users))
        allocations = {
            int(row["id"]): base_count + (1 if index < remainder else 0)
            for index, row in enumerate(ordered_users)
        }
        recipients = _grouped_pending_notice_recipients(
            tasks,
            ordered_users,
            allocations,
        )
        new_count = sum(
            1 for task in tasks
            if task.get("status") == "unassigned" and task.get("submission_date") == clean_date
        )
        carry_count = len(tasks) - new_count
        timestamp = _timestamp()
        batch_id = self._next_id("pending_notice_batches")
        self.pending_batches.insert_one(
            {
                "id": batch_id,
                "assignment_date": clean_date,
                "new_pending_count": new_count,
                "carry_forward_count": carry_count,
                "total_count": len(tasks),
                "selected_employee_ids": [int(row["id"]) for row in ordered_users],
                "selected_employee_names": [str(row["name"]) for row in ordered_users],
                "assigned_by_role": actor_role,
                "assigned_by": actor_name,
                "created_at": timestamp,
            }
        )
        for task, assignee in zip(tasks, recipients):
            current_assignment_id = task.get("current_assignment_id")
            if current_assignment_id:
                self.pending_assignments.update_one(
                    {"id": int(current_assignment_id)},
                    {
                        "$set": {
                            "status": "superseded",
                            "status_updated_at": timestamp,
                            "status_updated_by": actor_name,
                            "superseded_at": timestamp,
                            "superseded_by": actor_name,
                            "updated_at": timestamp,
                        }
                    },
                )
            assignment_id = self._next_id("pending_notice_assignments")
            self.pending_assignments.insert_one(
                {
                    "id": assignment_id,
                    "batch_id": batch_id,
                    "item_id": int(task["id"]),
                    "assignee_user_id": int(assignee["id"]),
                    "assignee_name": assignee["name"],
                    "assignment_date": clean_date,
                    "assigned_by_role": actor_role,
                    "assigned_by": actor_name,
                    "status": "assigned",
                    "remarks": "",
                    "status_updated_at": None,
                    "status_updated_by": None,
                    "returned_to_queue_at": None,
                    "returned_to_queue_by": None,
                    "action_status": None,
                    "action_at": None,
                    "action_by": None,
                    "superseded_at": None,
                    "superseded_by": None,
                    "created_at": timestamp,
                    "updated_at": timestamp,
                }
            )
            self.pending_items.update_one(
                {"id": int(task["id"])},
                {
                    "$set": {
                        "status": "assigned",
                        "current_assignment_id": assignment_id,
                        "current_assignment_date": clean_date,
                        "updated_at": timestamp,
                    }
                },
            )
        allocation_details = {
            str(row["name"]): allocations[int(row["id"])] for row in ordered_users
        }
        self._log_event(
            None,
            "pending_notice_auto_assigned",
            actor_role=actor_role,
            actor_name=actor_name,
            details=(
                f"Batch #{batch_id}: {len(tasks)} item(s), {new_count} new, "
                f"{carry_count} carried; allocations {json.dumps(allocation_details)}"
            ),
        )
        return {
            "batch_id": batch_id,
            "total": len(tasks),
            "new_pending": new_count,
            "carry_forward": carry_count,
            "allocations": allocation_details,
        }

    def list_pending_notice_assignments(
        self,
        assignee_user_id: int | None = None,
        status_filter: str | None = None,
        assignment_date: Any | None = None,
        current_only: bool = True,
        limit: int | None = None,
    ) -> pd.DataFrame:
        query: dict[str, Any] = {}
        if assignee_user_id:
            query["assignee_user_id"] = int(assignee_user_id)
        status = str(status_filter or "").strip().lower()
        if status == "open":
            query["status"] = {"$in": ["assigned", "pending"]}
        elif status in {"handled", "completed"}:
            query["status"] = {"$in": ["completed", "closed"]}
        elif status and status != "all":
            query["status"] = status
        if assignment_date is not None:
            query["assignment_date"] = _clean_required_iso_date(assignment_date, "Assignment date")
        cursor = self.pending_assignments.find(query).sort(
            [("assignment_date", DESCENDING), ("id", DESCENDING)]
        )
        if limit is not None:
            cursor = cursor.limit(max(int(limit), 0))
        assignments = list(cursor)
        legacy_assignment_by_id = {
            int(row["id"]): row
            for row in assignments
            if not row.get("action_status")
        }
        if legacy_assignment_by_id:
            for event in self.audit.find(
                {"event_type": "pending_notice_status_updated"},
                {"_id": 0, "actor_name": 1, "details": 1, "created_at": 1},
            ).sort("id", ASCENDING):
                match = re.search(
                    r"Assignment #(\d+).* changed to (pending|completed|closed)\.",
                    str(event.get("details") or ""),
                )
                if not match:
                    continue
                assignment = legacy_assignment_by_id.get(int(match.group(1)))
                if assignment is None or assignment.get("action_status"):
                    continue
                assignment["action_status"] = match.group(2)
                assignment["action_at"] = event.get("created_at")
                assignment["action_by"] = event.get("actor_name")
        for assignment in assignments:
            if (
                assignment.get("status") == "superseded"
                and not assignment.get("superseded_at")
            ):
                assignment["superseded_at"] = assignment.get("status_updated_at")
                assignment["superseded_by"] = assignment.get("status_updated_by")
            if (
                not assignment.get("action_status")
                and assignment.get("returned_to_queue_at")
            ):
                assignment["action_status"] = "returned_to_queue"
                assignment["action_at"] = assignment.get("returned_to_queue_at")
                assignment["action_by"] = assignment.get("returned_to_queue_by")
        if current_only and assignments:
            item_by_id = {
                int(row["id"]): row
                for row in self.pending_items.find(
                    {"id": {"$in": [int(value["item_id"]) for value in assignments]}}
                )
            }
            assignments = [
                row for row in assignments
                if int(item_by_id.get(int(row["item_id"]), {}).get("current_assignment_id") or 0)
                == int(row["id"])
            ]
        else:
            item_by_id = {
                int(row["id"]): row
                for row in self.pending_items.find(
                    {"id": {"$in": [int(value["item_id"]) for value in assignments]}}
                )
            } if assignments else {}
        submission_ids = {
            int(item["submission_id"]) for item in item_by_id.values() if item.get("submission_id")
        }
        submission_by_id = {
            int(row["id"]): row
            for row in self.pending_submissions.find({"id": {"$in": list(submission_ids)}})
        } if submission_ids else {}
        docs = []
        for row in assignments:
            item = item_by_id.get(int(row["item_id"]), {})
            source = submission_by_id.get(int(item.get("submission_id") or 0), {})
            docs.append(
                {
                    **{key: value for key, value in row.items() if key != "_id"},
                    "submission_id": source.get("id"),
                    "submission_date": source.get("submission_date", ""),
                    "submission_created_at": source.get("created_at"),
                    "shift_code": source.get("shift_code", ""),
                    "shift_name": source.get("shift_name", ""),
                    "submitted_by_user_id": source.get("outsource_user_id"),
                    "submitted_by_name": source.get("outsource_name", ""),
                    "source_pc_name": source.get("pc_name", ""),
                    "source_acknowledgement_number": source.get("acknowledgement_number", ""),
                    "source_remarks": source.get("remarks", ""),
                    "item_number": item.get("item_number"),
                }
            )
        columns = [
            "id", "batch_id", "item_id", "assignee_user_id", "assignee_name",
            "assignment_date", "assigned_by_role", "assigned_by", "status", "remarks",
            "status_updated_at", "status_updated_by",
            "returned_to_queue_at", "returned_to_queue_by",
            "action_status", "action_at", "action_by",
            "superseded_at", "superseded_by", "created_at", "updated_at",
            "submission_id", "submission_date", "submission_created_at",
            "shift_code", "shift_name",
            "submitted_by_user_id", "submitted_by_name", "source_pc_name",
            "source_acknowledgement_number", "source_remarks", "item_number",
        ]
        return pd.DataFrame(docs, columns=columns)

    def revert_all_assigned_pending_notice(
        self,
        actor_role: str,
        actor_name: str,
    ) -> dict[str, Any]:
        """Return every current assigned ACK to the ready queue and retain its history."""
        actor_role = str(actor_role or "").strip().lower()
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Only an observer or admin can return assigned ACKs to the queue.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        timestamp = _timestamp()
        queue_note = f"Returned to ready queue by {actor_name}."

        items = list(
            self.pending_items.find(
                {
                    "status": "assigned",
                    "current_assignment_id": {"$ne": None},
                },
                {"_id": 0, "id": 1, "current_assignment_id": 1},
            )
        )
        assignment_ids = [int(row["current_assignment_id"]) for row in items]
        assignments = list(
            self.pending_assignments.find(
                {"id": {"$in": assignment_ids}, "status": "assigned"},
                {"_id": 0, "id": 1, "item_id": 1, "assignee_name": 1},
            )
        ) if assignment_ids else []
        assignment_by_id = {int(row["id"]): row for row in assignments}
        valid_items = [
            row for row in items
            if int(row["current_assignment_id"]) in assignment_by_id
            and int(assignment_by_id[int(row["current_assignment_id"])]["item_id"])
            == int(row["id"])
        ]
        valid_assignment_ids = [int(row["current_assignment_id"]) for row in valid_items]
        if not valid_assignment_ids:
            return {"reverted": 0, "assignment_ids": [], "reverted_at": timestamp}

        for assignment_id in valid_assignment_ids:
            assignment = self.pending_assignments.find_one(
                {"id": assignment_id}, {"_id": 0, "remarks": 1}
            ) or {}
            existing_remarks = str(assignment.get("remarks") or "").strip()
            remarks = f"{existing_remarks} {queue_note}".strip()
            self.pending_assignments.update_one(
                {"id": assignment_id, "status": "assigned"},
                {
                    "$set": {
                        "status": "pending",
                        "remarks": remarks,
                        "status_updated_at": timestamp,
                        "status_updated_by": actor_name,
                        "returned_to_queue_at": timestamp,
                        "returned_to_queue_by": actor_name,
                        "action_status": "returned_to_queue",
                        "action_at": timestamp,
                        "action_by": actor_name,
                        "updated_at": timestamp,
                    }
                },
            )
        self.pending_items.update_many(
            {
                "id": {"$in": [int(row["id"]) for row in valid_items]},
                "status": "assigned",
                "current_assignment_id": {"$in": valid_assignment_ids},
            },
            {"$set": {"status": "pending", "updated_at": timestamp}},
        )
        assignee_counts: dict[str, int] = {}
        for assignment_id in valid_assignment_ids:
            name = str(assignment_by_id[assignment_id]["assignee_name"])
            assignee_counts[name] = assignee_counts.get(name, 0) + 1
        self._log_event(
            None,
            "pending_notice_assignments_returned_to_queue",
            actor_role=actor_role,
            actor_name=actor_name,
            details=(
                f"Returned {len(valid_assignment_ids)} current assignment(s) to the ready queue; "
                f"previous assignees {json.dumps(assignee_counts)}"
            ),
        )
        return {
            "reverted": len(valid_assignment_ids),
            "assignment_ids": valid_assignment_ids,
            "reverted_at": timestamp,
        }

    def list_pending_notice_items(
        self,
        status_filter: str | None = "outstanding",
        limit: int | None = None,
    ) -> pd.DataFrame:
        query: dict[str, Any] = {}
        status = str(status_filter or "").strip().lower()
        if status in {"outstanding", "open"}:
            query["status"] = {"$in": ["unassigned", "assigned", "pending"]}
        elif status and status != "all":
            query["status"] = status
        cursor = self.pending_items.find(query).sort(
            [("submission_date", ASCENDING), ("submission_id", ASCENDING), ("item_number", ASCENDING)]
        )
        if limit is not None:
            cursor = cursor.limit(max(int(limit), 0))
        items = list(cursor)
        submission_ids = {int(row["submission_id"]) for row in items}
        submission_by_id = {
            int(row["id"]): row
            for row in self.pending_submissions.find({"id": {"$in": list(submission_ids)}})
        } if submission_ids else {}
        assignment_ids = {
            int(row["current_assignment_id"])
            for row in items if row.get("current_assignment_id")
        }
        assignment_by_id = {
            int(row["id"]): row
            for row in self.pending_assignments.find({"id": {"$in": list(assignment_ids)}})
        } if assignment_ids else {}
        docs = []
        for item in items:
            source = submission_by_id.get(int(item["submission_id"]), {})
            assignment = assignment_by_id.get(int(item.get("current_assignment_id") or 0), {})
            docs.append(
                {
                    "item_id": int(item["id"]),
                    "item_number": item.get("item_number"),
                    "status": item.get("status"),
                    "current_assignment_id": item.get("current_assignment_id"),
                    "submission_id": source.get("id"),
                    "submission_date": source.get("submission_date", ""),
                    "shift_code": source.get("shift_code", ""),
                    "shift_name": source.get("shift_name", ""),
                    "submitted_by_user_id": source.get("outsource_user_id"),
                    "submitted_by_name": source.get("outsource_name", ""),
                    "source_pc_name": source.get("pc_name", ""),
                    "source_acknowledgement_number": source.get("acknowledgement_number", ""),
                    "source_remarks": source.get("remarks", ""),
                    "assignee_user_id": assignment.get("assignee_user_id"),
                    "assignee_name": assignment.get("assignee_name", ""),
                    "assignment_date": assignment.get("assignment_date", ""),
                    "created_at": item.get("created_at"),
                    "updated_at": item.get("updated_at"),
                }
            )
        columns = [
            "item_id", "item_number", "status", "current_assignment_id",
            "submission_id", "submission_date", "shift_code", "shift_name",
            "submitted_by_user_id", "submitted_by_name", "source_pc_name",
            "source_acknowledgement_number", "source_remarks",
            "assignee_user_id", "assignee_name", "assignment_date",
            "created_at", "updated_at",
        ]
        return pd.DataFrame(docs, columns=columns)

    def update_pending_notice_assignment(
        self,
        assignment_id: int,
        status: str,
        actor_role: str,
        actor_name: str,
        remarks: str = "",
        employee_user_id: int | None = None,
    ) -> None:
        clean_status = str(status or "").strip().lower()
        actor_role = str(actor_role or "").strip().lower()
        clean_remarks = str(remarks or "").strip()
        if clean_status not in PENDING_EMPLOYEE_STATUSES:
            raise ValueError("Status must be Completed, Pending As Is, or Closed.")
        if actor_role not in {"outsource", "observer", "admin"}:
            raise ValueError("Only the assigned employee, observer, or admin can update this item.")
        if clean_status in {"pending", "closed"} and not clean_remarks:
            raise ValueError("Remarks are required when an item remains pending or is closed.")
        row = self.pending_assignments.find_one({"id": int(assignment_id)})
        if row is None:
            raise ValueError("Assigned pending item not found.")
        item = self.pending_items.find_one({"id": int(row["item_id"])})
        if item is None or int(item.get("current_assignment_id") or 0) != int(row["id"]):
            raise ValueError("This assignment is no longer current.")
        if actor_role == "outsource":
            if employee_user_id is None or int(row["assignee_user_id"]) != int(employee_user_id):
                raise ValueError("You can update only pending items assigned to you.")
            if row.get("status") != "assigned":
                raise ValueError("This pending item has already been updated.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        timestamp = _timestamp()
        self.pending_assignments.update_one(
            {"id": int(row["id"])},
            {
                "$set": {
                    "status": clean_status,
                    "remarks": clean_remarks,
                    "status_updated_at": timestamp,
                    "status_updated_by": actor_name,
                    "action_status": clean_status,
                    "action_at": timestamp,
                    "action_by": actor_name,
                    "updated_at": timestamp,
                }
            },
        )
        self.pending_items.update_one(
            {"id": int(row["item_id"])},
            {"$set": {"status": clean_status, "updated_at": timestamp}},
        )
        self._log_event(
            None,
            "pending_notice_status_updated",
            actor_role=actor_role,
            actor_name=actor_name,
            user_id=int(row["assignee_user_id"]),
            details=(
                f"Assignment #{row['id']} for {row['assignee_name']} changed to "
                f"{clean_status}. Remarks: {clean_remarks or 'None'}"
            ),
        )

    def resolve_submitted_pending_notice_item(
        self,
        item_id: int,
        status: str,
        actor_role: str,
        actor_name: str,
        remarks: str = "",
        employee_user_id: int | None = None,
    ) -> None:
        clean_status = str(status or "").strip().lower()
        actor_role = str(actor_role or "").strip().lower()
        clean_remarks = str(remarks or "").strip()
        if clean_status not in {"completed", "closed"}:
            raise ValueError("Submitted ACKs can be resolved only as Completed or Closed.")
        if actor_role not in {"outsource", "observer", "admin"}:
            raise ValueError("Only the original submitter, observer, or admin can resolve this ACK.")
        if clean_status == "closed" and not clean_remarks:
            raise ValueError("Remarks are required when an ACK is closed.")

        item = self.pending_items.find_one({"id": int(item_id)})
        if item is None:
            raise ValueError("Pending ACK not found.")
        if item.get("status") not in {"unassigned", "assigned", "pending"}:
            raise ValueError("This ACK has already been completed or closed.")
        source = self.pending_submissions.find_one({"id": int(item["submission_id"])})
        if source is None:
            raise ValueError("Original pending submission not found.")
        if actor_role == "outsource" and (
            employee_user_id is None
            or int(source["outsource_user_id"]) != int(employee_user_id)
        ):
            raise ValueError("You can resolve only ACKs that you originally submitted.")

        actor_name = _clean_name(actor_name) or actor_role.title()
        timestamp = _timestamp()
        current_assignment_id = item.get("current_assignment_id")
        current_assignment = None
        if current_assignment_id:
            current_assignment = self.pending_assignments.find_one(
                {"id": int(current_assignment_id)}
            )
        update_result = self.pending_items.update_one(
            {
                "id": int(item["id"]),
                "status": {"$in": ["unassigned", "assigned", "pending"]},
            },
            {"$set": {"status": clean_status, "updated_at": timestamp}},
        )
        if not update_result.modified_count:
            raise ValueError("This ACK was updated by someone else. Refresh and try again.")
        if current_assignment_id:
            self.pending_assignments.update_one(
                {"id": int(current_assignment_id)},
                {
                    "$set": {
                        "status": clean_status,
                        "remarks": clean_remarks,
                        "status_updated_at": timestamp,
                        "status_updated_by": actor_name,
                        "action_status": clean_status,
                        "action_at": timestamp,
                        "action_by": actor_name,
                        "updated_at": timestamp,
                    }
                },
            )
        previous_assignee = _optional_text(
            (current_assignment or {}).get("assignee_name")
        ) or "Unassigned"
        self._log_event(
            None,
            "pending_notice_original_submission_resolved",
            actor_role=actor_role,
            actor_name=actor_name,
            user_id=int(source["outsource_user_id"]),
            details=(
                f"ACK {source.get('acknowledgement_number', '')} resolved as "
                f"{clean_status} by {actor_name}; original submitter "
                f"{source.get('outsource_name', '')}; previous assignee "
                f"{previous_assignee}. Remarks: {clean_remarks or 'None'}"
            ),
        )

    def admin_assign_pending_notice_item(
        self,
        item_id: int,
        assignee_user_id: int,
        actor_name: str = "Admin",
        assignment_date: Any | None = None,
        actor_role: str = "admin",
    ) -> int:
        actor_role = str(actor_role or "").strip().lower()
        if actor_role not in {"observer", "admin"}:
            raise ValueError("Only an observer or admin can manually assign Notice ACKs.")
        actor_name = _clean_name(actor_name) or actor_role.title()
        clean_date = _clean_required_iso_date(assignment_date or now_ist().date(), "Assignment date")
        user = self.users.find_one(
            {"id": int(assignee_user_id), "role": "outsource", "active": True}
        )
        if user is None or not _is_notice_department(
            user.get("department") or user.get("designation")
        ):
            raise ValueError("Select an active Notice employee.")
        item = self.pending_items.find_one({"id": int(item_id)})
        if item is None:
            raise ValueError("Pending item not found.")
        if item.get("status") not in {"unassigned", "assigned", "pending"}:
            raise ValueError("Only an outstanding item can be assigned or reassigned.")
        if str(item.get("submission_date") or "") > clean_date:
            raise ValueError("Assignment date cannot be earlier than the source submission date.")
        timestamp = _timestamp()
        current_assignment_id = item.get("current_assignment_id")
        if current_assignment_id:
            self.pending_assignments.update_one(
                {"id": int(current_assignment_id)},
                {
                    "$set": {
                        "status": "superseded",
                        "status_updated_at": timestamp,
                        "status_updated_by": actor_name,
                        "superseded_at": timestamp,
                        "superseded_by": actor_name,
                        "updated_at": timestamp,
                    }
                },
            )
        assignment_id = self._next_id("pending_notice_assignments")
        self.pending_assignments.insert_one(
            {
                "id": assignment_id,
                "batch_id": None,
                "item_id": int(item["id"]),
                "assignee_user_id": int(user["id"]),
                "assignee_name": user["name"],
                "assignment_date": clean_date,
                "assigned_by_role": actor_role,
                "assigned_by": actor_name,
                "status": "assigned",
                "remarks": "",
                "status_updated_at": None,
                "status_updated_by": None,
                "returned_to_queue_at": None,
                "returned_to_queue_by": None,
                "action_status": None,
                "action_at": None,
                "action_by": None,
                "superseded_at": None,
                "superseded_by": None,
                "created_at": timestamp,
                "updated_at": timestamp,
            }
        )
        self.pending_items.update_one(
            {"id": int(item["id"])},
            {
                "$set": {
                    "status": "assigned",
                    "current_assignment_id": assignment_id,
                    "current_assignment_date": clean_date,
                    "updated_at": timestamp,
                }
            },
        )
        self._log_event(
            None,
            "pending_notice_manual_assignment",
            actor_role=actor_role,
            actor_name=actor_name,
            user_id=int(user["id"]),
            details=f"Item #{item['id']} manually assigned to {user['name']}",
        )
        return assignment_id

    def add_cl_entry(
        self,
        outsource_user_id: int,
        cl_date: Any,
        remarks: str = "",
        actor_name: str = "Admin",
    ) -> int:
        clean_date = _clean_required_iso_date(cl_date, "CL date")
        actor_name = _clean_name(actor_name) or "Admin"
        clean_remarks = str(remarks or "").strip()
        user = self.users.find_one(
            {"id": int(outsource_user_id), "role": "outsource", "active": True}
        )
        if user is None:
            raise ValueError("Select an active outsource user.")

        timestamp = _timestamp()
        doc = {
            "id": self._next_id("cl_entries"),
            "outsource_user_id": int(user["id"]),
            "outsource_name": user["name"],
            "cl_date": clean_date,
            "remarks": clean_remarks,
            "created_at": timestamp,
            "created_by": actor_name,
            "updated_at": timestamp,
            "updated_by": actor_name,
        }
        try:
            self.cl_entries.insert_one(doc)
        except DuplicateKeyError as exc:
            raise ValueError("CL already exists for this user and date.") from exc

        self._log_event(
            None,
            "cl_created",
            actor_role="admin",
            actor_name=actor_name,
            user_id=int(user["id"]),
            details=f"CL added for {user['name']} on {clean_date}",
        )
        return int(doc["id"])

    def update_cl_entry(
        self,
        cl_id: int,
        outsource_user_id: int,
        cl_date: Any,
        remarks: str = "",
        actor_name: str = "Admin",
    ) -> None:
        clean_date = _clean_required_iso_date(cl_date, "CL date")
        actor_name = _clean_name(actor_name) or "Admin"
        clean_remarks = str(remarks or "").strip()
        if self.cl_entries.find_one({"id": int(cl_id)}) is None:
            raise ValueError("CL entry not found.")

        user = self.users.find_one(
            {"id": int(outsource_user_id), "role": "outsource", "active": True}
        )
        if user is None:
            raise ValueError("Select an active outsource user.")

        try:
            self.cl_entries.update_one(
                {"id": int(cl_id)},
                {
                    "$set": {
                        "outsource_user_id": int(user["id"]),
                        "outsource_name": user["name"],
                        "cl_date": clean_date,
                        "remarks": clean_remarks,
                        "updated_at": _timestamp(),
                        "updated_by": actor_name,
                    }
                },
            )
        except DuplicateKeyError as exc:
            raise ValueError("CL already exists for this user and date.") from exc

        self._log_event(
            None,
            "cl_updated",
            actor_role="admin",
            actor_name=actor_name,
            user_id=int(user["id"]),
            details=f"CL updated for {user['name']} on {clean_date}",
        )

    def delete_cl_entry(self, cl_id: int, actor_name: str = "Admin") -> None:
        actor_name = _clean_name(actor_name) or "Admin"
        row = self.cl_entries.find_one({"id": int(cl_id)})
        if row is None:
            raise ValueError("CL entry not found.")

        self.cl_entries.delete_one({"id": int(cl_id)})
        self._log_event(
            None,
            "cl_deleted",
            actor_role="admin",
            actor_name=actor_name,
            user_id=int(row["outsource_user_id"]),
            details=f"CL deleted for {row['outsource_name']} on {row['cl_date']}",
        )

    def list_cl_entries(
        self,
        month: str | None = None,
        outsource_user_id: int | None = None,
    ) -> pd.DataFrame:
        query: dict[str, Any] = {}
        if month:
            start_date, end_date = _month_bounds(month)
            query["cl_date"] = {"$gte": start_date, "$lt": end_date}
        if outsource_user_id:
            query["outsource_user_id"] = int(outsource_user_id)

        docs = list(self.cl_entries.find(query).sort([("cl_date", DESCENDING), ("id", DESCENDING)]))
        df = self._docs_to_df(docs)
        columns = [
            "id",
            "outsource_user_id",
            "outsource_name",
            "outsource_active",
            "cl_date",
            "remarks",
            "created_at",
            "created_by",
            "updated_at",
            "updated_by",
        ]
        if df.empty:
            return pd.DataFrame(columns=columns)

        active_by_id = {
            int(row["id"]): bool(row.get("active"))
            for row in self.users.find(
                {"id": {"$in": [int(value) for value in df["outsource_user_id"].tolist()]}},
                {"_id": 0, "id": 1, "active": 1},
            )
        }
        df["outsource_active"] = [
            active_by_id.get(int(value), False) for value in df["outsource_user_id"]
        ]
        return df.reindex(columns=columns).reset_index(drop=True)

    def list_entries(
        self,
        month: str | None = None,
        status_filter: str | None = None,
        outsource_user_id: int | None = None,
        limit: int | None = None,
    ) -> pd.DataFrame:
        query: dict[str, Any] = {}
        if month:
            start_date, end_date = _month_bounds(month)
            query["login_date"] = {"$gte": start_date, "$lt": end_date}
        if outsource_user_id:
            query["outsource_user_id"] = int(outsource_user_id)
        query.update(_mongo_status_filter(status_filter))
        cursor = self.entries.find(query).sort([("login_time_ist", DESCENDING), ("id", DESCENDING)])
        if limit is not None:
            cursor = cursor.limit(max(int(limit), 0))
        docs = list(cursor)
        df = self._docs_to_df(docs)
        df = self._with_status_columns(df)
        return df.reset_index(drop=True)

    def get_summary_metrics(self) -> dict[str, int]:
        today = now_ist().date().isoformat()
        entry_counts = list(
            self.entries.aggregate(
                [
                    {
                        "$project": {
                            "login_date": 1,
                            "effective_status": {
                                "$ifNull": [
                                    "$admin_status",
                                    {"$ifNull": ["$observer_status", "pending"]},
                                ]
                            },
                        }
                    },
                    {
                        "$group": {
                            "_id": None,
                            "pending": {
                                "$sum": {
                                    "$cond": [{"$eq": ["$effective_status", "pending"]}, 1, 0]
                                }
                            },
                            "accepted": {
                                "$sum": {
                                    "$cond": [{"$eq": ["$effective_status", "accepted"]}, 1, 0]
                                }
                            },
                            "rejected": {
                                "$sum": {
                                    "$cond": [{"$eq": ["$effective_status", "rejected"]}, 1, 0]
                                }
                            },
                            "today_logins": {
                                "$sum": {"$cond": [{"$eq": ["$login_date", today]}, 1, 0]}
                            },
                        }
                    },
                ]
            )
        )
        user_counts = {
            row["_id"]: int(row["count"])
            for row in self.users.aggregate(
                [{"$group": {"_id": "$role", "count": {"$sum": 1}}}]
            )
        }
        counts = entry_counts[0] if entry_counts else {}
        return {
            "pending": int(counts.get("pending", 0)),
            "accepted": int(counts.get("accepted", 0)),
            "rejected": int(counts.get("rejected", 0)),
            "today_logins": int(counts.get("today_logins", 0)),
            "observer_users": user_counts.get("observer", 0),
            "outsource_users": user_counts.get("outsource", 0),
        }

    def get_available_months(self) -> list[str]:
        dates = [value for value in self.entries.distinct("login_date") if value]
        dates.extend(value for value in self.cl_entries.distinct("cl_date") if value)
        return sorted({str(value)[:7] for value in dates}, reverse=True)

    def get_audit_log(self, limit: int = 500) -> pd.DataFrame:
        docs = list(self.audit.find({}).sort([("created_at", DESCENDING), ("id", DESCENDING)]).limit(limit))
        df = self._docs_to_df(docs)
        if df.empty:
            return pd.DataFrame(
                columns=["Audit ID", "Event", "Actor Role", "Actor Name", "Entry ID", "User ID", "Details", "Created At"]
            )
        return df.rename(
            columns={
                "id": "Audit ID",
                "event_type": "Event",
                "actor_role": "Actor Role",
                "actor_name": "Actor Name",
                "entry_id": "Entry ID",
                "user_id": "User ID",
                "details": "Details",
                "created_at": "Created At",
            }
        ).reindex(
            columns=["Audit ID", "Event", "Actor Role", "Actor Name", "Entry ID", "User ID", "Details", "Created At"]
        )


@st.cache_resource(show_spinner=False)
def get_attendance_service() -> AttendanceService:
    """Return MongoDB storage when configured, otherwise local SQLite when allowed."""
    mongodb_uri = _get_config_value(MONGODB_URI_ENV_VAR)
    if mongodb_uri:
        database_name = _get_config_value(MONGODB_DATABASE_ENV_VAR, DEFAULT_MONGODB_DATABASE)
        try:
            return MongoAttendanceService(mongodb_uri, database_name)
        except PyMongoError as exc:
            st.error("MongoDB Atlas connection failed.")
            st.warning(
                "Open MongoDB Atlas > Network Access and add 0.0.0.0/0, "
                "then wait a minute and reboot the Streamlit app."
            )
            st.caption(
                "Also confirm Streamlit Secrets has MONGODB_URI with the real password, "
                "not <db_password>."
            )
            st.code(
                'MONGODB_URI = "mongodb+srv://helplinecyber618_db_user:YOUR_PASSWORD@'
                'cluster0.drj3x4z.mongodb.net/?appName=Cluster0"\n'
                'MONGODB_DATABASE = "attendance_db"\n'
                'DATALENS_ATTENDANCE_ADMIN_PASSWORD = "admin123"',
                language="toml",
            )
            st.caption(f"Technical detail: {exc.__class__.__name__}")
            st.stop()

    if is_mongodb_required():
        st.error("MongoDB Atlas is required for this app.")
        st.warning(
            "MONGODB_URI is not configured on this PC, so attendance data was not saved to SQLite."
        )
        st.caption("Set these values in PowerShell, close PowerShell, then reopen the EXE.")
        st.code(
            '[Environment]::SetEnvironmentVariable("MONGODB_URI", '
            '"mongodb+srv://USER:PASSWORD@CLUSTER.mongodb.net/?appName=Cluster0", "User")\n'
            '[Environment]::SetEnvironmentVariable("MONGODB_DATABASE", "attendance_db", "User")\n'
            '[Environment]::SetEnvironmentVariable("DATALENS_ATTENDANCE_ADMIN_PASSWORD", '
            '"YOUR_ADMIN_PASSWORD", "User")',
            language="powershell",
        )
        st.stop()

    return AttendanceService()


def _month_options(service: AttendanceService) -> list[str]:
    current = now_ist().strftime("%Y-%m")
    months = service.get_available_months()
    if current not in months:
        months.insert(0, current)
    return months


def _year_options(service: AttendanceService) -> list[str]:
    current = str(now_ist().year)
    years = sorted(
        {str(month)[:4] for month in service.get_available_months() if str(month)[:4].isdigit()},
        reverse=True,
    )
    if current not in years:
        years.insert(0, current)
    return years


def _status_title(value: Any) -> str:
    if pd.isna(value) or value in ("", None):
        return ""
    return str(value).replace("_", " ").title()


def _display_ip_address(value: Any) -> str:
    clean_ip = _clean_ip_address(value)
    return clean_ip if clean_ip else "Not captured"


def _date_input_default(value: Any) -> date:
    clean_date = _clean_joined_date(value)
    if clean_date:
        try:
            return datetime.strptime(clean_date, "%Y-%m-%d").date()
        except ValueError:
            pass
    return now_ist().date()


def _display_entries(df: pd.DataFrame, include_ip: bool = False) -> pd.DataFrame:
    if df.empty:
        return _empty_entries_display(include_ip=include_ip)

    display = df.copy()
    if "ip_address" not in display.columns:
        display["ip_address"] = ""
    display["Shift"] = display["shift_code"] + " - " + display["shift_name"]
    display = display.rename(
        columns={
            "id": "Entry ID",
            "outsource_name": "Outsource Name",
            "pc_name": "PC Name",
            "ip_address": "IP Address",
            "login_time_ist": "Login Time (IST)",
            "login_date": "Login Date",
            "observer_status": "Observer Status",
            "observer_by": "Observer By",
            "observer_remarks": "Observer Remarks",
            "admin_status": "Admin Override",
            "admin_by": "Admin By",
            "admin_remarks": "Admin Remarks",
            "effective_status": "Final Status",
            "decision_source": "Decision Source",
            "final_remarks": "Final Remarks",
        }
    )
    columns = [
        "Entry ID",
        "Outsource Name",
        "PC Name",
    ]
    if include_ip:
        columns.append("IP Address")
    columns.extend([
        "Login Time (IST)",
        "Login Date",
        "Shift",
        "Final Status",
        "Decision Source",
        "Observer Status",
        "Observer By",
        "Observer Remarks",
        "Admin Override",
        "Admin By",
        "Admin Remarks",
        "Final Remarks",
    ])
    for column in ["Observer Status", "Admin Override", "Final Status", "Decision Source"]:
        display[column] = display[column].map(_status_title)
    display["Admin Override"] = display["Admin Override"].replace("", "No override")
    if include_ip:
        display["IP Address"] = display["IP Address"].map(_display_ip_address)
    return display[columns].fillna("")


def _empty_entries_display(include_ip: bool = False) -> pd.DataFrame:
    columns = [
            "Entry ID",
            "Outsource Name",
            "PC Name",
        ]
    if include_ip:
        columns.append("IP Address")
    columns.extend([
            "Login Time (IST)",
            "Login Date",
            "Shift",
            "Final Status",
            "Decision Source",
            "Observer Status",
            "Observer By",
            "Observer Remarks",
            "Admin Override",
            "Admin By",
            "Admin Remarks",
            "Final Remarks",
    ])
    return pd.DataFrame(columns=columns)


def _entry_options(df: pd.DataFrame, include_ip: bool = False) -> dict[str, int]:
    options: dict[str, int] = {}
    for _, row in df.iterrows():
        ip_part = ""
        if include_ip:
            ip_part = f" | IP {_display_ip_address(row.get('ip_address', ''))}"
        label = (
            f"#{row['id']} | {row['outsource_name']} | {row['pc_name']} | "
            f"{row['login_time_ist']}{ip_part} | {_status_title(row['effective_status'])}"
        )
        options[label] = int(row["id"])
    return options


def _observer_actionable_entries(entries: pd.DataFrame) -> pd.DataFrame:
    """Return entries an observer is still allowed to decide."""
    if entries.empty:
        return entries
    return entries[
        entries["admin_status"].isna()
        & entries["observer_status"].isna()
        & (entries["effective_status"] == "pending")
    ].copy()


def _render_metrics(metrics: dict[str, int]) -> None:
    columns = st.columns(6)
    columns[0].metric("Pending", metrics["pending"])
    columns[1].metric("Accepted", metrics["accepted"])
    columns[2].metric("Rejected", metrics["rejected"])
    columns[3].metric("Today Logins", metrics["today_logins"])
    columns[4].metric("Observers", metrics["observer_users"])
    columns[5].metric("Outsource", metrics["outsource_users"])


def _auth_key(role: str) -> str:
    return f"attendance_auth_{role}"


def _logout_authenticated_role(role: str) -> None:
    st.session_state.pop(_auth_key(role), None)
    st.rerun()


def _render_auth_status(auth: dict[str, Any], role: str) -> None:
    with st.sidebar:
        st.divider()
        st.caption(
            f"Logged in as {auth.get('name', role.title())} "
            f"({role.replace('_', ' ').title()})"
        )
        if st.button("Logout", use_container_width=True, key=f"{role}_logout"):
            _logout_authenticated_role(role)


def _require_admin_auth(service: AttendanceService) -> dict[str, Any] | None:
    session_key = _auth_key("admin")
    auth = st.session_state.get(session_key)
    if auth:
        _render_auth_status(auth, "admin")
        return auth

    st.title("Attendance Admin Login")
    st.warning("Admin approval, user creation, override, and export are password protected.")
    with st.form("attendance_admin_login_form"):
        admin_name = st.text_input("Admin name", value="Admin")
        password = st.text_input("Admin password", type="password")
        submitted = st.form_submit_button("Login", type="primary", use_container_width=True)
        if submitted:
            if verify_password(password, service.get_admin_password_hash()):
                st.session_state[session_key] = {
                    "role": "admin",
                    "name": _clean_name(admin_name) or "Admin",
                }
                st.rerun()
            else:
                st.error("Incorrect admin password.")
    st.caption(
        "Admin password uses MongoDB shared settings when configured, "
        f"otherwise environment variable {ADMIN_PASSWORD_ENV_VAR}."
    )
    return None


def _require_user_auth(service: AttendanceService, role: str) -> dict[str, Any] | None:
    session_key = _auth_key(role)
    auth = st.session_state.get(session_key)
    if auth:
        _render_auth_status(auth, role)
        return auth

    role_title = role.title()
    st.title(f"{role_title} Login")
    users = service.list_users(role=role, active=True)
    if users.empty:
        st.warning(f"Ask admin to create an active {role} user first.")
        return None

    user_options = {str(row["name"]): int(row["id"]) for _, row in users.iterrows()}
    with st.form(f"attendance_{role}_login_form"):
        selected_label = st.selectbox(
            "User",
            options=list(user_options.keys()),
            index=None,
            placeholder="Select your name",
        )
        if role == "outsource":
            credential = st.text_input("Mobile number")
            help_text = "Enter your mobile number saved by admin."
        else:
            credential = st.text_input("Password", type="password")
            help_text = "Enter the observer password saved by admin."
        st.caption(help_text)
        submitted = st.form_submit_button("Login", type="primary", use_container_width=True)
        if submitted:
            if not selected_label:
                st.error("Please select your name first.")
                return None
            if role == "outsource":
                user = service.authenticate_outsource_user(
                    user_id=user_options[selected_label],
                    mobile=credential,
                )
            else:
                user = service.authenticate_user(
                    user_id=user_options[selected_label],
                    password=credential,
                    role=role,
                )
            if user:
                st.session_state[session_key] = user
                st.rerun()
            else:
                st.error("Incorrect login detail or inactive user. Ask admin to check the account if needed.")
    return None


def _render_decision_form(
    service: AttendanceService,
    entries: pd.DataFrame,
    actor_role: str,
    actor_name: str,
    key_prefix: str,
    show_ip: bool = False,
) -> None:
    if entries.empty:
        st.info("No entries available for decision.")
        return

    options = _entry_options(entries, include_ip=show_ip)
    selected_label = st.selectbox("Select entry", options=list(options.keys()), key=f"{key_prefix}_entry")
    selected_entry_id = options[selected_label]
    selected_rows = entries[entries["id"] == selected_entry_id]
    if show_ip and not selected_rows.empty:
        selected_row = selected_rows.iloc[0]
        ip_col, pc_col, user_col = st.columns(3)
        ip_col.text_input(
            "Selected IP address",
            value=_display_ip_address(selected_row.get("ip_address", "")),
            disabled=True,
            key=f"{key_prefix}_selected_ip",
        )
        pc_col.text_input(
            "Selected PC",
            value=str(selected_row.get("pc_name") or ""),
            disabled=True,
            key=f"{key_prefix}_selected_pc",
        )
        user_col.text_input(
            "Selected outsource user",
            value=str(selected_row.get("outsource_name") or ""),
            disabled=True,
            key=f"{key_prefix}_selected_user",
        )
    remarks = st.text_area(
        "Remarks",
        placeholder="Optional. Add reason when rejecting or context for audit.",
        key=f"{key_prefix}_remarks",
    )

    def save_decision(decision: str) -> None:
        try:
            service.decide_entry(
                entry_id=selected_entry_id,
                decision=decision,
                actor_role=actor_role,
                actor_name=actor_name,
                remarks=remarks,
            )
            st.success(f"Entry {decision}.")
            st.rerun()
        except ValueError as exc:
            st.error(str(exc))

    st.caption("Decision")
    accept_col, reject_col = st.columns(2)
    with accept_col:
        if st.button("Accept", use_container_width=True, key=f"{key_prefix}_accept"):
            save_decision("accepted")
    with reject_col:
        if st.button("Reject", use_container_width=True, key=f"{key_prefix}_reject"):
            save_decision("rejected")


def _render_bulk_pending_action(
    service: AttendanceService,
    pending_entries: pd.DataFrame,
    actor_role: str,
    actor_name: str,
    month: str,
    key_prefix: str,
    outsource_user_id: int | None = None,
) -> None:
    if pending_entries.empty:
        return

    accepted_entries = service.list_entries(
        month=month,
        status_filter="accepted",
        outsource_user_id=outsource_user_id,
    )
    accept_ids, reject_ids = _pending_bulk_decision_ids(pending_entries, accepted_entries)
    st.caption(
        f"Bulk pending: {len(accept_ids)} accept, {len(reject_ids)} duplicate reject."
    )
    if st.button(
        "Accept Pending, Reject Duplicates",
        type="primary",
        use_container_width=True,
        key=f"{key_prefix}_bulk_accept_pending",
    ):
        try:
            result = service.accept_pending_reject_duplicates(
                actor_role=actor_role,
                actor_name=actor_name,
                month=month,
                outsource_user_id=outsource_user_id,
            )
            st.success(
                f"Accepted {result['accepted']} pending entries and "
                f"rejected {result['rejected']} duplicates."
            )
            st.rerun()
        except ValueError as exc:
            st.error(str(exc))


ADMIN_SECTIONS = ["Approvals", "Users", "Attendance", "Export", "CL", "Audit"]
OBSERVER_VIEWS = ["Pending", "All Entries"]


def _render_admin_approvals(service: AttendanceService, auth: dict[str, Any]) -> None:
    st.subheader("Admin Decisions")
    filter_col1, filter_col2 = st.columns(2)
    month = filter_col1.selectbox(
        "Month",
        options=_month_options(service),
        format_func=_month_label,
        key="admin_entries_month",
    )
    outsource_users = service.list_users(role="outsource")
    outsource_options = {"All": None}
    if not outsource_users.empty:
        outsource_options.update(
            {row["name"]: int(row["id"]) for _, row in outsource_users.iterrows()}
        )
    outsource_name = filter_col2.selectbox(
        "Outsource user",
        options=list(outsource_options.keys()),
        key="admin_entries_user",
    )
    
    # Fetch pending and accepted/rejected entries separately
    pending_entries = service.list_entries(
        month=month,
        status_filter="pending",
        outsource_user_id=outsource_options[outsource_name],
    )
    
    # Fetch accepted entries
    accepted_entries = service.list_entries(
        month=month,
        status_filter="accepted",
        outsource_user_id=outsource_options[outsource_name],
    )
    
    # Fetch rejected entries
    rejected_entries = service.list_entries(
        month=month,
        status_filter="rejected",
        outsource_user_id=outsource_options[outsource_name],
    )
    
    # Combine accepted and rejected entries
    if not accepted_entries.empty and not rejected_entries.empty:
        decided_entries = pd.concat([accepted_entries, rejected_entries], ignore_index=True)
        # Sort by login_date and login_time_ist descending
        decided_entries = decided_entries.sort_values(
            by=["login_date", "login_time_ist", "id"],
            ascending=[False, False, False],
        )
    elif not accepted_entries.empty:
        decided_entries = accepted_entries
    elif not rejected_entries.empty:
        decided_entries = rejected_entries
    else:
        decided_entries = pd.DataFrame()
    
    # Display pending entries block
    st.markdown("### Pending Entries")
    if not pending_entries.empty:
        ip_values = pending_entries["ip_address"] if "ip_address" in pending_entries.columns else pd.Series([""] * len(pending_entries))
        ip_captured = ip_values.fillna("").astype(str).str.strip().astype(bool).sum()
        st.caption(
            f"IP captured for {ip_captured} of {len(pending_entries)} pending entries. "
            "Old entries may show Not captured."
        )
    
    _render_bulk_pending_action(
        service=service,
        pending_entries=pending_entries,
        actor_role="admin",
        actor_name=auth["name"],
        month=month,
        outsource_user_id=outsource_options[outsource_name],
        key_prefix="admin_decision_pending",
    )
    
    st.dataframe(
        _display_entries(pending_entries, include_ip=True)
        if not pending_entries.empty
        else _empty_entries_display(include_ip=True),
        use_container_width=True,
        hide_index=True,
    )

    st.markdown("---")
    st.caption(f"Decision by: {auth['name']}")
    _render_decision_form(
        service=service,
        entries=pending_entries,
        actor_role="admin",
        actor_name=auth["name"],
        key_prefix="admin_decision_pending",
        show_ip=True,
    )
    
    # Display accepted/rejected entries block
    st.markdown("---")
    st.markdown("### Accepted / Rejected Entries")
    if not decided_entries.empty:
        ip_values = decided_entries["ip_address"] if "ip_address" in decided_entries.columns else pd.Series([""] * len(decided_entries))
        ip_captured = ip_values.fillna("").astype(str).str.strip().astype(bool).sum()
        st.caption(
            f"IP captured for {ip_captured} of {len(decided_entries)} decided entries. "
            "Old entries may show Not captured."
        )
    
    st.dataframe(
        _display_entries(decided_entries, include_ip=True)
        if not decided_entries.empty
        else _empty_entries_display(include_ip=True),
        use_container_width=True,
        hide_index=True,
    )
    
    st.markdown("---")
    st.caption(f"Decision by: {auth['name']}")
    st.caption("Select an entry below to override accepted or rejected decisions anytime.")
    _render_decision_form(
        service=service,
        entries=decided_entries,
        actor_role="admin",
        actor_name=auth["name"],
        key_prefix="admin_decision_decided",
        show_ip=True,
    )


def _render_admin_users(service: AttendanceService, auth: dict[str, Any]) -> None:
    st.subheader("User Management")
    create_col, list_col = st.columns([0.35, 0.65])
    with create_col:
        role = st.radio(
            "User type",
            options=["observer", "outsource"],
            format_func=_status_title,
            horizontal=True,
            key="create_attendance_user_role",
        )
        with st.form("create_attendance_user"):
            name = st.text_input("Name")
            agency = st.selectbox("Agency", AGENCIES, index=None) if role == "outsource" else ""
            mobile = st.text_input("Mobile number")
            gender = st.selectbox("Gender", options=["", "Female", "Male"])
            department = st.selectbox("Department", options=["", "Notice", "Calling"])
            joined_date = st.text_input("Joining date", placeholder="DD-MM-YYYY")
            study = st.text_input("Study")
            if role == "observer":
                password = st.text_input(
                    "Observer password",
                    type="password",
                    help="Leave blank to use the mobile number as the first password.",
                )
            else:
                password = ""
                st.caption("Outsource users verify login with their registered mobile number.")
            details = st.text_area("Other details", placeholder="Optional notes for admin records.")
            submitted = st.form_submit_button("Create User", type="primary", use_container_width=True)
            if submitted:
                try:
                    if role == "outsource" and not agency:
                        raise ValueError("Select an agency for this outsource user.")
                    service.add_user(
                        name=name,
                        role=role,
                        mobile=mobile,
                        agency=agency,
                        password=password,
                        designation=department,
                        joined_date=joined_date,
                        gender=gender,
                        department=department,
                        study=study,
                        details=details,
                        created_by=auth["name"],
                    )
                    st.success("User saved.")
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

    with list_col:
        users = service.list_users()
        if users.empty:
            st.info("No users created yet.")
            return

        display_users = users.rename(
            columns={
                "id": "User ID",
                "name": "Name",
                "mobile": "Mobile",
                "agency": "Agency",
                "role": "Role",
                "designation": "Designation",
                "gender": "Gender",
                "department": "Department",
                "joined_date": "Joined Date",
                "study": "Study",
                "details": "Details",
                "active": "Active",
                "has_password": "Observer Password",
                "created_at": "Created At",
                "created_by": "Created By",
                "updated_at": "Updated At",
            }
        )
        if "Department" in display_users.columns and "Designation" in display_users.columns:
            display_users["Department"] = display_users["Department"].where(
                display_users["Department"].fillna("").astype(str).str.strip().astype(bool),
                display_users["Designation"],
            )
        display_users["Role"] = display_users["Role"].map(_status_title)
        display_users["Observer Password"] = [
            "Not needed" if role == "Outsource" else ("Yes" if has_password else "No")
            for role, has_password in zip(
                display_users["Role"],
                display_users["Observer Password"],
            )
        ]
        display_columns = [
            "User ID",
            "Name",
            "Mobile",
            "Role",
            "Agency",
            "Gender",
            "Department",
            "Joined Date",
            "Study",
            "Details",
            "Active",
            "Observer Password",
            "Created At",
            "Created By",
            "Updated At",
        ]
        display_users = display_users.reindex(
            columns=[column for column in display_columns if column in display_users.columns]
        )
        st.dataframe(display_users, use_container_width=True, hide_index=True)

        user_options = {
            f"#{row['id']} | {row['name']} | {_status_title(row['role'])} | "
            f"{'Active' if row['active'] else 'Inactive'}": int(row["id"])
            for _, row in users.iterrows()
        }
        selected_user = st.selectbox(
            "Activate or deactivate user",
            options=list(user_options.keys()),
            key="admin_toggle_user",
        )
        selected_row = users[users["id"] == user_options[selected_user]].iloc[0]
        next_state = not bool(selected_row["active"])
        action_col, edit_col = st.columns(2)
        with action_col:
            if st.button(
                "Reactivate User" if next_state else "Deactivate User",
                use_container_width=True,
                key="admin_toggle_user_btn",
            ):
                service.set_user_active(
                    user_id=int(selected_row["id"]),
                    active=next_state,
                    actor_name=auth["name"],
                )
                st.success("User status updated.")
                st.rerun()

        with edit_col:
            st.caption("Use the form below to reset password or correct details.")

        with st.expander("Edit Selected User / Reset Password", expanded=False):
            with st.form("edit_attendance_user"):
                edit_name = st.text_input("Name", value=str(selected_row["name"]))
                edit_mobile = st.text_input("Mobile number", value=str(selected_row.get("mobile") or ""))
                gender_options = ["", "Female", "Male"]
                selected_gender = _clean_gender(selected_row.get("gender") or "")
                edit_gender = st.selectbox(
                    "Gender",
                    options=gender_options,
                    index=gender_options.index(selected_gender) if selected_gender in gender_options else 0,
                )
                department_options = ["", "Notice", "Calling"]
                selected_department = _clean_department(
                    selected_row.get("department") or selected_row.get("designation") or ""
                )
                edit_department = st.selectbox(
                    "Department",
                    options=department_options,
                    index=(
                        department_options.index(selected_department)
                        if selected_department in department_options
                        else 0
                    ),
                )
                edit_role = st.selectbox(
                    "User type",
                    options=["observer", "outsource"],
                    index=0 if selected_row["role"] == "observer" else 1,
                    format_func=_status_title,
                )
                edit_agency = st.selectbox(
                    "Agency",
                    AGENCIES,
                    index=AGENCIES.index(selected_row["agency"]) if selected_row["agency"] in AGENCIES else None,
                    key=f"edit_agency_{selected_row['id']}",
                    help="Applies to outsource users for all monthly exports.",
                )
                edit_joined_date = st.text_input(
                    "Joining date",
                    value=str(selected_row.get("joined_date") or ""),
                    placeholder="DD-MM-YYYY",
                )
                edit_study = st.text_input("Study", value=str(selected_row.get("study") or ""))
                if selected_row["role"] == "observer":
                    edit_password = st.text_input(
                        "New observer password",
                        type="password",
                        help="Leave blank to keep the current password.",
                    )
                else:
                    edit_password = ""
                    st.caption("Outsource users do not need a password; mobile number is used.")
                edit_details = st.text_area("Other details", value=str(selected_row.get("details") or ""))
                update_submitted = st.form_submit_button(
                    "Update User",
                    type="primary",
                    use_container_width=True,
                )
                if update_submitted:
                    try:
                        if edit_role == "outsource" and not edit_agency:
                            raise ValueError("Select an agency for this outsource user.")
                        service.update_user_profile(
                            user_id=int(selected_row["id"]),
                            name=edit_name,
                            mobile=edit_mobile,
                            agency=edit_agency,
                            role=edit_role,
                            designation=edit_department,
                            joined_date=edit_joined_date,
                            gender=edit_gender,
                            department=edit_department,
                            study=edit_study,
                            details=edit_details,
                            password=edit_password,
                            actor_name=auth["name"],
                        )
                        st.success("User updated.")
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))


def _render_admin_add_attendance(service: AttendanceService, auth: dict[str, Any]) -> None:
    st.subheader("Add Attendance")
    st.caption(
        "Manually record an accepted login for a person on a specific date. "
        "One entry is allowed per person per day."
    )

    active_users = service.list_users(role="outsource", active=True)
    if active_users.empty:
        st.warning("Create an active outsource user before adding attendance.")
        return

    user_options = _user_select_options(active_users)
    shift_options = {f"{code} - {label}": code for code, label in SHIFT_LABELS.items()}
    with st.form("admin_add_attendance"):
        selected_user = st.selectbox(
            "Outsource user",
            options=list(user_options.keys()),
            key="admin_add_att_user",
        )
        col_date, col_shift = st.columns(2)
        with col_date:
            login_date = st.date_input(
                "Attendance date",
                value=now_ist().date(),
                format="DD-MM-YYYY",
                key="admin_add_att_date",
            )
        with col_shift:
            selected_shift = st.selectbox(
                "Shift",
                options=list(shift_options.keys()),
                index=1,
                key="admin_add_att_shift",
            )
        remarks = st.text_area(
            "Remarks",
            placeholder="Optional reason or note.",
            key="admin_add_att_remarks",
        )
        submitted = st.form_submit_button(
            "Add Attendance",
            type="primary",
            use_container_width=True,
        )
        if submitted:
            try:
                entry_id = service.add_manual_login(
                    outsource_user_id=user_options[selected_user],
                    login_date=login_date,
                    shift_code=shift_options[selected_shift],
                    remarks=remarks,
                    actor_name=auth["name"],
                )
                st.success(f"Attendance added. Entry ID: {entry_id}")
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))


def _render_admin_change_shift(service: AttendanceService, auth: dict[str, Any]) -> None:
    st.subheader("Change Shift")
    st.caption("Override the shift recorded on an existing login entry.")

    month = st.selectbox(
        "Month",
        options=_month_options(service),
        format_func=_month_label,
        key="admin_shift_month",
    )
    entries = service.list_entries(month=month)
    if entries.empty:
        st.info("No login entries for this month.")
        return

    entry_options = {
        f"#{int(row['id'])} | {row['outsource_name']} | {row['login_date']} | "
        f"{row['shift_code']} - {row['shift_name']}": int(row["id"])
        for _, row in entries.iterrows()
    }
    selected_entry = st.selectbox(
        "Login entry",
        options=list(entry_options.keys()),
        key="admin_shift_entry",
    )
    selected_row = entries[entries["id"] == entry_options[selected_entry]].iloc[0]

    shift_options = {f"{code} - {label}": code for code, label in SHIFT_LABELS.items()}
    shift_labels = list(shift_options.keys())
    current_code = str(selected_row.get("shift_code") or "")
    current_index = next(
        (i for i, label in enumerate(shift_labels) if shift_options[label] == current_code),
        0,
    )
    with st.form("admin_change_shift"):
        selected_shift = st.selectbox(
            "New shift",
            options=shift_labels,
            index=current_index,
            key="admin_change_shift_value",
        )
        submitted = st.form_submit_button(
            "Update Shift",
            type="primary",
            use_container_width=True,
        )
        if submitted:
            try:
                service.update_entry_shift(
                    entry_id=int(selected_row["id"]),
                    shift_code=shift_options[selected_shift],
                    actor_name=auth["name"],
                )
                st.success("Shift updated.")
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))


def _render_admin_attendance(service: AttendanceService, auth: dict[str, Any]) -> None:
    _render_admin_add_attendance(service, auth)
    st.markdown("---")
    _render_admin_change_shift(service, auth)
    st.markdown("---")
    st.subheader("Attendance Register")
    month = st.selectbox(
        "Attendance month",
        options=_month_options(service),
        format_func=_month_label,
        key="admin_att_month",
    )
    matrix = service.build_monthly_attendance_df(month)
    st.caption(
        "Legend: M 07:00-08:59, G 09:00-12:59, E 13:00-16:59, "
        f"N 19:00-21:59, O other, P pending, CL casual leave. Present Days exclude CL; "
        f"Total = Present Days + CL. Attendance % uses Total over "
        f"{ATTENDANCE_PERCENT_BASE_DAYS} working days. Rejected entries are excluded."
    )
    if not matrix.empty:
        avg_attendance = float(matrix["Attendance %"].mean())
        top_attendance = float(matrix["Attendance %"].max())
        fully_present = int((matrix["Attendance %"] >= 100).sum())
        att_col1, att_col2, att_col3 = st.columns(3)
        att_col1.metric("Average Attendance", f"{avg_attendance:.2f}%")
        att_col2.metric("Highest Attendance", f"{top_attendance:.2f}%")
        att_col3.metric("100% Attendance", fully_present)
    st.dataframe(
        matrix,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Attendance %": st.column_config.ProgressColumn(
                "Attendance %",
                format="%.2f%%",
                min_value=0,
                max_value=100,
            )
        },
    )

    st.markdown("---")
    st.subheader("Raw Login Data")
    st.dataframe(service.build_raw_attendance_df(month), use_container_width=True, hide_index=True)


def _cl_display_df(cl_entries: pd.DataFrame) -> pd.DataFrame:
    if cl_entries.empty:
        return pd.DataFrame(
            columns=[
                "CL ID",
                "Outsource Name",
                "CL Date",
                "Remarks",
                "Active",
                "Created At",
                "Created By",
                "Updated At",
                "Updated By",
            ]
        )

    display = cl_entries.rename(
        columns={
            "id": "CL ID",
            "outsource_name": "Outsource Name",
            "cl_date": "CL Date",
            "remarks": "Remarks",
            "outsource_active": "Active",
            "created_at": "Created At",
            "created_by": "Created By",
            "updated_at": "Updated At",
            "updated_by": "Updated By",
        }
    )
    return display.reindex(
        columns=[
            "CL ID",
            "Outsource Name",
            "CL Date",
            "Remarks",
            "Active",
            "Created At",
            "Created By",
            "Updated At",
            "Updated By",
        ]
    )


def _user_select_options(users: pd.DataFrame) -> dict[str, int]:
    return {
        f"{row['name']} | {row.get('mobile') or ''}".rstrip(" | "): int(row["id"])
        for _, row in users.iterrows()
    }


def _render_admin_cl(service: AttendanceService, auth: dict[str, Any]) -> None:
    st.subheader("CL Management")
    st.caption("CL days are counted as present in the monthly attendance register.")

    active_users = service.list_users(role="outsource", active=True)
    create_col, list_col = st.columns([0.34, 0.66])
    with create_col:
        st.caption("Add CL")
        if active_users.empty:
            st.warning("Create an active outsource user before adding CL.")
        else:
            user_options = _user_select_options(active_users)
            with st.form("create_cl_entry"):
                selected_user = st.selectbox(
                    "Outsource user",
                    options=list(user_options.keys()),
                    key="create_cl_user",
                )
                cl_date = st.date_input(
                    "CL date",
                    value=now_ist().date(),
                    format="DD-MM-YYYY",
                    key="create_cl_date",
                )
                remarks = st.text_area("Remarks", placeholder="Optional reason or note.")
                submitted = st.form_submit_button("Add CL", type="primary", use_container_width=True)
                if submitted:
                    try:
                        service.add_cl_entry(
                            outsource_user_id=user_options[selected_user],
                            cl_date=cl_date,
                            remarks=remarks,
                            actor_name=auth["name"],
                        )
                        st.success("CL saved.")
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))

    with list_col:
        month = st.selectbox(
            "CL month",
            options=_month_options(service),
            format_func=_month_label,
            key="admin_cl_month",
        )
        cl_entries = service.list_cl_entries(month=month)
        st.dataframe(_cl_display_df(cl_entries), use_container_width=True, hide_index=True)

        if cl_entries.empty:
            st.info("No CL entries for this month.")
            return

        entry_options = {
            f"#{row['id']} | {row['outsource_name']} | {row['cl_date']}": int(row["id"])
            for _, row in cl_entries.iterrows()
        }
        selected_entry = st.selectbox(
            "Change existing CL",
            options=list(entry_options.keys()),
            key="admin_cl_entry",
        )
        selected_row = cl_entries[cl_entries["id"] == entry_options[selected_entry]].iloc[0]

        if active_users.empty:
            st.warning("No active outsource users available for CL updates.")
            if st.button("Delete Selected CL", use_container_width=True, key="delete_cl_entry_btn"):
                try:
                    service.delete_cl_entry(int(selected_row["id"]), actor_name=auth["name"])
                    st.success("CL deleted.")
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))
            return

        edit_user_options = _user_select_options(active_users)
        current_user_id = int(selected_row["outsource_user_id"])
        edit_labels = list(edit_user_options.keys())
        edit_values = list(edit_user_options.values())
        edit_index = edit_values.index(current_user_id) if current_user_id in edit_values else 0

        with st.form("edit_cl_entry"):
            edit_user = st.selectbox(
                "Outsource user",
                options=edit_labels,
                index=edit_index,
                key="edit_cl_user",
            )
            edit_date = st.date_input(
                "CL date",
                value=_date_input_default(selected_row.get("cl_date")),
                format="DD-MM-YYYY",
                key="edit_cl_date",
            )
            edit_remarks = st.text_area(
                "Remarks",
                value=str(selected_row.get("remarks") or ""),
                key="edit_cl_remarks",
            )
            update_submitted = st.form_submit_button(
                "Update CL",
                type="primary",
                use_container_width=True,
            )
            if update_submitted:
                try:
                    service.update_cl_entry(
                        cl_id=int(selected_row["id"]),
                        outsource_user_id=edit_user_options[edit_user],
                        cl_date=edit_date,
                        remarks=edit_remarks,
                        actor_name=auth["name"],
                    )
                    st.success("CL updated.")
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

        if st.button("Delete Selected CL", use_container_width=True, key="delete_cl_entry_btn"):
            try:
                service.delete_cl_entry(int(selected_row["id"]), actor_name=auth["name"])
                st.success("CL deleted.")
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))


def _render_admin_export(service: AttendanceService) -> None:
    st.subheader("Excel Export")
    monthly_tab, yearly_tab = st.tabs(["Monthly", "Yearly"])

    with monthly_tab:
        st.caption(f"One Excel file with separate attendance sheets for {DEFAULT_AGENCY} and {VRAJ_AGENCY}.")
        month = st.selectbox(
            "Export month",
            options=_month_options(service),
            format_func=_month_label,
            key="admin_export_month",
        )
        excel_bytes = service.export_attendance_workbook(month)
        st.download_button(
            "Download Monthly Attendance Excel",
            data=excel_bytes,
            file_name=f"outsource_attendance_{month}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    with yearly_tab:
        year = st.selectbox(
            "Export year",
            options=_year_options(service),
            key="admin_export_year",
        )
        yearly_excel_bytes = service.export_yearly_attendance_workbook(int(year))
        st.download_button(
            "Download Yearly Attendance Excel",
            data=yearly_excel_bytes,
            file_name=f"outsource_attendance_{year}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def _render_admin_audit(service: AttendanceService) -> None:
    st.subheader("Audit Trail")
    st.dataframe(service.get_audit_log(limit=1000), use_container_width=True, hide_index=True)


def render_attendance_admin_page() -> None:
    service = get_attendance_service()
    auth = _require_admin_auth(service)
    if not auth:
        return

    st.title("Outsource Attendance Admin")
    st.caption(getattr(service, "storage_label", "Attendance storage ready"))

    _render_metrics(service.get_summary_metrics())
    st.markdown("---")

    section = st.radio(
        "Admin section",
        options=ADMIN_SECTIONS,
        horizontal=True,
        key="admin_section",
    )
    st.markdown("---")

    if section == "Approvals":
        _render_admin_approvals(service, auth)
    elif section == "Users":
        _render_admin_users(service, auth)
    elif section == "Attendance":
        _render_admin_attendance(service, auth)
    elif section == "Export":
        _render_admin_export(service)
    elif section == "CL":
        _render_admin_cl(service, auth)
    else:
        _render_admin_audit(service)


def render_attendance_observer_page() -> None:
    service = get_attendance_service()
    auth = _require_user_auth(service, "observer")
    if not auth:
        return

    st.title("Observer Approval Desk")
    _render_metrics(service.get_summary_metrics())
    st.markdown("---")

    st.caption(f"Observer: {auth['name']}")
    month = st.selectbox(
        "Month",
        options=_month_options(service),
        format_func=_month_label,
        key="observer_month",
    )

    view = st.radio(
        "Observer view",
        options=OBSERVER_VIEWS,
        horizontal=True,
        key="observer_view",
    )

    if view == "Pending":
        pending_entries = service.list_entries(month=month, status_filter="pending")
        _render_bulk_pending_action(
            service=service,
            pending_entries=pending_entries,
            actor_role="observer",
            actor_name=auth["name"],
            month=month,
            key_prefix="observer_pending",
        )
        st.dataframe(
            _display_entries(pending_entries) if not pending_entries.empty else _empty_entries_display(),
            use_container_width=True,
            hide_index=True,
        )
        actionable_entries = _observer_actionable_entries(pending_entries)
        _render_decision_form(
            service=service,
            entries=actionable_entries,
            actor_role="observer",
            actor_name=auth["name"],
            key_prefix="observer_pending",
        )
    else:
        entries = service.list_entries(month=month)
        st.dataframe(
            _display_entries(entries) if not entries.empty else _empty_entries_display(),
            use_container_width=True,
            hide_index=True,
        )
        st.markdown("---")
        st.caption("Completed entries are read-only for observers. Only pending entries can be decided.")
        editable_entries = _observer_actionable_entries(entries)
        _render_decision_form(
            service=service,
            entries=editable_entries,
            actor_role="observer",
            actor_name=auth["name"],
            key_prefix="observer_all",
        )


def render_outsource_login_page() -> None:
    service = get_attendance_service()
    auth = _require_user_auth(service, "outsource")
    if not auth:
        return

    current_time = now_ist()
    shift_code, shift_name = classify_shift(current_time)

    st.title("Outsource Login")
    st.caption(f"Outsource user: {auth['name']}")
    st.metric("Current IST Shift", f"{shift_code} - {shift_name}")
    st.caption(current_time.strftime("%d-%m-%Y %H:%M:%S IST"))

    # Auto-detect only helps the packaged EXE, where the hostname is the real
    # PC. On the hosted web app it would just read the server name, so leave it
    # blank there and require the user to type their PC name.
    detected_pc_name = get_local_pc_name() if getattr(sys, "frozen", False) else ""

    with st.form("outsource_login_form"):
        st.text_input("Name", value=auth["name"], disabled=True)
        pc_name = st.text_input(
            "PC Name",
            value=detected_pc_name,
            placeholder="Enter your PC name",
            help="Type the name of the computer you are logging in from.",
        )
        submitted = st.form_submit_button("Submit Login", type="primary", use_container_width=True)
        if submitted:
            if not str(pc_name or "").strip():
                st.error("Please enter your PC name before submitting.")
                return
            try:
                entry_id = service.submit_login(
                    int(auth["id"]),
                    pc_name,
                    ip_address=get_client_ip_address(),
                )
                st.success(f"Login submitted. Entry ID: {entry_id}")
            except ValueError as exc:
                st.error(str(exc))

    st.markdown("---")
    st.subheader("My Recent Entries")
    recent = service.list_entries(outsource_user_id=int(auth["id"]), limit=10)
    st.dataframe(
        _display_entries(recent) if not recent.empty else _empty_entries_display(),
        use_container_width=True,
        hide_index=True,
    )
