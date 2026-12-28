import sqlite3
import sys
from datetime import datetime, time
from io import BytesIO

import pytest
from openpyxl import load_workbook

from src.outsource_attendance import (
    ADMIN_PASSWORD_ENV_VAR,
    ALREADY_LOGGED_IN_TODAY_MESSAGE,
    DB_ENV_VAR,
    IST,
    WINDOWS_APP_DATA_DIR,
    AttendanceService,
    MongoAttendanceService,
    classify_notice_shift,
    classify_shift,
    get_default_db_path,
    get_local_pc_name,
    hash_password,
    is_mongodb_required,
    verify_password,
)


def _insert_legacy_login(service, outsource_user_id, name, login_at, pc_name="pc-legacy"):
    """Insert a raw login row directly, bypassing the one-login-per-day guard.

    Used to simulate duplicate same-day entries that already existed in the
    database before the one-login-per-day rule was introduced.
    """
    shift_code, shift_name = classify_shift(login_at)
    created_at = login_at.isoformat(timespec="seconds")
    with service._connect() as conn:
        cursor = conn.execute(
            """
            INSERT INTO login_entries (
                outsource_user_id, outsource_name, pc_name, ip_address,
                login_time_ist, login_date, shift_code, shift_name, created_at
            )
            VALUES (?, ?, ?, '', ?, ?, ?, ?, ?)
            """,
            (
                int(outsource_user_id),
                name,
                pc_name.upper(),
                created_at,
                login_at.date().isoformat(),
                shift_code,
                shift_name,
                created_at,
            ),
        )
        return int(cursor.lastrowid)


def _submit_notice_acks(
    service,
    outsource_user_id,
    count,
    submitted_at,
    *,
    start=1,
    pc_name="HELPLINE 1",
    remarks="Pending ACK.",
):
    report_ids = []
    for value in range(start, start + count):
        report_ids.append(
            service.submit_pending_notice(
                outsource_user_id,
                acknowledgement_number=f"{value:014d}",
                remarks=remarks,
                pc_name=pc_name,
                submitted_at=submitted_at,
            )
        )
    return report_ids


def test_classify_shift_boundaries():
    assert classify_shift(time(7, 0))[0] == "M"
    assert classify_shift(time(8, 59))[0] == "M"
    assert classify_shift(time(9, 0))[0] == "G"
    assert classify_shift(time(11, 59))[0] == "G"
    assert classify_shift(time(12, 59))[0] == "G"
    assert classify_shift(time(13, 0))[0] == "E"
    assert classify_shift(time(16, 59))[0] == "E"
    assert classify_shift(time(19, 0))[0] == "N"
    assert classify_shift(time(21, 59))[0] == "N"
    assert classify_shift(time(22, 0))[0] == "O"


def test_notice_shift_boundaries_use_only_morning_evening_and_night():
    assert classify_notice_shift(time(7, 59)) == ("N", "Night")
    assert classify_notice_shift(time(8, 0)) == ("M", "Morning")
    assert classify_notice_shift(time(13, 59)) == ("M", "Morning")
    assert classify_notice_shift(time(14, 0)) == ("E", "Evening")
    assert classify_notice_shift(time(19, 59)) == ("E", "Evening")
    assert classify_notice_shift(time(20, 0)) == ("N", "Night")
    assert classify_notice_shift(time(23, 59)) == ("N", "Night")
    assert classify_notice_shift(time(0, 0)) == ("N", "Night")


def test_default_db_path_prefers_env_override(monkeypatch, tmp_path):
    custom_path = tmp_path / "custom.sqlite"

    monkeypatch.setenv(DB_ENV_VAR, str(custom_path))
    monkeypatch.setattr(sys, "frozen", True, raising=False)

    assert get_default_db_path() == custom_path


def test_frozen_default_db_path_uses_local_app_data(monkeypatch, tmp_path):
    monkeypatch.delenv(DB_ENV_VAR, raising=False)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path))
    monkeypatch.setattr(sys, "frozen", True, raising=False)

    assert get_default_db_path() == (
        tmp_path / WINDOWS_APP_DATA_DIR / "data" / "outsource_attendance.sqlite"
    )


def test_local_pc_name_uses_windows_computername(monkeypatch):
    monkeypatch.setenv("COMPUTERNAME", "cyber-pc-01")
    monkeypatch.setenv("HOSTNAME", "other-host")

    assert get_local_pc_name() == "CYBER-PC-01"


def test_local_pc_name_falls_back_to_socket_hostname(monkeypatch):
    monkeypatch.delenv("COMPUTERNAME", raising=False)
    monkeypatch.delenv("HOSTNAME", raising=False)
    monkeypatch.setattr("src.outsource_attendance.socket.gethostname", lambda: "fallback-pc")

    assert get_local_pc_name() == "FALLBACK-PC"


@pytest.mark.parametrize("value", ["1", "true", "TRUE", "yes", "on"])
def test_mongodb_required_accepts_truthy_env_values(monkeypatch, value):
    monkeypatch.setenv("DATALENS_REQUIRE_MONGODB", value)

    assert is_mongodb_required()


@pytest.mark.parametrize("value", ["", "0", "false", "no", "off"])
def test_mongodb_required_rejects_falsey_env_values(monkeypatch, value):
    monkeypatch.setenv("DATALENS_REQUIRE_MONGODB", value)

    assert not is_mongodb_required()


def test_admin_password_hash_uses_env_fallback(monkeypatch, tmp_path):
    monkeypatch.setenv(ADMIN_PASSWORD_ENV_VAR, "local-admin-pass")

    service = AttendanceService(tmp_path / "attendance.sqlite")

    assert verify_password("local-admin-pass", service.get_admin_password_hash())
    assert not verify_password("admin123", service.get_admin_password_hash())


def test_mongo_admin_password_hash_prefers_shared_setting(monkeypatch):
    class FakeSettings:
        def find_one(self, query, projection):
            return {"password_hash": hash_password("shared-admin-pass")}

    monkeypatch.setenv(ADMIN_PASSWORD_ENV_VAR, "local-admin-pass")
    service = MongoAttendanceService.__new__(MongoAttendanceService)
    service.settings = FakeSettings()

    assert verify_password("shared-admin-pass", service.get_admin_password_hash())
    assert not verify_password("local-admin-pass", service.get_admin_password_hash())


def test_observer_decision_and_admin_override(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Asha Contractor", "outsource", "9876543210")
    service.add_user("Observer One", "observer", "9876543211")

    entry_id = service.submit_login(
        outsource_id,
        "pc-01",
        login_at=datetime(2026, 5, 1, 8, 30, tzinfo=IST),
    )
    service.decide_entry(entry_id, "accepted", "observer", "Observer One")
    service.decide_entry(entry_id, "rejected", "admin", "Admin", "Wrong PC")

    entries = service.list_entries(month="2026-05")

    assert entries.iloc[0]["observer_status"] == "accepted"
    assert entries.iloc[0]["admin_status"] == "rejected"
    assert entries.iloc[0]["effective_status"] == "rejected"
    assert entries.iloc[0]["decision_source"] == "Admin Override"
    assert entries.iloc[0]["final_remarks"] == "Wrong PC"


def test_observer_cannot_change_completed_observer_decision(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Asha Contractor", "outsource", "9876543210")
    entry_id = service.submit_login(
        outsource_id,
        "pc-01",
        login_at=datetime(2026, 5, 1, 8, 30, tzinfo=IST),
    )

    service.decide_entry(entry_id, "accepted", "observer", "Observer One")

    with pytest.raises(ValueError, match="pending entries"):
        service.decide_entry(entry_id, "rejected", "observer", "Observer Two")

    entries = service.list_entries(month="2026-05")
    assert entries.iloc[0]["observer_status"] == "accepted"
    assert entries.iloc[0]["effective_status"] == "accepted"


def test_monthly_attendance_counts_only_accepted_days(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Ravi Outsource", "outsource", "9876543212")

    first = service.submit_login(
        outsource_id,
        "pc-a",
        login_at=datetime(2026, 5, 2, 9, 15, tzinfo=IST),
    )
    second = service.submit_login(
        outsource_id,
        "pc-b",
        login_at=datetime(2026, 5, 3, 19, 30, tzinfo=IST),
    )
    third = service.submit_login(
        outsource_id,
        "pc-c",
        login_at=datetime(2026, 5, 4, 13, 30, tzinfo=IST),
    )

    service.decide_entry(first, "accepted", "admin", "Admin")
    service.decide_entry(second, "accepted", "admin", "Admin")
    service.decide_entry(third, "rejected", "admin", "Admin")

    matrix = service.build_monthly_attendance_df("2026-05")
    row = matrix[matrix["Name"] == "Ravi Outsource"].iloc[0]

    assert row["02 Sat"] == "G"
    assert row["03 Sun"] == "N"
    assert row["04 Mon"] == ""
    assert row["Total G"] == 1
    assert row["Total N"] == 1
    assert row["Present Days"] == 2
    assert row["CL"] == 0
    assert row["Total"] == 2
    assert row["Attendance %"] == 7.69


def test_submit_login_allows_only_one_login_per_day(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Once Daily User", "outsource", "9876543250")

    first = service.submit_login(
        outsource_id,
        "pc-a",
        login_at=datetime(2026, 5, 12, 8, 30, tzinfo=IST),
    )

    with pytest.raises(ValueError, match="already submitted your login for today"):
        service.submit_login(
            outsource_id,
            "pc-b",
            login_at=datetime(2026, 5, 12, 19, 30, tzinfo=IST),
        )

    # A login on a different day is still allowed.
    second_day = service.submit_login(
        outsource_id,
        "pc-c",
        login_at=datetime(2026, 5, 13, 9, 30, tzinfo=IST),
    )

    entries = service.list_entries(outsource_user_id=outsource_id)
    assert entries["id"].tolist() == [second_day, first]
    assert "only one login is allowed per day" in ALREADY_LOGGED_IN_TODAY_MESSAGE.lower()


def test_monthly_attendance_percentage_uses_fixed_26_day_base(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Percentage User", "outsource", "9876543220")

    for day in range(1, 27):
        entry_id = service.submit_login(
            outsource_id,
            f"pc-{day}",
            login_at=datetime(2026, 5, day, 9, 30, tzinfo=IST),
        )
        service.decide_entry(entry_id, "accepted", "admin", "Admin")

    matrix = service.build_monthly_attendance_df("2026-05")
    row = matrix[matrix["Name"] == "Percentage User"].iloc[0]

    assert row["Present Days"] == 26
    assert row["CL"] == 0
    assert row["Total"] == 26
    assert row["Attendance %"] == 100.0


def test_cl_entry_counts_as_present_day(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("CL User", "outsource", "9876543240")

    service.add_cl_entry(outsource_id, "2026-05-05", remarks="Approved CL")

    matrix = service.build_monthly_attendance_df("2026-05")
    row = matrix[matrix["Name"] == "CL User"].iloc[0]

    assert row["05 Tue"] == "CL"
    assert row["Present Days"] == 0
    assert row["CL"] == 1
    assert row["Total"] == 1
    assert row["Attendance %"] == 3.85


def test_cl_does_not_double_count_accepted_login_day(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("CL Double User", "outsource", "9876543241")

    entry_id = service.submit_login(
        outsource_id,
        "pc-cl",
        login_at=datetime(2026, 5, 6, 9, 30, tzinfo=IST),
    )
    service.decide_entry(entry_id, "accepted", "admin", "Admin")
    service.add_cl_entry(outsource_id, "2026-05-06", remarks="Same day CL")

    matrix = service.build_monthly_attendance_df("2026-05")
    row = matrix[matrix["Name"] == "CL Double User"].iloc[0]

    assert row["06 Wed"] == "G"
    assert row["Present Days"] == 1
    assert row["CL"] == 0
    assert row["Total"] == 1


def test_cl_entry_can_be_updated_and_deleted(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    first_user = service.add_user("CL First User", "outsource", "9876543242")
    second_user = service.add_user("CL Second User", "outsource", "9876543243")

    cl_id = service.add_cl_entry(first_user, "2026-05-07")
    service.update_cl_entry(cl_id, second_user, "2026-05-08", remarks="Changed")

    cl_entries = service.list_cl_entries(month="2026-05")

    assert cl_entries.iloc[0]["outsource_name"] == "CL Second User"
    assert cl_entries.iloc[0]["cl_date"] == "2026-05-08"
    assert cl_entries.iloc[0]["remarks"] == "Changed"

    service.delete_cl_entry(cl_id)

    assert service.list_cl_entries(month="2026-05").empty


def test_user_joined_date_is_saved_and_exported(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    user_id = service.add_user(
        "Joined User",
        "outsource",
        "9876543221",
        joined_date="17-05-2026",
    )

    users = service.list_users(role="outsource")

    assert users[users["id"] == user_id].iloc[0]["joined_date"] == "2026-05-17"


def test_pending_filter_only_includes_entries_with_no_decision(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Pending Filter User", "outsource", "9876543218")
    decided_entry = service.submit_login(
        outsource_id,
        "pc-a",
        login_at=datetime(2026, 5, 5, 9, 30, tzinfo=IST),
    )
    pending_entry = service.submit_login(
        outsource_id,
        "pc-b",
        login_at=datetime(2026, 5, 6, 9, 30, tzinfo=IST),
    )

    service.decide_entry(decided_entry, "accepted", "observer", "Observer One")

    pending = service.list_entries(month="2026-05", status_filter="pending")

    assert pending["id"].tolist() == [pending_entry]


def test_bulk_accept_pending_rejects_same_day_duplicates(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    first_user = service.add_user("Bulk First User", "outsource", "9876543240")
    second_user = service.add_user("Bulk Second User", "outsource", "9876543241")

    first_entry = service.submit_login(
        first_user,
        "pc-a",
        login_at=datetime(2026, 5, 7, 8, 15, tzinfo=IST),
    )
    duplicate_entry = _insert_legacy_login(
        service,
        first_user,
        "Bulk First User",
        datetime(2026, 5, 7, 8, 45, tzinfo=IST),
    )
    other_entry = service.submit_login(
        second_user,
        "pc-c",
        login_at=datetime(2026, 5, 7, 9, 30, tzinfo=IST),
    )

    result = service.accept_pending_reject_duplicates(
        actor_role="observer",
        actor_name="Observer Bulk",
        month="2026-05",
    )
    entries = service.list_entries(month="2026-05").set_index("id")

    assert result == {"pending": 3, "accepted": 2, "rejected": 1}
    assert entries.loc[first_entry, "effective_status"] == "accepted"
    assert entries.loc[duplicate_entry, "effective_status"] == "rejected"
    assert entries.loc[duplicate_entry, "final_remarks"] == "Bulk rejected duplicate pending entry."
    assert entries.loc[other_entry, "effective_status"] == "accepted"


def test_bulk_rejects_pending_duplicate_when_day_already_accepted(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Bulk Accepted User", "outsource", "9876543242")

    accepted_entry = service.submit_login(
        outsource_id,
        "pc-a",
        login_at=datetime(2026, 5, 8, 8, 15, tzinfo=IST),
    )
    duplicate_entry = _insert_legacy_login(
        service,
        outsource_id,
        "Bulk Accepted User",
        datetime(2026, 5, 8, 8, 45, tzinfo=IST),
    )
    service.decide_entry(accepted_entry, "accepted", "observer", "Observer One")

    result = service.accept_pending_reject_duplicates(
        actor_role="admin",
        actor_name="Admin Bulk",
        month="2026-05",
    )
    entries = service.list_entries(month="2026-05").set_index("id")

    assert result == {"pending": 1, "accepted": 0, "rejected": 1}
    assert entries.loc[accepted_entry, "effective_status"] == "accepted"
    assert entries.loc[duplicate_entry, "effective_status"] == "rejected"


def test_summary_metrics_count_effective_status_without_loading_entries(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    service.add_user("Observer Summary", "observer", "9876543230")
    first_user = service.add_user("Summary One", "outsource", "9876543231")
    second_user = service.add_user("Summary Two", "outsource", "9876543232")

    accepted_entry = service.submit_login(
        first_user,
        "pc-a",
        login_at=datetime(2026, 5, 9, 9, 30, tzinfo=IST),
    )
    rejected_entry = service.submit_login(
        first_user,
        "pc-b",
        login_at=datetime(2026, 5, 10, 9, 30, tzinfo=IST),
    )
    service.submit_login(
        second_user,
        "pc-c",
        login_at=datetime(2026, 5, 11, 9, 30, tzinfo=IST),
    )

    service.decide_entry(accepted_entry, "accepted", "observer", "Observer Summary")
    service.decide_entry(rejected_entry, "accepted", "observer", "Observer Summary")
    service.decide_entry(rejected_entry, "rejected", "admin", "Admin")

    metrics = service.get_summary_metrics()

    assert metrics["accepted"] == 1
    assert metrics["rejected"] == 1
    assert metrics["pending"] == 1
    assert metrics["observer_users"] == 1
    assert metrics["outsource_users"] == 2


def test_list_entries_limit_returns_newest_entries(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Limited User", "outsource", "9876543233")

    for day in range(1, 5):
        service.submit_login(
            outsource_id,
            f"pc-{day}",
            login_at=datetime(2026, 5, day, 9, 30, tzinfo=IST),
        )

    entries = service.list_entries(outsource_user_id=outsource_id, limit=2)

    assert entries["pc_name"].tolist() == ["PC-4", "PC-3"]


def test_login_ip_address_is_stored_and_exported(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("IP Audit User", "outsource", "9876543219")

    service.submit_login(
        outsource_id,
        "pc-ip",
        login_at=datetime(2026, 5, 7, 10, 30, tzinfo=IST),
        ip_address="203.0.113.10",
    )

    entries = service.list_entries(month="2026-05")
    raw = service.build_raw_attendance_df("2026-05")

    assert entries.iloc[0]["ip_address"] == "203.0.113.10"
    assert raw.iloc[0]["IP Address"] == "203.0.113.10"


def test_missing_ip_address_displays_as_not_captured(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("No IP User", "outsource", "9876543222")

    service.submit_login(
        outsource_id,
        "pc-no-ip",
        login_at=datetime(2026, 5, 8, 10, 30, tzinfo=IST),
    )

    raw = service.build_raw_attendance_df("2026-05")

    assert raw.iloc[0]["IP Address"] == "Not captured"


def test_export_workbook_contains_attendance_sheets(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Neha Vendor", "outsource", "9876543213")
    entry_id = service.submit_login(
        outsource_id,
        "pc-x",
        login_at=datetime(2026, 5, 4, 7, 30, tzinfo=IST),
    )
    service.decide_entry(entry_id, "accepted", "admin", "Admin")

    workbook_bytes = service.export_attendance_workbook("2026-05")
    workbook = load_workbook(BytesIO(workbook_bytes))

    assert workbook.sheetnames == [
        "Login Register",
        "Real Enterprise",
        "Vraj Enterprise",
        "Daily Summary",
        "CL Register",
        "User Master",
        "Audit Log",
    ]
    assert workbook["Real Enterprise"]["A1"].value == "Monthly Attendance - Real Enterprise"
    assert workbook["Real Enterprise"]["A4"].value == "Neha Vendor"
    assert workbook["Vraj Enterprise"].max_row == 3


def test_agency_export_and_profile_changes(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    service.add_user("Existing", "outsource", "9000000001")
    with service._connect() as conn:
        conn.execute("UPDATE users SET agency = NULL")
    service.initialize()
    uid = service.add_user("New", "outsource", "9000000002", agency="Vraj Enterprise")
    service.update_user_profile(uid, "New", "9000000002", "outsource")
    entry = service.submit_login(uid, "pc", login_at=datetime(2026, 5, 4, 7, 30, tzinfo=IST))
    service.decide_entry(entry, "accepted", "admin", "Admin")
    book = load_workbook(BytesIO(service.export_attendance_workbook("2026-05")))
    real, vraj = book["Real Enterprise"], book["Vraj Enterprise"]
    assert real.max_row == vraj.max_row == 4
    assert real["A4"].value == "Existing"
    assert vraj["A4"].value == "New"
    assert vraj["E4"].value == "M"
    assert real["E4"].value != "M"
    service.update_user_profile(uid, "New", "9000000002", "outsource", agency="Real Enterprise")
    assert set(service.list_users()["agency"]) == {"Real Enterprise"}


def test_yearly_export_contains_summary_and_month_dropdown(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    outsource_id = service.add_user("Yearly User", "outsource", "9876543244")
    entry_id = service.submit_login(
        outsource_id,
        "pc-year",
        login_at=datetime(2026, 5, 4, 9, 30, tzinfo=IST),
    )
    service.decide_entry(entry_id, "accepted", "admin", "Admin")
    service.add_cl_entry(outsource_id, "2026-05-05")

    workbook_bytes = service.export_yearly_attendance_workbook(2026)
    workbook = load_workbook(BytesIO(workbook_bytes), data_only=False)

    assert [ws.title for ws in workbook.worksheets if ws.sheet_state == "visible"] == [
        "Yearly Summary",
        "Monthly Attendance",
    ]
    assert workbook["_Monthly Source"].sheet_state == "hidden"

    summary_rows = list(workbook["Yearly Summary"].iter_rows(min_row=4, values_only=True))
    may_row = next(row for row in summary_rows if row[0] == "May 2026" and row[1] == "Yearly User")

    assert may_row[3] == 1
    assert may_row[7] == 1
    assert may_row[8] == 1
    assert may_row[9] == 2
    assert may_row[10] == 7.69

    monthly = workbook["Monthly Attendance"]
    assert monthly["B2"].value == "2026-01"
    assert monthly["A4"].value.startswith("=FILTER(")
    assert monthly.data_validations.count == 1


def test_user_authentication_uses_password_and_keeps_hash_hidden(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    user_id = service.add_user(
        "Secure Observer",
        "observer",
        "9876543214",
        password="secret-pass",
        designation="Reviewer",
    )

    assert service.authenticate_user(user_id, "wrong", "observer") is None

    auth = service.authenticate_user(user_id, "secret-pass", "observer")
    assert auth["name"] == "Secure Observer"
    assert auth["mobile"] == "9876543214"

    users = service.list_users(role="observer")
    assert "password_hash" not in users.columns
    assert users.iloc[0]["has_password"]


def test_update_observer_profile_can_reset_password(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    user_id = service.add_user("Observer User", "observer", "9876543215", password="old-pass")

    service.update_user_profile(
        user_id=user_id,
        name="Observer User",
        mobile="9876543215",
        role="observer",
        password="new-pass",
    )

    assert service.authenticate_user(user_id, "old-pass", "observer") is None
    assert service.authenticate_user(user_id, "new-pass", "observer")["id"] == user_id


def test_outsource_user_uses_mobile_verification_without_password(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    user_id = service.add_user("Vendor User", "outsource", "9876543217", password="ignored")

    users = service.list_users(role="outsource")

    assert not users.iloc[0]["has_password"]
    assert service.authenticate_user(user_id, "ignored", "outsource") is None
    assert service.authenticate_outsource_user(user_id, "9876543217")["name"] == "Vendor User"


def test_existing_old_user_table_is_migrated(tmp_path):
    db_path = tmp_path / "attendance.sqlite"
    with sqlite3.connect(db_path) as conn:
        conn.execute(
            """
            CREATE TABLE users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                normalized_name TEXT NOT NULL,
                role TEXT NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL,
                created_by TEXT,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            INSERT INTO users (
                name, normalized_name, role, active, created_at, created_by, updated_at
            )
            VALUES ('Old User', 'old user', 'outsource', 1, '2026-05-01', 'Admin', '2026-05-01')
            """
        )

    service = AttendanceService(db_path)
    service.update_user_profile(
        user_id=1,
        name="Old User",
        mobile="9876543216",
        role="outsource",
    )

    users = service.list_users(role="outsource")

    assert service.authenticate_outsource_user(1, "9876543216")["name"] == "Old User"
    assert "joined_date" in users.columns


def test_notice_pending_is_notice_only_and_independent_of_attendance(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    notice_id = service.add_user(
        "Notice Employee",
        "outsource",
        "9000000001",
        department="Notice",
    )
    calling_id = service.add_user(
        "Calling Employee",
        "outsource",
        "9000000002",
        department="Calling",
    )

    report_ids = _submit_notice_acks(
        service,
        notice_id,
        3,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=100,
        remarks="Notice acknowledgement remains pending.",
        pc_name="HELPLINE 1",
    )

    reports = service.list_pending_notice_submissions(outsource_user_id=notice_id)
    assert set(reports["id"].tolist()) == set(report_ids)
    assert reports["pending_count"].tolist() == [1, 1, 1]
    assert set(reports["acknowledgement_number"].tolist()) == {
        "00000000000100",
        "00000000000101",
        "00000000000102",
    }
    assert reports.iloc[0]["pc_name"] == "HELPLINE 1"
    assert service.list_entries(outsource_user_id=notice_id).empty

    with pytest.raises(ValueError, match="only to active Notice employees"):
        service.submit_pending_notice(
            calling_id,
            acknowledgement_number="00000000000200",
            remarks="Should be blocked.",
            pc_name="HELPLINE 2",
            submitted_at=datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        )

    with pytest.raises(ValueError, match="Remarks are required"):
        service.submit_pending_notice(
            notice_id,
            acknowledgement_number="00000000000201",
            remarks="",
            pc_name="HELPLINE 1",
            submitted_at=datetime(2026, 8, 25, 20, 0, tzinfo=IST),
        )

    with pytest.raises(ValueError, match="exactly 14 digits"):
        service.submit_pending_notice(
            notice_id,
            acknowledgement_number="1234567890123",
            remarks="Invalid short ACK.",
            pc_name="HELPLINE 1",
            submitted_at=datetime(2026, 8, 25, 20, 0, tzinfo=IST),
        )

    with pytest.raises(ValueError, match="already been submitted"):
        service.submit_pending_notice(
            notice_id,
            acknowledgement_number="00000000000100",
            remarks="Duplicate ACK.",
            pc_name="HELPLINE 1",
            submitted_at=datetime(2026, 8, 25, 20, 0, tzinfo=IST),
        )

    with pytest.raises(ValueError, match="Helpline number from 1 to 16"):
        service.submit_pending_notice(
            notice_id,
            acknowledgement_number="00000000000202",
            remarks="Invalid Helpline.",
            pc_name="HELPLINE 17",
            submitted_at=datetime(2026, 8, 25, 20, 0, tzinfo=IST),
        )


def test_notice_submissions_use_the_dedicated_three_shift_schedule(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    notice_user = service.add_user(
        "Three Shift Notice User",
        "outsource",
        "9000000003",
        department="Notice",
    )
    submissions = [
        ("00000000000301", datetime(2026, 8, 26, 8, 0, tzinfo=IST)),
        ("00000000000302", datetime(2026, 8, 26, 14, 0, tzinfo=IST)),
        ("00000000000303", datetime(2026, 8, 26, 20, 0, tzinfo=IST)),
    ]
    for acknowledgement_number, submitted_at in submissions:
        service.submit_pending_notice(
            notice_user,
            acknowledgement_number=acknowledgement_number,
            remarks="Dedicated Notice shift test.",
            pc_name="HELPLINE 1",
            submitted_at=submitted_at,
        )

    reports = service.list_pending_notice_submissions(outsource_user_id=notice_user)
    shifts_by_ack = {
        row["acknowledgement_number"]: (row["shift_code"], row["shift_name"])
        for row in reports.to_dict("records")
    }
    assert shifts_by_ack == {
        "00000000000301": ("M", "Morning"),
        "00000000000302": ("E", "Evening"),
        "00000000000303": ("N", "Night"),
    }
    assert set(reports["shift_code"].tolist()) == {"M", "E", "N"}
    assert set(reports["shift_name"].tolist()) == {"Morning", "Evening", "Night"}


def test_legacy_notice_shifts_are_migrated_without_general_or_other(tmp_path):
    database_path = tmp_path / "attendance.sqlite"
    service = AttendanceService(database_path)
    notice_user = service.add_user(
        "Legacy Notice User",
        "outsource",
        "9000000004",
        department="Notice",
    )
    legacy_rows = [
        ("00000000000401", "M", "Morning", "2026-08-26T07:59:00+05:30"),
        ("00000000000402", "E", "Evening", "2026-08-26T13:59:00+05:30"),
        ("00000000000403", "N", "Night", "2026-08-26T19:59:00+05:30"),
        ("00000000000404", "O", "Other", "2026-08-26T20:00:00+05:30"),
    ]
    with service._connect() as conn:
        conn.executemany(
            """
            INSERT INTO pending_notice_submissions (
                outsource_user_id, outsource_name, pc_name, submission_date,
                shift_code, shift_name, shift_scheme, acknowledgement_number,
                pending_count, remarks, created_at
            )
            VALUES (?, ?, 'HELPLINE 1', '2026-08-26', ?, ?, 'legacy', ?, 1, ?, ?)
            """,
            [
                (
                    notice_user,
                    "Legacy Notice User",
                    shift_code,
                    shift_name,
                    acknowledgement_number,
                    "Legacy shift migration test.",
                    created_at,
                )
                for acknowledgement_number, shift_code, shift_name, created_at in legacy_rows
            ],
        )

    migrated_service = AttendanceService(database_path)
    reports = migrated_service.list_pending_notice_submissions(
        outsource_user_id=notice_user
    )
    shifts_by_ack = {
        row["acknowledgement_number"]: (row["shift_code"], row["shift_name"])
        for row in reports.to_dict("records")
    }
    assert shifts_by_ack == {
        "00000000000401": ("N", "Night"),
        "00000000000402": ("M", "Morning"),
        "00000000000403": ("E", "Evening"),
        "00000000000404": ("N", "Night"),
    }
    assert "General" not in set(reports["shift_name"].tolist())
    assert "Other" not in set(reports["shift_name"].tolist())


def test_notice_pending_carries_7_into_next_days_43_for_total_50(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    employees = [
        service.add_user(
            f"Notice {index}",
            "outsource",
            f"90000001{index:02d}",
            department="Notice",
        )
        for index in range(1, 6)
    ]
    reporter_id = employees[0]
    _submit_notice_acks(
        service,
        reporter_id,
        32,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=1000,
        remarks="End-of-shift ACK.",
    )
    first_batch = service.auto_assign_pending_notice(
        employees,
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
    )

    assert first_batch["total"] == 32
    assert sorted(first_batch["allocations"].values()) == [6, 6, 6, 7, 7]

    assigned = service.list_pending_notice_assignments(
        status_filter="assigned",
        assignment_date="2026-08-24",
    )
    assert len(assigned) == 32
    for assignment_id in assigned.head(25)["id"].tolist():
        service.update_pending_notice_assignment(
            int(assignment_id),
            status="completed",
            actor_role="admin",
            actor_name="Admin",
        )
    for assignment_id in assigned.tail(7)["id"].tolist():
        service.update_pending_notice_assignment(
            int(assignment_id),
            status="pending",
            actor_role="admin",
            actor_name="Admin",
            remarks="Leave pending for the next shift.",
        )

    _submit_notice_acks(
        service,
        reporter_id,
        43,
        datetime(2026, 8, 25, 20, 0, tzinfo=IST),
        start=2000,
        remarks="Next day's new pending ACK.",
    )
    metrics = service.get_pending_notice_metrics("2026-08-25")

    assert metrics["new_pending"] == 43
    assert metrics["carry_forward"] == 7
    assert metrics["ready_to_assign"] == 50
    assert metrics["completed"] == 25

    second_batch = service.auto_assign_pending_notice(
        employees,
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-25",
    )
    assert second_batch["total"] == 50
    assert second_batch["new_pending"] == 43
    assert second_batch["carry_forward"] == 7
    assert sorted(second_batch["allocations"].values()) == [10, 10, 10, 10, 10]


def test_pending_as_is_is_immediately_ready_for_same_day_reassignment(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    first_notice = service.add_user(
        "First Notice",
        "outsource",
        "9000000151",
        department="Notice",
    )
    second_notice = service.add_user(
        "Second Notice",
        "outsource",
        "9000000152",
        department="Notice",
    )
    _submit_notice_acks(
        service,
        first_notice,
        1,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=2500,
        remarks="Needs another employee.",
    )
    service.auto_assign_pending_notice(
        [first_notice],
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
    )
    first_assignment = service.list_pending_notice_assignments(
        status_filter="assigned",
        assignment_date="2026-08-24",
    ).iloc[0]

    service.update_pending_notice_assignment(
        int(first_assignment["id"]),
        status="pending",
        actor_role="outsource",
        actor_name="First Notice",
        remarks="Pending As Is for immediate reassignment.",
        employee_user_id=first_notice,
    )

    metrics = service.get_pending_notice_metrics("2026-08-24")
    assert metrics["new_pending"] == 0
    assert metrics["carry_forward"] == 1
    assert metrics["ready_to_assign"] == 1
    assert metrics["assigned_today"] == 0

    second_batch = service.auto_assign_pending_notice(
        [second_notice],
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
    )
    assert second_batch["total"] == 1
    assert second_batch["new_pending"] == 0
    assert second_batch["carry_forward"] == 1
    current = service.list_pending_notice_assignments(status_filter="assigned")
    assert current["assignee_user_id"].tolist() == [second_notice]


def test_outstanding_notice_list_excludes_completed_and_closed(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    notice_user = service.add_user(
        "Pending Review User",
        "outsource",
        "9000000153",
        department="Notice",
    )
    _submit_notice_acks(
        service,
        notice_user,
        3,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=2600,
        pc_name="HELPLINE 6",
        remarks="Pending review ACK.",
    )
    service.auto_assign_pending_notice(
        [notice_user],
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
    )
    assignments = service.list_pending_notice_assignments(status_filter="assigned")
    service.update_pending_notice_assignment(
        int(assignments.iloc[0]["id"]),
        "completed",
        "outsource",
        "Pending Review User",
        employee_user_id=notice_user,
    )
    service.update_pending_notice_assignment(
        int(assignments.iloc[1]["id"]),
        "closed",
        "outsource",
        "Pending Review User",
        remarks="Closed after verification.",
        employee_user_id=notice_user,
    )

    outstanding = service.list_pending_notice_items(status_filter="outstanding")

    assert len(outstanding) == 1
    assert outstanding["status"].tolist() == ["assigned"]
    assert outstanding["source_pc_name"].tolist() == ["HELPLINE 6"]


def test_original_submitter_and_observer_can_finalize_submitted_notice_acks(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    original_submitter = service.add_user(
        "Original Submitter",
        "outsource",
        "9000000154",
        department="Notice",
    )
    another_employee = service.add_user(
        "Another Employee",
        "outsource",
        "9000000155",
        department="Notice",
    )
    assigned_employee = service.add_user(
        "Assigned Employee",
        "outsource",
        "9000000156",
        department="Notice",
    )
    submitted_at = datetime(2026, 8, 24, 20, 0, tzinfo=IST)
    _submit_notice_acks(
        service,
        original_submitter,
        2,
        submitted_at,
        start=2650,
        pc_name="HELPLINE 6",
        remarks="Original submitter resolution test.",
    )
    service.auto_assign_pending_notice(
        [assigned_employee],
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
    )
    assigned_items = service.list_pending_notice_items(status_filter="outstanding")

    with pytest.raises(ValueError, match="originally submitted"):
        service.resolve_submitted_pending_notice_item(
            item_id=int(assigned_items.iloc[0]["item_id"]),
            status="completed",
            actor_role="outsource",
            actor_name="Another Employee",
            employee_user_id=another_employee,
        )

    service.resolve_submitted_pending_notice_item(
        item_id=int(assigned_items.iloc[0]["item_id"]),
        status="completed",
        actor_role="outsource",
        actor_name="Original Submitter",
        employee_user_id=original_submitter,
    )
    service.resolve_submitted_pending_notice_item(
        item_id=int(assigned_items.iloc[1]["item_id"]),
        status="closed",
        actor_role="observer",
        actor_name="Notice Observer",
        remarks="Observer confirmed that no more action is needed.",
    )

    assert service.list_pending_notice_items(status_filter="outstanding").empty
    assert service.list_pending_notice_assignments(status_filter="assigned").empty
    assigned_history = service.list_pending_notice_assignments(
        status_filter="handled",
        current_only=False,
    )
    assert set(assigned_history["status"].tolist()) == {"completed", "closed"}
    assert set(assigned_history["action_by"].tolist()) == {
        "Original Submitter",
        "Notice Observer",
    }

    _submit_notice_acks(
        service,
        original_submitter,
        1,
        submitted_at,
        start=2652,
        pc_name="HELPLINE 6",
        remarks="Resolve this before it is assigned.",
    )
    unassigned_item = service.list_pending_notice_items(
        status_filter="outstanding"
    ).iloc[0]
    with pytest.raises(ValueError, match="Remarks are required"):
        service.resolve_submitted_pending_notice_item(
            item_id=int(unassigned_item["item_id"]),
            status="closed",
            actor_role="outsource",
            actor_name="Original Submitter",
            employee_user_id=original_submitter,
        )
    service.resolve_submitted_pending_notice_item(
        item_id=int(unassigned_item["item_id"]),
        status="completed",
        actor_role="outsource",
        actor_name="Original Submitter",
        employee_user_id=original_submitter,
    )

    all_items = service.list_pending_notice_items(status_filter="all")
    assert set(all_items["status"].tolist()) == {"completed", "closed"}
    assert service.list_pending_notice_items(status_filter="outstanding").empty
    metrics = service.get_pending_notice_metrics("2026-08-24")
    assert metrics["ready_to_assign"] == 0
    assert metrics["assigned_today"] == 0
    assert metrics["outstanding"] == 0
    assert metrics["completed"] == 2
    assert metrics["closed"] == 1


def test_observer_has_manual_notice_assignment_and_status_rights(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    first_notice = service.add_user(
        "First Notice",
        "outsource",
        "9000000161",
        department="Notice",
    )
    second_notice = service.add_user(
        "Second Notice",
        "outsource",
        "9000000162",
        department="Notice",
    )
    _submit_notice_acks(
        service,
        first_notice,
        1,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=2600,
        remarks="Observer control test.",
    )
    service.auto_assign_pending_notice(
        [first_notice],
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
    )
    original = service.list_pending_notice_assignments(status_filter="assigned").iloc[0]

    reassigned_id = service.admin_assign_pending_notice_item(
        int(original["item_id"]),
        second_notice,
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
        actor_role="observer",
    )
    reassigned = service.list_pending_notice_assignments(status_filter="assigned").iloc[0]
    assert int(reassigned["id"]) == reassigned_id
    assert int(reassigned["assignee_user_id"]) == second_notice
    assert reassigned["assigned_by_role"] == "observer"

    service.update_pending_notice_assignment(
        reassigned_id,
        status="closed",
        actor_role="observer",
        actor_name="Notice Observer",
        remarks="Closed by observer.",
    )
    handled = service.list_pending_notice_assignments(status_filter="handled")
    assert handled["status"].tolist() == ["closed"]


def test_observer_can_return_all_assigned_notice_acks_and_keep_history(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    first_notice = service.add_user(
        "First Queue Employee",
        "outsource",
        "9000000171",
        department="Notice",
    )
    second_notice = service.add_user(
        "Second Queue Employee",
        "outsource",
        "9000000172",
        department="Notice",
    )
    _submit_notice_acks(
        service,
        first_notice,
        3,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=2700,
        pc_name="HELPLINE 7",
        remarks="Bulk queue return test.",
    )
    service.auto_assign_pending_notice(
        [first_notice],
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
    )
    original = service.list_pending_notice_assignments(status_filter="assigned")
    original_ids = set(original["id"].astype(int).tolist())

    result = service.revert_all_assigned_pending_notice(
        actor_role="observer",
        actor_name="Notice Observer",
    )

    assert result["reverted"] == 3
    assert set(result["assignment_ids"]) == original_ids
    assert service.list_pending_notice_assignments(status_filter="assigned").empty
    returned = service.list_pending_notice_assignments(status_filter="pending")
    assert len(returned) == 3
    assert set(returned["assignee_user_id"].astype(int).tolist()) == {first_notice}
    assert returned["returned_to_queue_at"].notna().all()
    assert returned["returned_to_queue_by"].tolist() == ["Notice Observer"] * 3
    assert returned["remarks"].str.contains("Returned to ready queue").all()
    metrics = service.get_pending_notice_metrics("2026-08-24")
    assert metrics["ready_to_assign"] == 3
    assert metrics["carry_forward"] == 3

    with pytest.raises(ValueError, match="Only an observer or admin"):
        service.revert_all_assigned_pending_notice(
            actor_role="outsource",
            actor_name="First Queue Employee",
        )

    service.auto_assign_pending_notice(
        [second_notice],
        actor_role="admin",
        actor_name="Notice Admin",
        assignment_date="2026-08-24",
    )
    current = service.list_pending_notice_assignments(status_filter="assigned")
    assert len(current) == 3
    assert set(current["assignee_user_id"].astype(int).tolist()) == {second_notice}
    history = service.list_pending_notice_assignments(
        status_filter="all",
        current_only=False,
    )
    prior_history = history[history["id"].astype(int).isin(original_ids)]
    assert set(prior_history["status"].tolist()) == {"superseded"}
    assert prior_history["returned_to_queue_at"].notna().all()
    assert prior_history["returned_to_queue_by"].tolist() == ["Notice Observer"] * 3
    assert set(prior_history["action_status"].tolist()) == {"returned_to_queue"}
    assert prior_history["action_at"].notna().all()
    assert prior_history["superseded_at"].notna().all()


def test_pending_action_time_is_preserved_after_reassignment(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    first_notice = service.add_user(
        "First Flow Employee", "outsource", "9000000181", department="Notice"
    )
    second_notice = service.add_user(
        "Second Flow Employee", "outsource", "9000000182", department="Notice"
    )
    _submit_notice_acks(
        service,
        first_notice,
        1,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=2800,
        remarks="Full flow preservation test.",
    )
    service.auto_assign_pending_notice(
        [first_notice], "observer", "Notice Observer", "2026-08-24"
    )
    first_assignment = service.list_pending_notice_assignments(
        status_filter="assigned"
    ).iloc[0]
    service.update_pending_notice_assignment(
        int(first_assignment["id"]),
        "pending",
        "outsource",
        "First Flow Employee",
        remarks="Pending As Is before handoff.",
        employee_user_id=first_notice,
    )
    pending_record = service.list_pending_notice_assignments(
        status_filter="pending"
    ).iloc[0]
    original_action_at = pending_record["action_at"]

    service.auto_assign_pending_notice(
        [second_notice], "observer", "Notice Observer", "2026-08-24"
    )
    history = service.list_pending_notice_assignments(
        status_filter="all", current_only=False
    )
    original = history[history["id"] == int(first_assignment["id"])].iloc[0]

    assert original["status"] == "superseded"
    assert original["action_status"] == "pending"
    assert original["action_at"] == original_action_at
    assert original["action_by"] == "First Flow Employee"
    assert original["superseded_at"]
    assert original["superseded_by"] == "Notice Observer"

    with service._connect() as conn:
        conn.execute(
            """
            UPDATE pending_notice_assignments
            SET action_status = NULL, action_at = NULL, action_by = NULL
            WHERE id = ?
            """,
            (int(first_assignment["id"]),),
        )
    migrated_service = AttendanceService(service.db_path)
    migrated_history = migrated_service.list_pending_notice_assignments(
        status_filter="all", current_only=False
    )
    migrated_original = migrated_history[
        migrated_history["id"] == int(first_assignment["id"])
    ].iloc[0]
    assert migrated_original["action_status"] == "pending"
    assert migrated_original["action_at"] == original_action_at
    assert migrated_original["action_by"] == "First Flow Employee"


def test_notice_flow_excel_contains_complete_filtered_journey(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    first_notice = service.add_user(
        "Excel First Employee", "outsource", "9000000191", department="Notice"
    )
    second_notice = service.add_user(
        "Excel Second Employee", "outsource", "9000000192", department="Notice"
    )
    first_report = _submit_notice_acks(
        service,
        first_notice,
        1,
        datetime(2026, 8, 1, 20, 0, tzinfo=IST),
        start=2900,
        pc_name="HELPLINE 8",
        remarks="Included flow ACK.",
    )[0]
    service.auto_assign_pending_notice(
        [first_notice], "observer", "Notice Observer", "2026-08-01"
    )
    first_assignment = service.list_pending_notice_assignments(
        status_filter="assigned"
    ).iloc[0]
    service.revert_all_assigned_pending_notice("observer", "Notice Observer")
    service.auto_assign_pending_notice(
        [second_notice], "observer", "Notice Observer", "2026-08-01"
    )
    second_assignment = service.list_pending_notice_assignments(
        status_filter="assigned"
    ).iloc[0]
    service.update_pending_notice_assignment(
        int(second_assignment["id"]),
        "completed",
        "outsource",
        "Excel Second Employee",
        employee_user_id=second_notice,
    )
    with service._connect() as conn:
        conn.execute(
            """
            UPDATE pending_notice_assignments
            SET created_at = '2026-08-01T09:00:00+05:30',
                action_at = '2026-08-01T10:30:00+05:30',
                returned_to_queue_at = '2026-08-01T10:30:00+05:30',
                superseded_at = '2026-08-01T11:00:00+05:30'
            WHERE id = ?
            """,
            (int(first_assignment["id"]),),
        )
        conn.execute(
            """
            UPDATE pending_notice_assignments
            SET created_at = '2026-08-01T11:00:00+05:30',
                action_at = '2026-08-01T12:00:00+05:30',
                status_updated_at = '2026-08-01T12:00:00+05:30'
            WHERE id = ?
            """,
            (int(second_assignment["id"]),),
        )

    excluded_report = _submit_notice_acks(
        service,
        first_notice,
        1,
        datetime(2026, 8, 5, 20, 0, tzinfo=IST),
        start=2901,
        pc_name="HELPLINE 9",
        remarks="Excluded flow ACK.",
    )[0]
    service.auto_assign_pending_notice(
        [first_notice], "observer", "Notice Observer", "2026-08-05"
    )

    workbook_bytes = service.export_pending_notice_flow_workbook(
        "2026-08-01", "2026-08-04"
    )
    workbook = load_workbook(BytesIO(workbook_bytes), data_only=False)

    assert workbook.sheetnames == ["Overview", "ACK Register", "Assignment Flow"]
    register = workbook["ACK Register"]
    flow = workbook["Assignment Flow"]
    assert register.max_row == 2
    assert register["A2"].value == f"{2900:014d}"
    assert register["H2"].value == "Completed"
    assert register["J2"].value == 2
    assert register["M2"].value == 150
    assert "Excel First Employee" in register["O2"].value
    assert "Excel Second Employee" in register["O2"].value
    assert flow.max_row == 3
    assert [flow["B2"].value, flow["B3"].value] == [1, 2]
    assert flow["H2"].value == "Returned to Queue -> Reassigned"
    assert flow["H3"].value == "Completed"
    assert [flow["P2"].value, flow["P3"].value] == [90, 60]
    assert [flow["Y2"].value, flow["Y3"].value] == ["Yes", "Yes"]
    assert workbook["Overview"]["A5"].data_type == "f"
    assert first_report != excluded_report


def test_notice_auto_assignment_keeps_submitter_batches_together_when_possible(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    reporters = [
        service.add_user(
            f"Submitting Employee {index}",
            "outsource",
            f"9100001{index:03d}",
            department="Notice",
        )
        for index in range(1, 5)
    ]
    receivers = [
        service.add_user(
            f"Receiving Employee {index}",
            "outsource",
            f"9200001{index:03d}",
            department="Notice",
        )
        for index in range(1, 7)
    ]
    submitted_counts = [5, 6, 8, 5]
    for index, (reporter_id, submitted_count) in enumerate(
        zip(reporters, submitted_counts),
        start=1,
    ):
        _submit_notice_acks(
            service,
            reporter_id,
            submitted_count,
            datetime(2026, 8, 24, 20, 0, tzinfo=IST),
            start=6000 + index * 100,
            pc_name=f"HELPLINE {index}",
            remarks=f"Batch submitted by employee {index}.",
        )

    result = service.auto_assign_pending_notice(
        receivers,
        actor_role="observer",
        actor_name="Notice Observer",
        assignment_date="2026-08-24",
    )
    assignments = service.list_pending_notice_assignments(
        status_filter="assigned",
        assignment_date="2026-08-24",
    )

    assert sorted(result["allocations"].values()) == [4, 4, 4, 4, 4, 4]
    assert sorted(assignments.groupby("assignee_user_id").size().tolist()) == [4] * 6
    assert sorted(assignments.groupby("submitted_by_user_id").size().tolist()) == [5, 5, 6, 8]
    submitter_counts_per_receiver = assignments.groupby("assignee_user_id")[
        "submitted_by_user_id"
    ].nunique()
    assert sorted(submitter_counts_per_receiver.tolist()) == [1, 1, 1, 1, 1, 3]
    assert set(assignments["submitted_by_name"].tolist()) == {
        f"Submitting Employee {index}" for index in range(1, 5)
    }


def test_notice_pending_remainder_goes_to_lowest_historical_totals(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    employees = [
        service.add_user(
            name,
            "outsource",
            mobile,
            department="Notice",
        )
        for name, mobile in [
            ("High Total", "9000000201"),
            ("Middle Total", "9000000202"),
            ("Low Total", "9000000203"),
        ]
    ]
    _submit_notice_acks(
        service,
        employees[0],
        9,
        datetime(2026, 8, 23, 20, 0, tzinfo=IST),
        start=3000,
        pc_name="HELPLINE 3",
        remarks="Historical ACK.",
    )
    service.auto_assign_pending_notice(
        employees,
        actor_role="observer",
        actor_name="Observer",
        assignment_date="2026-08-23",
    )
    prior = service.list_pending_notice_assignments(
        assignment_date="2026-08-23",
        status_filter="assigned",
    )
    by_employee = {
        user_id: frame for user_id, frame in prior.groupby("assignee_user_id")
    }
    completion_targets = {
        employees[0]: 3,
        employees[1]: 2,
        employees[2]: 1,
    }
    for user_id, frame in by_employee.items():
        completed_count = completion_targets[int(user_id)]
        for assignment_id in frame.head(completed_count)["id"].tolist():
            service.update_pending_notice_assignment(
                int(assignment_id), "completed", "admin", "Admin"
            )
        for assignment_id in frame.tail(len(frame) - completed_count)["id"].tolist():
            service.update_pending_notice_assignment(
                int(assignment_id),
                "closed",
                "admin",
                "Admin",
                remarks="Closed during historical setup.",
            )

    # Make handled totals 3, 2, and 1 by changing the setup-only closed rows
    # back to superseded history and making their work items unavailable to carry.
    with service._connect() as conn:
        for user_id, handled_target in completion_targets.items():
            rows = conn.execute(
                """
                SELECT id, item_id FROM pending_notice_assignments
                WHERE assignee_user_id = ? AND status = 'closed'
                ORDER BY id
                """,
                (user_id,),
            ).fetchall()
            for row in rows:
                conn.execute(
                    "UPDATE pending_notice_assignments SET status = 'superseded' WHERE id = ?",
                    (row["id"],),
                )
                conn.execute(
                    "UPDATE pending_notice_items SET status = 'completed' WHERE id = ?",
                    (row["item_id"],),
                )

    _submit_notice_acks(
        service,
        employees[0],
        8,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=4000,
        pc_name="HELPLINE 4",
        remarks="New ACK for fairness check.",
    )
    result = service.auto_assign_pending_notice(
        employees,
        actor_role="observer",
        actor_name="Observer",
        assignment_date="2026-08-24",
    )

    assert result["allocations"] == {
        "Low Total": 3,
        "Middle Total": 3,
        "High Total": 2,
    }


def test_notice_assignment_status_remarks_and_admin_manual_reassignment(tmp_path):
    service = AttendanceService(tmp_path / "attendance.sqlite")
    first_notice = service.add_user(
        "First Notice",
        "outsource",
        "9000000301",
        department="Notice",
    )
    second_notice = service.add_user(
        "Second Notice",
        "outsource",
        "9000000302",
        department="Notice",
    )
    calling = service.add_user(
        "Calling Only",
        "outsource",
        "9000000303",
        department="Calling",
    )
    _submit_notice_acks(
        service,
        first_notice,
        2,
        datetime(2026, 8, 24, 20, 0, tzinfo=IST),
        start=5000,
        pc_name="HELPLINE 5",
        remarks="Pending ACK.",
    )
    service.auto_assign_pending_notice(
        [first_notice],
        actor_role="observer",
        actor_name="Observer",
        assignment_date="2026-08-24",
    )
    assignments = service.list_pending_notice_assignments(status_filter="assigned")

    with pytest.raises(ValueError, match="Remarks are required"):
        service.update_pending_notice_assignment(
            int(assignments.iloc[0]["id"]),
            "closed",
            "outsource",
            "First Notice",
            employee_user_id=first_notice,
        )

    service.update_pending_notice_assignment(
        int(assignments.iloc[0]["id"]),
        "closed",
        "outsource",
        "First Notice",
        remarks="Notice cannot be processed.",
        employee_user_id=first_notice,
    )
    item_id = int(assignments.iloc[1]["item_id"])
    new_assignment = service.admin_assign_pending_notice_item(
        item_id,
        second_notice,
        actor_name="Admin",
        assignment_date="2026-08-24",
    )
    current = service.list_pending_notice_assignments(status_filter="assigned")

    assert current["id"].tolist() == [new_assignment]
    assert current.iloc[0]["assignee_user_id"] == second_notice
    with pytest.raises(ValueError, match="active Notice employee"):
        service.admin_assign_pending_notice_item(
            item_id,
            calling,
            actor_name="Admin",
            assignment_date="2026-08-24",
        )


def test_old_pending_count_schema_migrates_to_multiple_unique_ack_numbers(tmp_path):
    db_path = tmp_path / "attendance.sqlite"
    with sqlite3.connect(db_path) as conn:
        conn.executescript(
            """
            CREATE TABLE pending_notice_submissions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                outsource_user_id INTEGER NOT NULL,
                outsource_name TEXT NOT NULL,
                pc_name TEXT NOT NULL,
                submission_date TEXT NOT NULL,
                shift_code TEXT NOT NULL,
                shift_name TEXT NOT NULL,
                pending_count INTEGER NOT NULL CHECK (pending_count >= 0),
                remarks TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            CREATE UNIQUE INDEX idx_pending_notice_submission_once
            ON pending_notice_submissions(outsource_user_id, submission_date, shift_code);
            """
        )

    service = AttendanceService(db_path)
    user_id = service.add_user(
        "Migrated Notice",
        "outsource",
        "9000000401",
        department="Notice",
    )
    submitted_at = datetime(2026, 8, 24, 20, 0, tzinfo=IST)
    first_id = service.submit_pending_notice(
        user_id,
        acknowledgement_number="11111111111111",
        remarks="First migrated ACK.",
        pc_name="HELPLINE 6",
        submitted_at=submitted_at,
    )
    second_id = service.submit_pending_notice(
        user_id,
        acknowledgement_number="22222222222222",
        remarks="Second migrated ACK in the same shift.",
        pc_name="HELPLINE 6",
        submitted_at=submitted_at,
    )

    reports = service.list_pending_notice_submissions(outsource_user_id=user_id)
    assert set(reports["id"].tolist()) == {first_id, second_id}
    with service._connect() as conn:
        columns = {
            row["name"] for row in conn.execute(
                "PRAGMA table_info(pending_notice_submissions)"
            ).fetchall()
        }
        indexes = {
            row["name"] for row in conn.execute(
                "PRAGMA index_list(pending_notice_submissions)"
            ).fetchall()
        }
    assert "acknowledgement_number" in columns
    assert "idx_pending_notice_submission_once" not in indexes
    assert "idx_pending_notice_acknowledgement_number" in indexes
