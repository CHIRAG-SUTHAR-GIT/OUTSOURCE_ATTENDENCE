"""Independent Notice Pending workflow using the shared attendance user database."""

from __future__ import annotations

from datetime import date
from html import escape
from typing import Any

import pandas as pd
import streamlit as st

from src.outsource_attendance import (
    ADMIN_PASSWORD_ENV_VAR,
    HELPLINE_OPTIONS,
    AttendanceService,
    _auth_key,
    _clean_department,
    _clean_name,
    _is_notice_department,
    _render_auth_status,
    classify_shift,
    get_attendance_service,
    now_ist,
    verify_password,
)


NOTICE_ROLES = ["Employee", "Observer", "Admin"]
NOTICE_ROLE_LABELS = {
    "Employee": "Employee — Submit & complete ACKs",
    "Observer": "Observer — Review & distribute",
    "Admin": "Admin — Full control",
}
STATUS_LABELS = {
    "assigned": "Assigned",
    "pending": "Pending As Is",
    "completed": "Completed",
    "closed": "Closed",
    "unassigned": "Unassigned",
    "superseded": "Reassigned",
}


def _render_notice_theme() -> None:
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&display=swap');

        .stApp {
            background: linear-gradient(180deg, #f4f7fb 0%, #ffffff 34rem);
        }
        .stApp [data-testid="stMainBlockContainer"] {
            max-width: 1480px;
            padding-top: 1.25rem;
        }
        .stApp [data-testid="stMainBlockContainer"] p,
        .stApp [data-testid="stMainBlockContainer"] label,
        .stApp [data-testid="stMainBlockContainer"] input,
        .stApp [data-testid="stMainBlockContainer"] textarea,
        .stApp [data-testid="stMainBlockContainer"] button,
        .stApp [data-testid="stMainBlockContainer"] [data-baseweb="select"] * {
            font-family: 'DM Sans', Arial, sans-serif !important;
        }
        .stApp h1::after { display: none !important; }
        .notice-hero {
            padding: 1.55rem 1.7rem;
            border-radius: 18px;
            color: #ffffff;
            background: linear-gradient(120deg, #102a56 0%, #175cd3 58%, #0f9f8f 100%);
            box-shadow: 0 18px 42px rgba(23, 92, 211, 0.18);
            margin-bottom: 1rem;
        }
        .notice-kicker {
            font: 700 0.72rem/1.2 'DM Sans', Arial, sans-serif;
            letter-spacing: 0.13em;
            text-transform: uppercase;
            color: #b9d6ff;
            margin-bottom: 0.45rem;
        }
        .notice-hero h1 {
            font: 700 clamp(1.65rem, 3vw, 2.45rem)/1.1 'DM Sans', Arial, sans-serif !important;
            color: #ffffff !important;
            margin: 0;
            padding: 0;
        }
        .notice-hero p {
            color: #e7f0ff !important;
            max-width: 850px;
            margin: 0.65rem 0 0;
            font-size: 0.98rem;
        }
        .notice-userbar {
            display: flex;
            flex-wrap: wrap;
            gap: 0.55rem;
            align-items: center;
            margin: 0.2rem 0 1rem;
        }
        .notice-chip {
            display: inline-flex;
            align-items: center;
            min-height: 32px;
            padding: 0.35rem 0.7rem;
            border: 1px solid #d7e2f2;
            border-radius: 999px;
            background: #ffffff;
            color: #29415f;
            font: 600 0.82rem/1 'DM Sans', Arial, sans-serif;
        }
        .notice-flow {
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 0.75rem;
            margin: 0.8rem 0 1.1rem;
        }
        .notice-step {
            display: grid;
            grid-template-columns: 36px 1fr;
            gap: 0.65rem;
            align-items: start;
            padding: 0.85rem;
            border: 1px solid #dce5f2;
            border-radius: 13px;
            background: #ffffff;
            box-shadow: 0 8px 24px rgba(32, 59, 96, 0.06);
        }
        .notice-step-number {
            display: grid;
            place-items: center;
            width: 36px;
            height: 36px;
            border-radius: 10px;
            background: #e8f1ff;
            color: #175cd3;
            font: 700 0.9rem/1 'DM Sans', Arial, sans-serif;
        }
        .notice-step strong {
            display: block;
            color: #152f50;
            font: 700 0.9rem/1.2 'DM Sans', Arial, sans-serif;
            margin: 0.1rem 0 0.25rem;
        }
        .notice-step span {
            color: #62748b;
            font: 400 0.8rem/1.35 'DM Sans', Arial, sans-serif;
        }
        .notice-heading { margin: 0.3rem 0 0.8rem; }
        .notice-heading small {
            color: #175cd3;
            font: 700 0.7rem/1 'DM Sans', Arial, sans-serif;
            letter-spacing: 0.1em;
            text-transform: uppercase;
        }
        .notice-heading h2 {
            color: #152f50;
            font: 700 1.35rem/1.2 'DM Sans', Arial, sans-serif !important;
            margin: 0.25rem 0;
        }
        .notice-heading p {
            color: #6a7b91 !important;
            font-size: 0.9rem;
            margin: 0;
        }
        .stApp div[data-testid="stForm"] {
            border: 1px solid #dce5f2 !important;
            border-top: 1px solid #dce5f2 !important;
            border-radius: 15px !important;
            background: #ffffff !important;
            box-shadow: 0 12px 32px rgba(32, 59, 96, 0.07) !important;
        }
        .stApp div[data-testid="stMetric"] {
            border: 1px solid #dce5f2 !important;
            border-top: 1px solid #dce5f2 !important;
            border-radius: 13px !important;
            box-shadow: 0 8px 22px rgba(32, 59, 96, 0.055) !important;
        }
        .stApp .stButton > button,
        .stApp div[data-testid="stFormSubmitButton"] > button {
            border-color: #175cd3 !important;
            background: #175cd3 !important;
            color: #ffffff !important;
            border-radius: 10px !important;
            box-shadow: none !important;
        }
        .stApp .stButton > button:hover,
        .stApp div[data-testid="stFormSubmitButton"] > button:hover {
            border-color: #102a56 !important;
            background: #102a56 !important;
        }
        .stApp [data-testid="stTabs"] button {
            font-family: 'DM Sans', Arial, sans-serif !important;
            color: #5c6f87;
            font-weight: 600;
        }
        .stApp [data-testid="stTabs"] button[aria-selected="true"] {
            color: #175cd3 !important;
            border-bottom-color: #175cd3 !important;
        }
        .stApp .stDataFrame {
            border: 1px solid #dce5f2 !important;
            border-radius: 13px !important;
            box-shadow: 0 8px 24px rgba(32, 59, 96, 0.05) !important;
        }
        .stApp .st-key-notice_pending_portal div[role="radiogroup"] {
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 0.65rem;
        }
        .stApp .st-key-notice_pending_portal div[role="radiogroup"] label {
            min-height: 50px;
            justify-content: center;
            border: 1px solid #cad8ea;
            border-radius: 11px;
            font-weight: 600;
        }
        @media (max-width: 780px) {
            .notice-flow { grid-template-columns: 1fr; }
            .stApp .st-key-notice_pending_portal div[role="radiogroup"] { grid-template-columns: 1fr; }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _notice_heading(kicker: str, title: str, description: str = "") -> None:
    st.markdown(
        f"""
        <div class="notice-heading">
            <small>{kicker}</small>
            <h2>{title}</h2>
            <p>{description}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def _notice_flow(steps: list[tuple[str, str]]) -> None:
    cards = "".join(
        f"""
        <div class="notice-step">
            <div class="notice-step-number">{index}</div>
            <div><strong>{title}</strong><span>{description}</span></div>
        </div>
        """
        for index, (title, description) in enumerate(steps, start=1)
    )
    st.markdown(f'<div class="notice-flow">{cards}</div>', unsafe_allow_html=True)


def _render_notice_table(
    display: pd.DataFrame | Any,
    empty_message: str,
    *,
    status_colors: bool = False,
) -> None:
    base_df = display.data if hasattr(display, "data") else display
    if isinstance(base_df, pd.DataFrame) and base_df.empty:
        st.info(empty_message)
        return
    rendered = _status_styler(display) if status_colors and isinstance(display, pd.DataFrame) else display
    st.dataframe(
        rendered,
        use_container_width=True,
        hide_index=True,
        column_config={
            "ACK Number": st.column_config.TextColumn("ACK Number", width="medium"),
            "Remarks": st.column_config.TextColumn("Remarks", width="large"),
            "Source Remarks": st.column_config.TextColumn("Source Remarks", width="large"),
            "Employee Remarks": st.column_config.TextColumn("Employee Remarks", width="large"),
        },
    )


def _assignment_ack_label(row: Any) -> str:
    acknowledgement_number = str(row.get("source_acknowledgement_number") or "").strip()
    if len(acknowledgement_number) == 14 and acknowledgement_number.isdigit():
        return acknowledgement_number
    return f"Legacy work #{int(row.get('item_id') or 0)}"


def _notice_auth_department(auth: dict[str, Any]) -> str:
    return _clean_department(auth.get("department") or auth.get("designation") or "")


def _require_notice_user_auth(
    service: AttendanceService,
    role: str,
) -> dict[str, Any] | None:
    session_key = _auth_key(role)
    auth = st.session_state.get(session_key)
    if auth:
        _render_auth_status(auth, role)
        if not _is_notice_department(_notice_auth_department(auth)):
            st.error("This page is restricted to Notice department users.")
            return None
        return auth

    users = service.list_users(role=role, active=True)
    if not users.empty:
        department = users["department"].fillna("").where(
            users["department"].fillna("").astype(str).str.strip().astype(bool),
            users["designation"].fillna(""),
        )
        users = users[department.map(_is_notice_department)].copy()
    if users.empty:
        st.warning(f"Ask admin to create an active Notice {role} account first.")
        return None

    role_title = "Employee" if role == "outsource" else "Observer"
    _notice_heading(
        "Secure access",
        f"Notice {role_title} sign in",
        "Only active Notice department accounts are shown here.",
    )
    user_options = {str(row["name"]): int(row["id"]) for _, row in users.iterrows()}
    with st.form(f"notice_pending_{role}_login"):
        selected_label = st.selectbox(
            f"Notice {role_title}",
            options=list(user_options.keys()),
            index=None,
            placeholder="Select your name",
        )
        if role == "outsource":
            credential = st.text_input("Registered mobile number")
            st.caption("Use the same mobile number saved in User Management.")
        else:
            credential = st.text_input("Observer password", type="password")
        submitted = st.form_submit_button("Continue to My Workspace", type="primary", use_container_width=True)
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
            if user and _is_notice_department(_notice_auth_department(user)):
                st.session_state[session_key] = user
                st.rerun()
            else:
                st.error("Incorrect login detail or this account is not in the Notice department.")
    return None


def _require_notice_admin_auth(service: AttendanceService) -> dict[str, Any] | None:
    session_key = _auth_key("admin")
    auth = st.session_state.get(session_key)
    if auth:
        _render_auth_status(auth, "admin")
        return auth

    _notice_heading(
        "Secure access",
        "Notice Admin sign in",
        "Admin access includes automatic distribution and manual reassignment.",
    )
    with st.form("notice_pending_admin_login"):
        admin_name = st.text_input("Admin name", value="Admin")
        password = st.text_input("Admin password", type="password")
        submitted = st.form_submit_button("Continue to Admin Workspace", type="primary", use_container_width=True)
        if submitted:
            if verify_password(password, service.get_admin_password_hash()):
                st.session_state[session_key] = {
                    "role": "admin",
                    "name": _clean_name(admin_name) or "Admin",
                }
                st.rerun()
            else:
                st.error("Incorrect admin password.")
    st.caption(f"Uses the shared admin password configured through {ADMIN_PASSWORD_ENV_VAR}.")
    return None


def _submission_display(reports: pd.DataFrame) -> pd.DataFrame:
    columns = [
        "ACK Number", "Remarks", "Helpline", "Date", "Shift",
        "Submitted By", "Submitted At",
    ]
    if reports.empty:
        return pd.DataFrame(columns=columns)
    display = reports.copy()
    display["ACK Number"] = display["acknowledgement_number"].fillna("").astype(str)
    legacy_mask = ~display["ACK Number"].str.fullmatch(r"\d{14}")
    display.loc[legacy_mask, "ACK Number"] = (
        "Legacy report #" + display.loc[legacy_mask, "id"].astype(int).astype(str)
    )
    display["Shift"] = display["shift_code"].astype(str) + " - " + display["shift_name"].astype(str)
    display = display.rename(
        columns={
            "id": "Report ID",
            "submission_date": "Date",
            "outsource_name": "Submitted By",
            "pc_name": "Helpline",
            "remarks": "Remarks",
            "created_at": "Submitted At",
        }
    )
    return display.reindex(columns=columns).fillna("")


def _assignment_display(assignments: pd.DataFrame) -> pd.DataFrame:
    columns = [
        "ACK Number", "Source Remarks", "Employee Remarks", "Status",
        "Assigned To", "Assigned Date", "Source Helpline", "Submitted By",
        "Source Date", "Source Shift", "Updated At", "Assigned By",
    ]
    if assignments.empty:
        return pd.DataFrame(columns=columns)
    display = assignments.copy()
    display["ACK Number"] = display["source_acknowledgement_number"].fillna("").astype(str)
    legacy_mask = ~display["ACK Number"].str.fullmatch(r"\d{14}")
    display.loc[legacy_mask, "ACK Number"] = (
        "Legacy work #" + display.loc[legacy_mask, "item_id"].fillna(0).astype(int).astype(str)
    )
    display["Source Shift"] = display["shift_code"].astype(str) + " - " + display["shift_name"].astype(str)
    display["status"] = display["status"].map(STATUS_LABELS).fillna(display["status"])
    display = display.rename(
        columns={
            "id": "Assignment ID",
            "assignment_date": "Assigned Date",
            "assignee_name": "Assigned To",
            "status": "Status",
            "submission_date": "Source Date",
            "submitted_by_name": "Submitted By",
            "source_pc_name": "Source Helpline",
            "source_remarks": "Source Remarks",
            "remarks": "Employee Remarks",
            "status_updated_at": "Updated At",
            "assigned_by": "Assigned By",
        }
    )
    return display.reindex(columns=columns).fillna("")


def _status_styler(display: pd.DataFrame) -> Any:
    if display.empty or "Status" not in display.columns:
        return display

    def color_row(row: pd.Series) -> list[str]:
        status = str(row.get("Status") or "")
        if status == "Completed":
            style = "background-color: #dcfce7; color: #166534;"
        elif status == "Closed":
            style = "background-color: #fee2e2; color: #991b1b;"
        elif status == "Pending As Is":
            style = "background-color: #fef3c7; color: #92400e;"
        else:
            style = ""
        return [style] * len(row)

    return display.style.apply(color_row, axis=1)


def _render_employee_dashboard(service: AttendanceService, auth: dict[str, Any]) -> None:
    employee_id = int(auth["id"])
    employee_name = str(auth["name"])
    current_time = now_ist()
    shift_code, shift_name = classify_shift(current_time)
    st.markdown(
        f"""
        <div class="notice-userbar">
            <span class="notice-chip">Employee: {escape(employee_name)}</span>
            <span class="notice-chip">{current_time.strftime('%d %b %Y, %H:%M IST')}</span>
            <span class="notice-chip">Current shift: {shift_code} - {shift_name}</span>
            <span class="notice-chip">Independent from attendance approval</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    _notice_flow(
        [
            ("Submit pending ACKs", "Choose one Helpline, then add every ACK with its remarks."),
            ("Complete assigned work", "Open My Work and update each ACK assigned to you."),
            ("Check your history", "Completed items are green; closed items are red."),
        ]
    )

    all_assignments = service.list_pending_notice_assignments(
        assignee_user_id=employee_id,
        status_filter="all",
        current_only=True,
    )
    assigned = all_assignments[all_assignments["status"] == "assigned"].copy()
    pending_as_is = all_assignments[all_assignments["status"] == "pending"].copy()
    completed = all_assignments[all_assignments["status"] == "completed"].copy()
    closed = all_assignments[all_assignments["status"] == "closed"].copy()
    metric_columns = st.columns(4)
    metric_columns[0].metric("Waiting for Me", len(assigned))
    metric_columns[1].metric("Carry Forward", len(pending_as_is))
    metric_columns[2].metric("Completed", len(completed))
    metric_columns[3].metric("Closed", len(closed))

    submit_tab, work_tab, history_tab = st.tabs(
        ["1  Submit ACKs", "2  My Work", "3  Completed History"]
    )
    with submit_tab:
        _notice_heading(
            "Quick entry",
            "Add pending ACKs",
            "Select the Helpline once. After saving, only ACK Number and Remarks reset.",
        )
        ack_input_key = f"notice_pending_ack_input_{employee_id}"
        remarks_input_key = f"notice_pending_remarks_input_{employee_id}"
        helpline_input_key = f"notice_pending_helpline_input_{employee_id}"
        clear_entry_key = f"notice_pending_clear_entry_{employee_id}"
        success_message_key = f"notice_pending_success_message_{employee_id}"
        session_count_key = f"notice_pending_session_count_{employee_id}"

        if st.session_state.pop(clear_entry_key, False):
            st.session_state[ack_input_key] = ""
            st.session_state[remarks_input_key] = ""
        success_message = st.session_state.pop(success_message_key, "")
        if success_message:
            st.success(success_message)

        with st.form("notice_employee_pending_submission"):
            form_col1, form_col2 = st.columns(2)
            with form_col1:
                helpline = st.selectbox(
                    "1. Select Helpline",
                    options=list(HELPLINE_OPTIONS),
                    index=None,
                    placeholder="Select Helpline 1 to 16",
                    format_func=str.title,
                    key=helpline_input_key,
                )
            with form_col2:
                acknowledgement_number = st.text_input(
                    "2. Enter 14-digit ACK Number",
                    max_chars=14,
                    placeholder="Example: 12345678901234",
                    help="Exactly 14 numbers; letters and duplicate ACKs are not accepted.",
                    key=ack_input_key,
                )
            remarks = st.text_area(
                "3. Add Remarks *",
                placeholder="Why is this ACK pending? Add the useful details here.",
                key=remarks_input_key,
            )
            submitted = st.form_submit_button(
                "Submit ACK & Add Next",
                type="primary",
                use_container_width=True,
            )
            if submitted:
                try:
                    service.submit_pending_notice(
                        outsource_user_id=employee_id,
                        acknowledgement_number=acknowledgement_number,
                        remarks=remarks,
                        pc_name=helpline,
                    )
                    submitted_count = int(st.session_state.get(session_count_key, 0)) + 1
                    st.session_state[session_count_key] = submitted_count
                    st.session_state[clear_entry_key] = True
                    st.session_state[success_message_key] = (
                        f"ACK {str(acknowledgement_number).strip()} saved under "
                        f"{str(helpline).title()}. "
                        "Enter the next ACK below; the Helpline is still selected."
                    )
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

        submitted_this_session = int(st.session_state.get(session_count_key, 0))
        if submitted_this_session:
            st.caption(f"Submitted in this session: {submitted_this_session} ACK(s)")

        _notice_heading(
            "Saved entries",
            "My recent ACK submissions",
            "ACK Number and its Remarks are kept together for quick checking.",
        )
        reports = service.list_pending_notice_submissions(
            outsource_user_id=employee_id,
            limit=100,
        )
        _render_notice_table(
            _submission_display(reports),
            "You have not submitted any pending ACK yet.",
        )

    with work_tab:
        _notice_heading(
            "Action required",
            "ACKs assigned to me",
            "Read the original remarks beside each ACK, then record the correct result.",
        )
        _render_notice_table(
            _assignment_display(assigned),
            "No assigned ACK is waiting for your update.",
        )
        if not assigned.empty:
            assignment_options = {
                (
                    f"ACK {_assignment_ack_label(row)} | Remarks: "
                    f"{str(row.get('source_remarks') or '')[:80]}"
                ): int(row["id"])
                for _, row in assigned.iterrows()
            }
            selected_assignment = st.selectbox(
                "Choose an ACK to update",
                options=list(assignment_options.keys()),
                key="notice_employee_selected_assignment",
            )
            selected_assignment_id = assignment_options[selected_assignment]
            selected_row = assigned[assigned["id"] == selected_assignment_id].iloc[0]
            ack_detail, remark_detail = st.columns([0.32, 0.68])
            with ack_detail:
                with st.container(border=True):
                    st.caption("ACK NUMBER")
                    st.code(_assignment_ack_label(selected_row), language=None)
            with remark_detail:
                with st.container(border=True):
                    st.caption("ORIGINAL REMARKS")
                    st.write(str(selected_row.get("source_remarks") or "No source remarks."))
            with st.form("notice_employee_status_update"):
                status_col, remarks_col = st.columns([0.35, 0.65])
                with status_col:
                    status_label = st.selectbox(
                        "Result",
                        options=["Completed", "Pending As Is", "Closed"],
                    )
                with remarks_col:
                    status_remarks = st.text_area(
                        "My Remarks",
                        placeholder="Required for Pending As Is and Closed; optional for Completed.",
                    )
                update_submitted = st.form_submit_button(
                    "Save ACK Result",
                    type="primary",
                    use_container_width=True,
                )
                if update_submitted:
                    status_value = {
                        "Completed": "completed",
                        "Pending As Is": "pending",
                        "Closed": "closed",
                    }[status_label]
                    try:
                        service.update_pending_notice_assignment(
                            assignment_id=selected_assignment_id,
                            status=status_value,
                            actor_role="outsource",
                            actor_name=employee_name,
                            remarks=status_remarks,
                            employee_user_id=employee_id,
                        )
                        st.success("Assigned item updated.")
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))

        if not pending_as_is.empty:
            _notice_heading(
                "Carry forward",
                "Still pending",
                "These ACKs will return to the next assignment queue.",
            )
            _render_notice_table(
                _assignment_display(pending_as_is),
                "No ACK is waiting for carry-forward.",
                status_colors=True,
            )

    with history_tab:
        handled = pd.concat([completed, closed], ignore_index=True)
        if not handled.empty:
            handled = handled.sort_values(
                by=["status_updated_at", "id"], ascending=[False, False]
            )
        _notice_heading(
            "Read-only history",
            "Completed and closed ACKs",
            "Completed rows are green. Closed rows are red. ACK Number stays beside the original remarks.",
        )
        _render_notice_table(
            _assignment_display(handled),
            "You have no completed or closed ACKs yet.",
            status_colors=True,
        )


def _submission_progress(
    service: AttendanceService,
    reports: pd.DataFrame,
) -> pd.DataFrame:
    totals = service.get_pending_employee_totals(active=True)
    columns = [
        "Notice Employee", "Submitted", "ACKs Submitted", "ACK Numbers",
        "Remarks", "Helpline", "Shift",
    ]
    if totals.empty:
        return pd.DataFrame(columns=columns)
    rows = []
    for _, employee in totals.iterrows():
        employee_reports = reports[
            reports["outsource_user_id"] == int(employee["outsource_user_id"])
        ] if not reports.empty else reports
        rows.append(
            {
                "Notice Employee": employee["outsource_name"],
                "Submitted": "Yes" if not employee_reports.empty else "No",
                "ACKs Submitted": (
                    int(employee_reports["pending_count"].sum()) if not employee_reports.empty else 0
                ),
                "ACK Numbers": ", ".join(
                    str(value)
                    for value in employee_reports["acknowledgement_number"].fillna("").tolist()
                    if str(value).strip()
                ) if not employee_reports.empty else "",
                "Remarks": " | ".join(
                    str(value) for value in employee_reports["remarks"].tolist()
                ) if not employee_reports.empty else "",
                "Shift": ", ".join(
                    f"{row['shift_code']} - {row['shift_name']}"
                    for _, row in employee_reports.iterrows()
                ),
                "Helpline": ", ".join(
                    str(value) for value in employee_reports["pc_name"].tolist()
                ) if not employee_reports.empty else "",
            }
        )
    return pd.DataFrame(rows, columns=columns)


def _render_notice_metrics(metrics: dict[str, int]) -> None:
    first_row = st.columns(4)
    first_row[0].metric("New ACKs", metrics["submitted_today"])
    first_row[1].metric("From Earlier Days", metrics["carry_forward"])
    first_row[2].metric("Ready to Distribute", metrics["ready_to_assign"])
    first_row[3].metric("Distributed Today", metrics["assigned_today"])
    second_row = st.columns(4)
    second_row[0].metric("Employees Submitted", metrics["reporters_today"])
    second_row[1].metric("All Open ACKs", metrics["outstanding"])
    second_row[2].metric("Completed All Time", metrics["completed"])
    second_row[3].metric("Closed All Time", metrics["closed"])


def _employee_totals_display(totals: pd.DataFrame) -> pd.DataFrame:
    if totals.empty:
        return pd.DataFrame(
            columns=["Notice Employee", "Completed", "Closed", "Handled Total", "Currently Open"]
        )
    return totals.rename(
        columns={
            "outsource_name": "Notice Employee",
            "completed_count": "Completed",
            "closed_count": "Closed",
            "handled_total": "Handled Total",
            "open_count": "Currently Open",
        }
    ).reindex(
        columns=["Notice Employee", "Completed", "Closed", "Handled Total", "Currently Open"]
    )


def _render_auto_assignment(
    service: AttendanceService,
    auth: dict[str, Any],
    actor_role: str,
    assignment_date: date,
) -> None:
    totals = service.get_pending_employee_totals(active=True)
    _notice_heading(
        "Automatic distribution",
        "Choose the employees in the receiving shift",
        "Select Notice employees only. The system calculates a fair split automatically.",
    )
    with st.expander("How fair distribution works", expanded=False):
        st.write(
            "Every selected employee receives the same base quantity. If ACKs remain, the extra "
            "items go first to employees with the lowest lifetime Handled Total (Completed + Closed)."
        )
    st.markdown("##### Current workload balance")
    _render_notice_table(
        _employee_totals_display(totals),
        "No active Notice employees are available for distribution.",
    )
    if totals.empty:
        return
    options = {
        (
            f"{row['outsource_name']} | Handled {int(row['handled_total'])} | "
            f"open {int(row['open_count'])}"
        ): int(row["outsource_user_id"])
        for _, row in totals.iterrows()
    }
    selected_labels = st.multiselect(
        "1. Select receiving-shift employees",
        options=list(options.keys()),
        placeholder="Select only employees working in the other shift",
        key=f"notice_{actor_role}_auto_assignees",
    )
    if st.button(
        "2. Distribute All Ready ACKs",
        type="primary",
        use_container_width=True,
        key=f"notice_{actor_role}_auto_assign_button",
    ):
        try:
            result = service.auto_assign_pending_notice(
                assignee_user_ids=[options[label] for label in selected_labels],
                actor_role=actor_role,
                actor_name=auth["name"],
                assignment_date=assignment_date,
            )
            allocations = ", ".join(
                f"{name}: {count}" for name, count in result["allocations"].items()
            )
            st.success(
                f"Distributed {result['total']} ACKs "
                f"({result['new_pending']} new + {result['carry_forward']} carried forward). "
                f"Allocation: {allocations}"
            )
            st.rerun()
        except ValueError as exc:
            st.error(str(exc))


def _render_admin_manual_assignment(
    service: AttendanceService,
    auth: dict[str, Any],
    assignment_date: date,
) -> None:
    _notice_heading(
        "Admin only",
        "Manual assignment or reassignment",
        "Choose one outstanding ACK and the Notice employee who should receive it.",
    )
    items = service.list_pending_notice_items(status_filter="outstanding", limit=1000)
    totals = service.get_pending_employee_totals(active=True)
    if items.empty:
        st.info("No outstanding work item is available for manual assignment.")
        return
    if totals.empty:
        st.warning("No active Notice employee is available.")
        return
    item_options = {
        (
            f"ACK {_assignment_ack_label(row)} | Remarks: "
            f"{str(row.get('source_remarks') or '')[:65]} | "
            f"{STATUS_LABELS.get(str(row['status']), row['status'])} | "
            f"Current: {row.get('assignee_name') or 'Unassigned'}"
        ): int(row["item_id"])
        for _, row in items.iterrows()
    }
    user_options = {
        f"{row['outsource_name']} | Handled {int(row['handled_total'])}": int(row["outsource_user_id"])
        for _, row in totals.iterrows()
    }
    with st.form("notice_admin_manual_assignment"):
        selected_item = st.selectbox("1. Outstanding ACK and Remarks", options=list(item_options.keys()))
        selected_user = st.selectbox("2. Assign to Notice employee", options=list(user_options.keys()))
        submitted = st.form_submit_button(
            "Save Assignment Change",
            type="primary",
            use_container_width=True,
        )
        if submitted:
            try:
                service.admin_assign_pending_notice_item(
                    item_id=item_options[selected_item],
                    assignee_user_id=user_options[selected_user],
                    actor_name=auth["name"],
                    assignment_date=assignment_date,
                )
                st.success("Manual assignment saved successfully.")
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))


def _render_management_dashboard(
    service: AttendanceService,
    auth: dict[str, Any],
    actor_role: str,
) -> None:
    identity_col, date_col = st.columns([0.68, 0.32])
    with identity_col:
        st.markdown(
            f"""
            <div class="notice-userbar">
                <span class="notice-chip">{actor_role.title()}: {escape(str(auth['name']))}</span>
                <span class="notice-chip">Notice department only</span>
                <span class="notice-chip">Calling employees excluded</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with date_col:
        selected_date = st.date_input(
            "Working date",
            value=now_ist().date(),
            format="DD-MM-YYYY",
            key=f"notice_{actor_role}_dashboard_date",
        )
    _notice_flow(
        [
            ("Review submissions", "Confirm who submitted and read each ACK beside its remarks."),
            ("Distribute work", "Select the employees in the receiving shift and distribute fairly."),
            ("Track outcomes", "Monitor open, completed, closed, and carried-forward ACKs."),
        ]
    )
    metrics = service.get_pending_notice_metrics(selected_date)
    _render_notice_metrics(metrics)

    reports_tab, assign_tab, status_tab = st.tabs(
        ["1  Review Submissions", "2  Distribute ACKs", "3  Track Results"]
    )
    with reports_tab:
        reports = service.list_pending_notice_submissions(submission_date=selected_date)
        _notice_heading(
            "Submission check",
            "Who has submitted?",
            "Use this summary to confirm Notice employees before distributing the ready queue.",
        )
        _render_notice_table(
            _submission_progress(service, reports),
            "No active Notice employees are available.",
        )
        _notice_heading(
            "ACK details",
            "Submitted ACKs and remarks",
            "ACK Number is immediately followed by its Remarks in this table.",
        )
        _render_notice_table(
            _submission_display(reports),
            "No ACK was submitted for this date.",
        )

    with assign_tab:
        _render_auto_assignment(
            service=service,
            auth=auth,
            actor_role=actor_role,
            assignment_date=selected_date,
        )
        if actor_role == "admin":
            st.markdown("---")
            _render_admin_manual_assignment(service, auth, selected_date)

    with status_tab:
        open_assignments = service.list_pending_notice_assignments(
            status_filter="open",
            current_only=True,
        )
        handled_assignments = service.list_pending_notice_assignments(
            status_filter="handled",
            current_only=True,
        )
        _notice_heading(
            "Needs attention",
            "Open and carried-forward ACKs",
            "ACK Number and original Remarks stay together. Pending As Is rows are amber.",
        )
        _render_notice_table(
            _assignment_display(open_assignments),
            "There are no open assigned ACKs.",
            status_colors=True,
        )
        _notice_heading(
            "Handled work",
            "Completed and closed ACKs",
            "Completed rows are green. Closed rows are red. Both count toward handled totals.",
        )
        _render_notice_table(
            _assignment_display(handled_assignments),
            "No completed or closed ACKs are available.",
            status_colors=True,
        )


def render_notice_pending_page() -> None:
    """Render the Notice-only pending workflow as a standalone app route."""
    _render_notice_theme()
    service = get_attendance_service()
    st.markdown(
        """
        <div class="notice-hero">
            <div class="notice-kicker">Notice Department Workspace</div>
            <h1>Pending ACK Desk</h1>
            <p>Submit pending ACKs, distribute work fairly across shifts, and track every result in one clear workflow.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    portal = st.radio(
        "Choose your workspace",
        options=NOTICE_ROLES,
        format_func=lambda value: NOTICE_ROLE_LABELS[value],
        horizontal=True,
        key="notice_pending_portal",
    )
    st.caption(getattr(service, "storage_label", "Shared storage ready"))

    if portal == "Employee":
        auth = _require_notice_user_auth(service, "outsource")
        if auth:
            _render_employee_dashboard(service, auth)
    elif portal == "Observer":
        auth = _require_notice_user_auth(service, "observer")
        if auth:
            _render_management_dashboard(service, auth, "observer")
    else:
        auth = _require_notice_admin_auth(service)
        if auth:
            _render_management_dashboard(service, auth, "admin")
