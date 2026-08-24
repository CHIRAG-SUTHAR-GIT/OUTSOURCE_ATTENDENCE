"""Independent Notice Pending workflow using the shared attendance user database."""

from __future__ import annotations

from datetime import date
from typing import Any

import pandas as pd
import streamlit as st

from src.outsource_attendance import (
    ADMIN_PASSWORD_ENV_VAR,
    HELPLINE_OPTIONS,
    AttendanceService,
    SHIFT_LABELS,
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
STATUS_LABELS = {
    "assigned": "Assigned",
    "pending": "Pending As Is",
    "completed": "Completed",
    "closed": "Closed",
    "unassigned": "Unassigned",
    "superseded": "Reassigned",
}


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
    st.subheader(f"Notice {role_title} Login")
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
        submitted = st.form_submit_button("Open Notice Pending", type="primary", use_container_width=True)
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

    st.subheader("Notice Pending Admin Login")
    with st.form("notice_pending_admin_login"):
        admin_name = st.text_input("Admin name", value="Admin")
        password = st.text_input("Admin password", type="password")
        submitted = st.form_submit_button("Open Notice Pending", type="primary", use_container_width=True)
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
        "Report ID", "ACK Number", "Date", "Shift", "Submitted By",
        "Helpline", "Remarks", "Submitted At",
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
        "Assignment ID", "ACK Number", "Assigned Date", "Assigned To", "Status",
        "Source Date", "Source Shift", "Submitted By", "Source Helpline",
        "Source Remarks", "Employee Remarks", "Updated At", "Assigned By",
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
    st.caption(
        f"Notice employee: {employee_name} · {current_time.strftime('%d-%m-%Y %H:%M IST')} · "
        f"{shift_code} - {shift_name}"
    )
    st.info(
        "This workflow is independent of attendance. You can submit and work here even if your "
        "attendance login is missing, pending, accepted, or rejected."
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
    metric_columns[0].metric("Assigned To Do", len(assigned))
    metric_columns[1].metric("Pending As Is", len(pending_as_is))
    metric_columns[2].metric("Completed", len(completed))
    metric_columns[3].metric("Closed", len(closed))

    submit_tab, work_tab, history_tab = st.tabs(
        ["Submit End-of-Shift Pending", "My Assigned Work", "My History"]
    )
    with submit_tab:
        st.subheader("Pending Acknowledgement")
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

        st.caption(
            "Submit every pending ACK separately. The ACK number must contain exactly 14 digits; "
            "remarks are required. Your selected Helpline stays in place while the ACK number "
            "and remarks clear after every successful submission."
        )
        with st.form("notice_employee_pending_submission"):
            form_col1, form_col2 = st.columns(2)
            with form_col1:
                acknowledgement_number = st.text_input(
                    "14-digit ACK Number",
                    max_chars=14,
                    placeholder="Enter exactly 14 digits",
                    help="Numbers only. Example: 12345678901234",
                    key=ack_input_key,
                )
            with form_col2:
                helpline = st.selectbox(
                    "Helpline",
                    options=list(HELPLINE_OPTIONS),
                    index=None,
                    placeholder="Select Helpline 1 to 16",
                    format_func=str.title,
                    key=helpline_input_key,
                )
            remarks = st.text_area(
                "Remarks *",
                placeholder="Describe why this ACK is pending.",
                key=remarks_input_key,
            )
            submitted = st.form_submit_button(
                "Submit ACK & Add Next",
                type="primary",
                use_container_width=True,
            )
            if submitted:
                try:
                    report_id = service.submit_pending_notice(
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
                        f"{str(helpline).title()} (Report #{report_id}). "
                        "Enter the next ACK below; the Helpline is still selected."
                    )
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

        submitted_this_session = int(st.session_state.get(session_count_key, 0))
        if submitted_this_session:
            st.caption(f"Submitted in this session: {submitted_this_session} ACK(s)")

        st.markdown("#### My Date-wise Submissions")
        reports = service.list_pending_notice_submissions(
            outsource_user_id=employee_id,
            limit=100,
        )
        st.dataframe(_submission_display(reports), use_container_width=True, hide_index=True)

    with work_tab:
        st.subheader("Assigned Notice Items")
        st.caption("Update each work item separately. Pending As Is and Closed require remarks.")
        st.dataframe(
            _assignment_display(assigned),
            use_container_width=True,
            hide_index=True,
        )
        if assigned.empty:
            st.info("No assigned items are waiting for your update.")
        else:
            assignment_options = {
                (
                    f"Assignment #{int(row['id'])} · ACK {_assignment_ack_label(row)} · "
                    f"Source {row['submission_date']} · {row['submitted_by_name']} · "
                    f"{row['source_pc_name']}"
                ): int(row["id"])
                for _, row in assigned.iterrows()
            }
            with st.form("notice_employee_status_update"):
                selected_assignment = st.selectbox(
                    "Assigned item",
                    options=list(assignment_options.keys()),
                )
                status_label = st.selectbox(
                    "New status",
                    options=["Completed", "Pending As Is", "Closed"],
                )
                status_remarks = st.text_area(
                    "Remarks",
                    placeholder="Required for Pending As Is and Closed; optional for Completed.",
                )
                update_submitted = st.form_submit_button(
                    "Save Item Status",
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
                            assignment_id=assignment_options[selected_assignment],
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
            st.markdown("#### Waiting for Carry-forward")
            st.caption("These items will be included in the next day's assignment queue.")
            st.dataframe(
                _status_styler(_assignment_display(pending_as_is)),
                use_container_width=True,
                hide_index=True,
            )

    with history_tab:
        handled = pd.concat([completed, closed], ignore_index=True)
        if not handled.empty:
            handled = handled.sort_values(
                by=["status_updated_at", "id"], ascending=[False, False]
            )
        st.caption("Completed items are green. Closed items are red and still count as handled.")
        st.dataframe(
            _status_styler(_assignment_display(handled)),
            use_container_width=True,
            hide_index=True,
        )


def _submission_progress(
    service: AttendanceService,
    reports: pd.DataFrame,
) -> pd.DataFrame:
    totals = service.get_pending_employee_totals(active=True)
    columns = [
        "Notice Employee", "Submitted", "ACKs Submitted", "ACK Numbers",
        "Shift", "Helpline", "Remarks",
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
                "Shift": ", ".join(
                    f"{row['shift_code']} - {row['shift_name']}"
                    for _, row in employee_reports.iterrows()
                ),
                "Helpline": ", ".join(
                    str(value) for value in employee_reports["pc_name"].tolist()
                ) if not employee_reports.empty else "",
                "Remarks": " | ".join(
                    str(value) for value in employee_reports["remarks"].tolist()
                ) if not employee_reports.empty else "",
            }
        )
    return pd.DataFrame(rows, columns=columns)


def _render_notice_metrics(metrics: dict[str, int]) -> None:
    first_row = st.columns(4)
    first_row[0].metric("ACKs Submitted on Date", metrics["submitted_today"])
    first_row[1].metric("Carried Forward", metrics["carry_forward"])
    first_row[2].metric("Ready To Assign", metrics["ready_to_assign"])
    first_row[3].metric("Assigned on Date", metrics["assigned_today"])
    second_row = st.columns(4)
    second_row[0].metric("Employees Reported", metrics["reporters_today"])
    second_row[1].metric("Total Outstanding", metrics["outstanding"])
    second_row[2].metric("Completed", metrics["completed"])
    second_row[3].metric("Closed", metrics["closed"])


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
    st.subheader("Fair Automatic Assignment")
    st.caption(
        "Every selected Notice employee receives the equal base amount. Remaining items go first "
        "to employees with the lowest lifetime Handled Total (Completed + Closed)."
    )
    st.dataframe(_employee_totals_display(totals), use_container_width=True, hide_index=True)
    if totals.empty:
        st.warning("No active Notice employees are available for assignment.")
        return
    options = {
        (
            f"{row['outsource_name']} · handled {int(row['handled_total'])} · "
            f"open {int(row['open_count'])}"
        ): int(row["outsource_user_id"])
        for _, row in totals.iterrows()
    }
    selected_labels = st.multiselect(
        "Notice employees in the receiving shift",
        options=list(options.keys()),
        placeholder="Select only employees working in the other shift",
        key=f"notice_{actor_role}_auto_assignees",
    )
    if st.button(
        "Assign Entire Ready Queue Fairly",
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
                f"Batch #{result['batch_id']} assigned {result['total']} items "
                f"({result['new_pending']} new + {result['carry_forward']} carried). {allocations}"
            )
            st.rerun()
        except ValueError as exc:
            st.error(str(exc))


def _render_admin_manual_assignment(
    service: AttendanceService,
    auth: dict[str, Any],
    assignment_date: date,
) -> None:
    st.subheader("Admin Manual Assignment / Reassignment")
    st.caption("Only admin can manually choose a work item and change its assigned employee.")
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
            f"ACK {_assignment_ack_label(row)} · "
            f"{STATUS_LABELS.get(str(row['status']), row['status'])} · "
            f"source {row['submission_date']} · {row['submitted_by_name']} · "
            f"current {row.get('assignee_name') or 'Unassigned'}"
        ): int(row["item_id"])
        for _, row in items.iterrows()
    }
    user_options = {
        f"{row['outsource_name']} · handled {int(row['handled_total'])}": int(row["outsource_user_id"])
        for _, row in totals.iterrows()
    }
    with st.form("notice_admin_manual_assignment"):
        selected_item = st.selectbox("Outstanding work item", options=list(item_options.keys()))
        selected_user = st.selectbox("Assign to Notice employee", options=list(user_options.keys()))
        submitted = st.form_submit_button(
            "Save Manual Assignment",
            type="primary",
            use_container_width=True,
        )
        if submitted:
            try:
                assignment_id = service.admin_assign_pending_notice_item(
                    item_id=item_options[selected_item],
                    assignee_user_id=user_options[selected_user],
                    actor_name=auth["name"],
                    assignment_date=assignment_date,
                )
                st.success(f"Manual assignment saved. Assignment ID: {assignment_id}")
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))


def _render_management_dashboard(
    service: AttendanceService,
    auth: dict[str, Any],
    actor_role: str,
) -> None:
    st.caption(f"{actor_role.title()}: {auth['name']}")
    selected_date = st.date_input(
        "Pending dashboard date",
        value=now_ist().date(),
        format="DD-MM-YYYY",
        key=f"notice_{actor_role}_dashboard_date",
    )
    metrics = service.get_pending_notice_metrics(selected_date)
    _render_notice_metrics(metrics)

    reports_tab, assign_tab, status_tab = st.tabs(
        ["Shift Submissions", "Assign Pending", "Work Status"]
    )
    with reports_tab:
        reports = service.list_pending_notice_submissions(submission_date=selected_date)
        st.subheader("Notice Employee Submission Progress")
        st.caption(
            "Calling employees are excluded. Review this list before assigning the combined queue."
        )
        st.dataframe(
            _submission_progress(service, reports),
            use_container_width=True,
            hide_index=True,
        )
        st.markdown("#### Submitted Pending Details")
        st.dataframe(_submission_display(reports), use_container_width=True, hide_index=True)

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
        st.subheader("Open / Pending As Is")
        st.dataframe(
            _status_styler(_assignment_display(open_assignments)),
            use_container_width=True,
            hide_index=True,
        )
        st.markdown("#### Completed / Closed")
        st.caption("Completed is green. Closed is red. Both count toward lifetime handled work.")
        st.dataframe(
            _status_styler(_assignment_display(handled_assignments)),
            use_container_width=True,
            hide_index=True,
        )


def render_notice_pending_page() -> None:
    """Render the Notice-only pending workflow as a standalone app route."""
    service = get_attendance_service()
    st.title("Notice Pending")
    st.caption("End-of-shift pending submission, fair assignment, carry-forward, and closure tracking.")
    st.caption(getattr(service, "storage_label", "Shared storage ready"))

    portal = st.radio(
        "Open Notice Pending as",
        options=NOTICE_ROLES,
        horizontal=True,
        key="notice_pending_portal",
    )
    st.markdown("---")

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
