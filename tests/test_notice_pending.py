import pandas as pd

from src import notice_pending


def test_active_assignment_list_maps_ack_to_full_employee_name(monkeypatch):
    rendered = {}

    def capture_markdown(body, **kwargs):
        rendered["body"] = body
        rendered["kwargs"] = kwargs

    monkeypatch.setattr(notice_pending.st, "markdown", capture_markdown)
    assignments = pd.DataFrame(
        [
            {
                "id": 8,
                "item_id": 3,
                "source_acknowledgement_number": "00000000000042",
                "submitted_by_name": "PARMAR MITTAL ARVINDBHAI",
                "assignee_name": "Ajit K Mithapara",
            }
        ]
    )

    notice_pending._render_active_assignment_list(assignments)

    assert "Complaint / ACK" in rendered["body"]
    assert "Original submitter" in rendered["body"]
    assert "00000000000042" in rendered["body"]
    assert "PARMAR MITTAL ARVINDBHAI" in rendered["body"]
    assert "Ajit K Mithapara" in rendered["body"]
    assert rendered["kwargs"]["unsafe_allow_html"] is True


def test_allocation_preview_keeps_full_stored_employee_name():
    totals = pd.DataFrame(
        [
            {
                "outsource_user_id": 7,
                "outsource_name": "PARMAR MITTAL ARVINDBHAI",
                "handled_total": 0,
                "open_count": 1,
            }
        ]
    )

    preview = notice_pending._fair_allocation_preview(totals, [7], 2)

    assert preview[0]["name"] == "PARMAR MITTAL ARVINDBHAI"


def test_assigned_ack_card_identifies_original_submitter(monkeypatch):
    rendered = {}

    def capture_markdown(body, **kwargs):
        rendered["body"] = body

    monkeypatch.setattr(notice_pending.st, "markdown", capture_markdown)
    records = pd.DataFrame(
        [
            {
                "source_acknowledgement_number": "00000000000099",
                "source_remarks": "Needs follow-up with the original submitter.",
                "remarks": "",
                "source_pc_name": "HELPLINE 3",
                "submitted_by_name": "PARMAR MITTAL ARVINDBHAI",
                "assignee_name": "Receiving Employee",
                "status": "assigned",
                "assignment_date": "2026-08-24",
            }
        ]
    )

    notice_pending._render_ack_cards(records, "No assigned ACK.")

    assert "Submitted by PARMAR MITTAL ARVINDBHAI" in rendered["body"]
    assert "HELPLINE 3" in rendered["body"]
