import pytest
import pandas as pd

from src import notice_pending
from src.notice_pending import _compact_employee_name


@pytest.mark.parametrize(
    ("stored_name", "display_name"),
    [
        ("Ajit K Mithapara", "Ajit Mithapara"),
        ("Akshit Parmar", "Akshit Parmar"),
        ("DHAVAL KUMAR BHARAT BHAI DAVE", "DHAVAL DAVE"),
        ("HITEN", "HITEN"),
        ("  Disha   Rameshbhai   Parmar  ", "Disha Parmar"),
        (None, "-"),
    ],
)
def test_compact_employee_name_keeps_first_and_last_parts(
    stored_name,
    display_name,
):
    assert _compact_employee_name(stored_name) == display_name


def test_active_assignment_list_maps_ack_to_compact_employee_name(monkeypatch):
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
                "assignee_name": "Ajit K Mithapara",
            }
        ]
    )

    notice_pending._render_active_assignment_list(assignments)

    assert "Complaint / ACK" in rendered["body"]
    assert "00000000000042" in rendered["body"]
    assert "Ajit Mithapara" in rendered["body"]
    assert "Ajit K Mithapara" not in rendered["body"]
    assert rendered["kwargs"]["unsafe_allow_html"] is True
