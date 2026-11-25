"""Exercise the evidence workflow using synthetic workbooks only."""

import json

from openpyxl import Workbook, load_workbook

from scanner import main


def _write_workbook(path, rows):
    workbook = Workbook()
    for row in rows:
        workbook.active.append(row)
    workbook.save(path)
    workbook.close()


def _evidence_policy(path):
    assert main(["policy", "init", "--evidence", "--output", str(path)]) == 0
    return json.loads(path.read_text(encoding="utf-8"))


def _approve(path, policy):
    path.write_text(json.dumps({**policy, "approved": True}), encoding="utf-8")


def test_evidence_policy_preserves_timeline_and_links_repeated_contacts(tmp_path):
    source = tmp_path / "synthetic.xlsx"
    output = tmp_path / "evidence.xlsx"
    policy_path = tmp_path / "policy.json"
    contact = "synthetic.operator@example.invalid"
    phone = "+62 812-3456-7890"
    overlap = "3201010101010001@example.invalid"
    _write_workbook(source, [
        ["Event Notes", "Recorded minute", "Employee ID", f"Prepared by {contact}"],
        [f"Opened a ticket with {contact} by phone at {phone}.", 15, "EMP-001"],
        [f"Closed the ticket after {contact} confirmed.", 33, "EMP-001"],
        [f"Tested the mailbox {overlap}.", 39],
        [f"password: synthetic-secret; forwarded to {contact}", 42],
    ])
    original = source.read_bytes()
    policy = _evidence_policy(policy_path)
    assert policy["approved"] is False
    args = ["sanitize", "--input", str(source), "--policy", str(policy_path), "--output", str(output)]
    assert main(args) == 2
    assert not output.exists()
    _approve(policy_path, policy)

    assert main(args) == 0
    assert source.read_bytes() == original
    workbook = load_workbook(output)
    try:
        sheet = workbook.active
        token = sheet["D1"].value.removeprefix("Prepared by ")
        assert token.startswith("EMAIL_ADDRESS-")
        assert sheet["A2"].value == f"Opened a ticket with {token} by phone at [MASKED:PHONE_NUMBER]."
        assert sheet["A3"].value == f"Closed the ticket after {token} confirmed."
        assert sheet["A4"].value == "Tested the mailbox [REDACTED]."
        assert sheet["A5"].value is None
        assert (sheet["B2"].value, sheet["B3"].value) == (15, 33)
        assert sheet["C2"].value == sheet["C3"].value != "EMP-001"
    finally:
        workbook.close()
    audit_text = output.with_suffix(".audit.json").read_text(encoding="utf-8")
    assert all(raw not in audit_text for raw in (contact, phone, overlap, "synthetic-secret", "Opened a ticket"))
    audit = json.loads(audit_text)
    assert any(entry.get("scope") == "match" for entry in audit["transformations"])
    assert any(entry.get("scope") == "cell" for entry in audit["transformations"])


def test_evidence_blocks_uncertain_text_and_reports_allowed_residual_findings(tmp_path, capsys):
    source = tmp_path / "synthetic.xlsx"
    output = tmp_path / "evidence.xlsx"
    policy_path = tmp_path / "policy.json"
    raw_email = "synthetic.operator@example.invalid"
    raw_url = "https://portal.internal/run"
    _write_workbook(source, [["Event Notes"], [f"Confidential handoff from {raw_email} via {raw_url}."]])
    policy = _evidence_policy(policy_path)
    _approve(policy_path, policy)
    args = ["sanitize", "--input", str(source), "--policy", str(policy_path), "--output", str(output)]
    assert main(args) == 2
    assert "Manual-review finding" in capsys.readouterr().err
    assert not output.exists()

    policy["uncertain_action"] = "allow"
    policy["unmatched_action"] = "allow"
    policy["rules"] = [
        {**rule, "sheet_id": "worksheet-001", "column": "Event Notes"}
        for rule in policy["rules"] if rule["category"] == "email_address"
    ]
    _approve(policy_path, policy)
    assert main(args) == 1
    audit = json.loads(output.with_suffix(".audit.json").read_text(encoding="utf-8"))
    assert {entry["category"] for entry in audit["unresolved_privacy_risks"]} == {
        "confidential_business_reference", "internal_url",
    }
    assert all(entry["location"] == "A2" for entry in audit["unresolved_privacy_risks"])
    assert audit["safe_to_share"] is False
