"""Synthetic-only tests for explicit local workbook sanitization."""

import json

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName

from privacy_scanner.sanitizer import (
    PolicyError,
    SanitizationBlocked,
    load_policy,
    sanitize_workbook,
    write_audit_report,
)
from scanner import main


def _write_policy(path, **overrides):
    policy = {
        "version": 1,
        "approved": True,
        "persistent_mapping": False,
        "uncertain_action": "remove",
        "unmatched_action": "block",
        "formula_action": "remove",
        "hyperlink_action": "remove_all",
        "comment_action": "remove_all",
        "metadata_action": "remove_all",
        "defined_name_action": "remove_all",
        "rules": [
            {"category": "personal_name", "action": "pseudonymize"},
            {"category": "email_address", "action": "pseudonymize"},
            {"category": "phone_number", "action": "mask"},
            {"category": "nik", "action": "generalize"},
            {"category": "employee_identifier", "action": "pseudonymize"},
            {"category": "internal_url", "action": "remove"},
            {"category": "credential_or_secret", "action": "remove"},
            {"category": "confidential_business_reference", "action": "remove"},
            {"category": "internal_system_reference", "action": "remove"},
        ],
        "exclusions": [],
    }
    policy.update(overrides)
    path.write_text(json.dumps(policy), encoding="utf-8")


def _create_sanitization_workbook(path):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Synthetic Employees"
    worksheet.append(
        [
            "Full Name",
            "Email",
            "Phone",
            "NIK",
            "Employee ID",
            "Department",
            "Portal",
            "Keep Number",
            "Sensitive Formula",
            "Safe Formula",
        ]
    )
    worksheet.append(
        [
            "Synthetic Person",
            "synthetic.person@example.invalid",
            "+62 812-3456-7890",
            "3201010101010001",
            "EMP-001",
            "Engineering",
            "Portal label",
            42,
            '=HYPERLINK("https://example.sharepoint.com/sites/synthetic", "portal")',
            "=H2+1",
        ]
    )
    worksheet.append(
        [
            "Synthetic Person",
            "synthetic.person@example.invalid",
            "+62 812-3456-7890",
            "3201010101010001",
            "EMP-001",
            "Engineering",
            "Portal label",
            43,
            None,
            "=H3+1",
        ]
    )
    worksheet["G2"].hyperlink = "https://example.sharepoint.com/sites/link"
    worksheet["G2"].comment = Comment("Email synthetic.comment@example.invalid", "Synthetic")
    worksheet["H2"].number_format = "0"

    hidden = workbook.create_sheet("Hidden Synthetic")
    hidden.sheet_state = "hidden"
    hidden.append(["Full Name", "Employee ID", "Credential Note"])
    hidden.append(["Synthetic Person", "EMP-001", "password: synthetic-test-secret"])

    workbook.properties.title = "Confidential synthetic workbook"
    workbook.defined_names.add(
        DefinedName("SyntheticPortal", attr_text='"https://example.sharepoint.com/sites/named"')
    )
    workbook.save(path)
    workbook.close()


def test_sanitization_preserves_structure_and_non_sensitive_content(tmp_path):
    source = tmp_path / "source.xlsx"
    output = tmp_path / "sanitized.xlsx"
    policy_path = tmp_path / "policy.json"
    _create_sanitization_workbook(source)
    source_bytes = source.read_bytes()
    _write_policy(policy_path)

    result = sanitize_workbook(source, output, load_policy(policy_path))
    audit_json, audit_markdown = write_audit_report(result, output)

    assert source.read_bytes() == source_bytes
    assert output.is_file()
    assert result.validation_passed
    assert not result.unresolved_findings
    combined_audit = audit_json.read_text(encoding="utf-8") + audit_markdown.read_text(encoding="utf-8")
    for raw_value in ("synthetic.person@example.invalid", "3201010101010001", "synthetic-test-secret"):
        assert raw_value not in combined_audit

    sanitized = load_workbook(output, data_only=False)
    try:
        visible = sanitized["Synthetic Employees"]
        hidden = sanitized["Hidden Synthetic"]
        assert visible["A2"].value == visible["A3"].value
        assert visible["B2"].value == visible["B3"].value
        assert visible["A2"].value != "Synthetic Person"
        assert visible["C2"].value == "[MASKED:PHONE_NUMBER]"
        assert visible["D2"].value == "[NATIONAL_IDENTIFIER]"
        assert visible["F2"].value == "Engineering"
        assert visible["H2"].value == 42
        assert visible["H2"].number_format == "0"
        assert visible["G2"].hyperlink is None
        assert visible["G2"].comment is None
        assert visible["I2"].value is None
        assert visible["J2"].value == "=H2+1"
        assert hidden.sheet_state == "hidden"
        assert hidden["B2"].value == visible["E2"].value
        assert hidden["C2"].value is None
        assert sanitized.properties.title is None
        assert not sanitized.defined_names
    finally:
        sanitized.close()


def test_exclusions_remove_selected_column_and_worksheet_only_with_explicit_policy(tmp_path):
    source = tmp_path / "source.xlsx"
    output = tmp_path / "sanitized.xlsx"
    policy_path = tmp_path / "policy.json"
    _create_sanitization_workbook(source)
    _write_policy(
        policy_path,
        exclusions=[
            {"sheet_id": "worksheet-001", "columns": ["D"]},
            {"sheet_id": "worksheet-002"},
        ],
        allow_structural_changes=True,
    )

    result = sanitize_workbook(source, output, load_policy(policy_path))
    sanitized = load_workbook(output)
    try:
        assert result.validation_passed
        assert sanitized.sheetnames == ["Synthetic Employees"]
        assert sanitized.active.max_column == 9
        assert sanitized.active["D1"].value == "Employee ID"
        assert any(entry.action == "exclude" for entry in result.transformations)
    finally:
        sanitized.close()


def test_unapproved_policy_and_sensitive_formula_without_formula_removal_are_blocked(tmp_path):
    source = tmp_path / "source.xlsx"
    output = tmp_path / "sanitized.xlsx"
    policy_path = tmp_path / "policy.json"
    _create_sanitization_workbook(source)

    policy_path.write_text('{"version": 1, "approved": false}', encoding="utf-8")
    with pytest.raises(PolicyError):
        load_policy(policy_path)

    _write_policy(policy_path, formula_action="block")
    with pytest.raises(SanitizationBlocked):
        sanitize_workbook(source, output, load_policy(policy_path))
    assert not output.exists()


def test_policy_init_creates_an_unapproved_template(tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)

    assert main(["policy", "init"]) == 0
    template = json.loads((tmp_path / "sanitization-policy.json").read_text(encoding="utf-8"))
    assert template["version"] == 1
    assert template["approved"] is False
    assert template["unmatched_action"] == "block"
    assert "Review it" in capsys.readouterr().out


def test_cli_can_explicitly_use_the_conservative_policy(tmp_path, capsys):
    source = tmp_path / "source.xlsx"
    output = tmp_path / "source-sanitized.xlsx"
    _create_sanitization_workbook(source)

    assert main(["sanitize", "--input", str(source), "--use-conservative-policy"]) == 0
    assert output.is_file()
    assert output.with_suffix(".audit.json").is_file()
    assert "Manual review is still required" in capsys.readouterr().out


def test_cli_requires_a_local_approved_policy_and_writes_audit(tmp_path, capsys):
    source = tmp_path / "source.xlsx"
    output = tmp_path / "source-sanitized.xlsx"
    policy_path = tmp_path / "policy.json"
    _create_sanitization_workbook(source)
    _write_policy(policy_path)

    assert main(["sanitize", "--input", str(source), "--policy", str(policy_path)]) == 0
    assert output.is_file()
    assert output.with_suffix(".audit.json").is_file()
    assert output.with_suffix(".audit.md").is_file()
    terminal_output = capsys.readouterr().out
    assert str(output) in terminal_output
    assert str(output.with_suffix(".audit.json")) in terminal_output
    assert "Manual review is still required" in terminal_output
