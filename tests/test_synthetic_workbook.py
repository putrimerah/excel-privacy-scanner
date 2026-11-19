"""End-to-end tests using synthetic workbooks only."""

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName

from privacy_scanner.detector import Rule, ScanConfig, scan_workbook
from privacy_scanner.reporter import write_reports
from scanner import main


def _create_synthetic_workbook(path):
    """Create test-only data; no fixture contains real personal information."""
    workbook = Workbook()
    visible = workbook.active
    visible.title = "Visible Synthetic"
    visible.append(
        [
            "Full Name",
            "Email",
            "Phone",
            "NIK",
            "NPWP",
            "Employee ID",
            "Portal",
            "Network Location",
            "Credential Note",
            "Non-sensitive Notes",
            "Ambiguous Note",
        ]
    )
    visible.append(
        [
            "Synthetic Person",
            "synthetic.person@example.invalid",
            "+62 812-3456-7890",
            "3201010101010001",
            "12.345.678.9-012.345",
            "EMP-001",
            "Internal portal",
            r"\\synthetic-server\restricted\planning.xlsx",
            "password: synthetic-test-secret",
            "Order 2024-0001 and room 120",
            "Project ATLAS is confidential",
        ]
    )
    visible["G2"].hyperlink = "https://example.sharepoint.com/sites/synthetic"
    visible["G2"].comment = Comment("Contact synthetic.comment@example.invalid", "Synthetic Author")
    visible["K3"] = '=HYPERLINK("https://example.sharepoint.com/sites/formula", "Synthetic portal")'

    hidden = workbook.create_sheet("Hidden Synthetic")
    hidden.sheet_state = "hidden"
    hidden.append(["System Name", "Employee ID"])
    hidden.append(["SAP", "EMP-002"])

    very_hidden = workbook.create_sheet("Very Hidden Synthetic")
    very_hidden.sheet_state = "veryHidden"
    very_hidden.append(["Full Name", "Token"])
    very_hidden.append(["Another Synthetic Person", "token: synthetic-token-value"])

    workbook.properties.title = "Confidential synthetic planning"
    workbook.defined_names.add(
        DefinedName(
            "SyntheticInternalPortal",
            attr_text='"https://example.sharepoint.com/sites/named-range"',
        )
    )
    workbook.save(path)
    workbook.close()


def test_scan_detects_synthetic_content_in_visible_and_hidden_sheets(tmp_path):
    workbook_path = tmp_path / "synthetic.xlsx"
    _create_synthetic_workbook(workbook_path)
    original_bytes = workbook_path.read_bytes()

    result = scan_workbook(workbook_path)
    categories = set(result.category_counts)
    assert workbook_path.read_bytes() == original_bytes
    locations = {(finding.sheet_id, finding.location, finding.source) for finding in result.findings}

    assert result.worksheet_count == 3
    assert [sheet.visibility for sheet in result.worksheets] == ["visible", "hidden", "veryHidden"]
    assert {
        "personal_name",
        "email_address",
        "phone_number",
        "nik",
        "npwp",
        "employee_identifier",
        "internal_url",
        "network_path",
        "credential_or_secret",
        "confidential_business_reference",
        "internal_system_reference",
    } <= categories
    assert ("worksheet-001", "G2", "hyperlink") in locations
    assert ("worksheet-001", "G2", "comment") in locations
    assert ("worksheet-001", "K3", "formula") in locations
    assert any(finding.source == "defined_name" for finding in result.findings)
    assert any(finding.source == "workbook_metadata" for finding in result.findings)
    assert any(finding.sheet_id == "worksheet-002" for finding in result.findings)
    assert any(finding.sheet_id == "worksheet-003" for finding in result.findings)


def test_report_is_value_free_and_false_positive_is_not_a_phone_or_identifier(tmp_path):
    workbook_path = tmp_path / "synthetic.xlsx"
    _create_synthetic_workbook(workbook_path)
    result = scan_workbook(workbook_path)

    json_path, markdown_path = write_reports(result, tmp_path / "reports")
    json_report = json_path.read_text(encoding="utf-8")
    markdown_report = markdown_path.read_text(encoding="utf-8")
    combined_report = json_report + markdown_report

    # Values and human worksheet titles must never cross the reporting boundary.
    for raw_value in (
        "synthetic.person@example.invalid",
        "3201010101010001",
        "synthetic-test-secret",
        "Visible Synthetic",
    ):
        assert raw_value not in combined_report

    false_positive_locations = [
        finding
        for finding in result.findings
        if finding.sheet_id == "worksheet-001" and finding.location == "J2"
    ]
    assert not false_positive_locations
    assert any(
        finding.category == "confidential_business_reference" and finding.manual_review
        for finding in result.findings
    )


def test_custom_rule_and_cli_write_both_report_formats(tmp_path, capsys):
    workbook_path = tmp_path / "synthetic.xlsx"
    _create_synthetic_workbook(workbook_path)
    result = scan_workbook(
        workbook_path,
        ScanConfig(custom_rules=(Rule("synthetic_project_code", r"ATLAS", manual_review=True),)),
    )
    assert "synthetic_project_code" in result.category_counts

    output_path = tmp_path / "cli-report.json"
    assert main(["scan", "--input", str(workbook_path), "--output", str(output_path)]) == 0
    assert output_path.is_file()
    assert output_path.with_suffix(".md").is_file()
    assert "Scan complete" in capsys.readouterr().out
