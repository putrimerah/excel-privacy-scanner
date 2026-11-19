"""Public package API tests."""

import privacy_scanner


def test_package_exposes_scanning_and_sanitization_apis():
    assert privacy_scanner.__version__ == "0.3.0"
    assert callable(privacy_scanner.scan_workbook)
    assert callable(privacy_scanner.sanitize_workbook)
    assert callable(privacy_scanner.write_audit_report)
