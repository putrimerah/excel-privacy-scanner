"""Value-free local JSON and Markdown privacy reports."""

from __future__ import annotations

import json
from pathlib import Path

from .detector import ScanResult


REPORT_BASENAME = "privacy-report"


def write_reports(result: ScanResult, output: str | Path) -> tuple[Path, Path]:
    """Write JSON and Markdown reports without workbook values or sheet titles.

    ``output`` can be a directory, a JSON file path, or a Markdown file path.
    The sibling report format is always written as well.
    """
    json_path, markdown_path = _resolve_report_paths(Path(output))
    json_path.parent.mkdir(parents=True, exist_ok=True)
    markdown_path.parent.mkdir(parents=True, exist_ok=True)

    with json_path.open("w", encoding="utf-8") as report_file:
        json.dump(result.to_dict(), report_file, indent=2, sort_keys=True)
        report_file.write("\n")
    markdown_path.write_text(_render_markdown(result), encoding="utf-8")
    return json_path, markdown_path


def _resolve_report_paths(output: Path) -> tuple[Path, Path]:
    suffix = output.suffix.lower()
    if suffix == ".json":
        return output, output.with_suffix(".md")
    if suffix in {".md", ".markdown"}:
        return output.with_suffix(".json"), output
    return output / f"{REPORT_BASENAME}.json", output / f"{REPORT_BASENAME}.md"


def _render_markdown(result: ScanResult) -> str:
    """Render safe report fields only; never interpolate source workbook content."""
    lines = [
        "# Excel Privacy Scan Report",
        "",
        "> This report contains locations and classifications, not raw workbook values.",
        "> Findings require human review. A scan or later sanitization does not make a workbook automatically safe to share.",
        "",
        "## Summary",
        "",
        f"- Workbook type: `{result.workbook_type}`",
        f"- Worksheets scanned: {result.worksheet_count}",
        f"- Findings: {len(result.findings)}",
        f"- Items requiring manual review: {result.manual_review_count}",
        "",
        "## Categories",
        "",
    ]
    if result.category_counts:
        lines.extend(["| Category | Findings |", "| --- | ---: |"])
        lines.extend(
            f"| {category} | {count} |" for category, count in sorted(result.category_counts.items())
        )
    else:
        lines.append("No rule-based findings were produced.")

    lines.extend(["", "## Worksheets", ""])
    if result.worksheets:
        lines.extend(
            [
                "| Worksheet | Visibility | Rows | Columns | Categories | Findings |",
                "| --- | --- | ---: | ---: | --- | ---: |",
            ]
        )
        for worksheet in result.worksheets:
            categories = ", ".join(worksheet.categories) if worksheet.categories else "None"
            lines.append(
                f"| {worksheet.sheet_id} | {worksheet.visibility} | {worksheet.rows} | "
                f"{worksheet.columns} | {categories} | {worksheet.finding_count} |"
            )
    else:
        lines.append("No worksheets were present.")

    lines.extend(["", "## Findings", ""])
    if result.findings:
        lines.extend(
            [
                "| Worksheet | Location | Source | Category | Severity | Confidence | Column context only | Manual review | Recommended action |",
                "| --- | --- | --- | --- | --- | --- | --- | --- | --- |",
            ]
        )
        for finding in result.findings:
            worksheet = finding.sheet_id or "workbook"
            review = "Yes" if finding.manual_review else "No"
            context_only = "Yes" if finding.context_only else "No"
            lines.append(
                f"| {worksheet} | {finding.location} | {finding.source} | {finding.category} | "
                f"{finding.severity} | {finding.confidence} | {context_only} | {review} | {finding.recommended_action} |"
            )
    else:
        lines.append("No rule-based findings were produced; manual review is still required.")

    lines.extend(["", "## Limitations and manual review", ""])
    lines.extend(f"- {limitation}" for limitation in result.limitations)
    lines.append("")
    return "\n".join(lines)
