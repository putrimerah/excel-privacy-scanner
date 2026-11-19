# Excel Privacy Scanner

A **local-first** tool for inspecting OOXML Excel workbooks for potentially sensitive content and, with an explicitly approved policy, creating a separate sanitized copy.

This tool is intended to help prepare a workbook for human privacy review before it is considered for external sharing or AI use. It does **not** prove that a workbook is safe to share.

> **Important safety rules**
>
> - Run this tool only on your own trusted local machine.
> - Do not upload a workbook, scan report, audit report, or policy containing confidential information to an external service.
> - The tool does not make network calls, use external APIs, send telemetry, or upload files.
> - The scan command never changes the source workbook.
> - Sanitization always requires an explicit command, an approved local policy, and a different output path.
> - A successful scan or sanitization is **not** an authorization to share the workbook. Manual review is required.

## Contents

- [What the tool does](#what-the-tool-does)
- [Requirements and installation](#requirements-and-installation)
- [Recommended workflow](#recommended-workflow)
- [Scanning a workbook](#scanning-a-workbook)
- [Understanding scan reports](#understanding-scan-reports)
- [Sanitizing a workbook](#sanitizing-a-workbook)
- [Writing a sanitization policy](#writing-a-sanitization-policy)
- [Policy rules and scopes](#policy-rules-and-scopes)
- [Excluding rows columns or worksheets](#excluding-rows-columns-or-worksheets)
- [Understanding the sanitization audit](#understanding-the-sanitization-audit)
- [Manual review checklist](#manual-review-checklist)
- [Testing](#testing)
- [Limitations](#limitations)
- [Troubleshooting](#troubleshooting)

## What the tool does

### Scan

The `scan` command inspects every worksheet, including `hidden` and `veryHidden` worksheets. It evaluates:

- column headers and cell values;
- stored formulas;
- comments and hyperlink targets;
- defined names;
- core workbook metadata and custom document properties.

It uses local pattern matching and contextual rules to identify potential:

- email addresses and Indonesian phone numbers;
- NIK and NPWP values;
- names and organizational identifiers when a column header provides context;
- employee identifiers;
- SharePoint, intranet, and network-path references;
- passwords, tokens, API keys, and secrets;
- confidential business references and system names that need manual review.

The scanner writes safe reports containing categories and locations, **not matched cell values**. Worksheet names are replaced with stable safe identifiers such as `worksheet-001`.

### Sanitize

The `sanitize` command:

1. scans the source workbook locally;
2. blocks by default if sensitive or uncertain findings are not covered by the policy;
3. applies only the transformations explicitly allowed by the policy;
4. saves a separate output workbook, never the original;
5. rescans the saved output;
6. compares worksheet structure and writes a value-free audit report.

Supported value transformations are:

| Action | Result | Best use |
| --- | --- | --- |
| `mask` | Replaces text with a category marker; removes non-text values | Values that do not need to retain relationships |
| `pseudonymize` | Replaces equal values in the same category with the same in-memory placeholder | Preserving relationships between records without retaining the original identifier |
| `generalize` | Replaces a value with a category-level marker | NIK, NPWP, phone, and other values where only type matters |
| `remove` | Clears the cell value | Credentials, URLs, internal paths, and unnecessary sensitive content |

Pseudonym mappings exist only in process memory for the current command. They are not written to a mapping file, report, or workbook metadata.

## Requirements and installation

Requirements:

- Python 3.11 or newer
- `openpyxl`
- `pytest` for automated tests

From a regular local terminal:

```bash
python3.11 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

On Windows PowerShell, activate the virtual environment with:

```powershell
.\.venv\Scripts\Activate.ps1
```

Verify available commands:

```bash
python scanner.py --help
python scanner.py scan --help
python scanner.py sanitize --help
```

Supported workbook formats are `.xlsx`, `.xlsm`, `.xltx`, and `.xltm`. The sanitizer requires the output to use the **same extension** as the input. Legacy `.xls` and binary `.xlsb` are intentionally unsupported.

## Recommended workflow

Use this sequence for every workbook:

1. **Work locally.** Keep the source workbook outside cloud-synced or externally monitored folders if that is required by your organization.
2. **Create a copy or ensure a backup exists.** The tool protects the original, but independent backup is still good practice.
3. **Run a scan.** Read the JSON or Markdown report locally.
4. **Decide a policy.** Choose how each category should be transformed, removed, or excluded. Do not approve ambiguous content without review.
5. **Run sanitization to a new path.** Never use the original source path as output.
6. **Read the sanitization audit.** Resolve every warning and unresolved privacy risk.
7. **Open and inspect the sanitized workbook.** Verify records, totals, formulas, formatting, hidden sheets, and business meaning.
8. **Obtain required approvals.** Data owner, privacy, legal, security, and business approvals remain human responsibilities.

## Scanning a workbook

Run a local scan:

```bash
python scanner.py scan \
  --input "/local/path/to/workbook.xlsx" \
  --output "/local/path/to/privacy-report"
```

`--output` may be:

- a directory, such as `/local/path/to/privacy-report`;
- a JSON file path, such as `/local/path/to/privacy-report.json`; or
- a Markdown file path, such as `/local/path/to/privacy-report.md`.

Both report formats are always written. For a directory output, the result is:

```text
/local/path/to/privacy-report/privacy-report.json
/local/path/to/privacy-report/privacy-report.md
```

Terminal output intentionally contains only generic completion or failure status; it does not print workbook contents.

## Understanding scan reports

The JSON report is suitable for local tooling. The Markdown report is suitable for local human review.

A finding includes only safe metadata:

| Field | Meaning |
| --- | --- |
| `sheet_id` | Safe worksheet identifier, for example `worksheet-001`; not the worksheet title |
| `location` | Cell coordinate, such as `B12`, or a safe workbook-structure location |
| `source` | Where the tool observed the issue: `cell_value`, `formula`, `comment`, `hyperlink`, `defined_name`, or `workbook_metadata` |
| `category` | Detected type, such as `email_address`, `nik`, or `credential_or_secret` |
| `severity` | Potential impact: `low`, `medium`, `high`, or `critical` |
| `confidence` | Detection confidence: `low`, `medium`, or `high` |
| `manual_review` | Whether a human must decide whether content is sensitive and how to handle it |
| `recommended_action` | Suggested treatment; it is not an automatic decision |

### How to use findings

- Treat `critical` credential/secret findings as urgent. Remove and rotate exposed credentials outside this tool.
- Review all `manual_review: true` findings before choosing a policy.
- A header finding indicates a sensitive field label. Headers are preserved by the sanitizer unless you explicitly delete the containing column or row.
- A scan with no findings is not proof that no sensitive content exists.
- Compare safe sheet IDs with the workbook locally. They are assigned in workbook order: first worksheet is `worksheet-001`, second is `worksheet-002`, and so on.

## Sanitizing a workbook

Start with the supplied template:

```text
examples/sanitization-policy.example.json
```

Copy it to a trusted local directory, review it, and adapt it for the workbook. Then run:

```bash
python scanner.py sanitize \
  --input "/local/path/to/workbook.xlsx" \
  --policy "/local/path/to/policy.json" \
  --output "/local/path/to/workbook-sanitized.xlsx"
```

Expected local outputs:

```text
/local/path/to/workbook-sanitized.xlsx
/local/path/to/workbook-sanitized.audit.json
/local/path/to/workbook-sanitized.audit.md
```

The command returns:

- exit code `0` when the output rescans without unresolved rule-based risks; manual review is still required;
- exit code `1` when an output was created but post-sanitization validation found unresolved risks; review the audit before doing anything with it;
- exit code `2` when the operation is blocked or fails safely. No workbook contents are printed.

## Writing a sanitization policy

A policy is a local JSON file. It must include:

```json
{
  "version": 1,
  "approved": true
}
```

`"approved": true` is deliberately required. It records that a human intentionally approved sanitization before the command can create an output.

### Full example

```json
{
  "version": 1,
  "approved": true,
  "persistent_mapping": false,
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
    {"category": "npwp", "action": "generalize"},
    {"category": "employee_identifier", "action": "pseudonymize"},
    {"category": "organizational_identifier", "action": "pseudonymize"},
    {"category": "internal_url", "action": "remove"},
    {"category": "network_path", "action": "remove"},
    {"category": "credential_or_secret", "action": "remove"},
    {"category": "internal_system_reference", "action": "remove"},
    {"category": "confidential_business_reference", "action": "remove"}
  ],
  "exclusions": []
}
```

### Policy fields

| Field | Allowed values | Default | Guidance |
| --- | --- | --- | --- |
| `version` | `1` | required | Policy format version |
| `approved` | `true` | required | Explicit human approval gate |
| `persistent_mapping` | `false` | `false` | Persistent mappings are rejected for privacy safety |
| `rules` | array of rules | `[]` | Category transformations to authorize |
| `uncertain_action` | `block`, `remove`, `allow` | `block` | Use `remove` only when removing all ambiguous matches is acceptable; avoid `allow` unless approved by a reviewer |
| `unmatched_action` | `block`, `allow` | `block` | Keep `block` to fail closed for unhandled findings |
| `formula_action` | `remove`, `block` | `block` | Sensitive formulas cannot be safely transformed in place |
| `hyperlink_action` | `remove_sensitive`, `remove_all`, `block` | `remove_sensitive` | Use `remove_all` for the most conservative result |
| `comment_action` | `remove_sensitive`, `remove_all`, `block` | `remove_sensitive` | Comments can contain unstructured content; `remove_all` is recommended for external sharing |
| `metadata_action` | `remove_sensitive`, `remove_all`, `block` | `remove_sensitive` | `remove_all` removes standard metadata and custom properties |
| `defined_name_action` | `remove_sensitive`, `remove_all`, `block` | `remove_sensitive` | `remove_all` is safest when names may encode internal references |
| `exclusions` | array | `[]` | Explicit worksheet, column, or row deletion |
| `allow_structural_changes` | `true`, `false` | `false` | Must be `true` to delete rows or columns |

## Policy rules and scopes

A rule requires a category and action:

```json
{"category": "email_address", "action": "pseudonymize"}
```

Rules can be limited to a sheet and/or column:

```json
{
  "category": "email_address",
  "action": "mask",
  "sheet_id": "worksheet-001",
  "column": "B"
}
```

You may use one of these sheet selectors:

- `sheet_id`: safe ID from the scan report, such as `worksheet-001`;
- `worksheet`: an exact local worksheet title, if the policy is managed only locally.

A `column` may be an Excel column letter or an exact first-row header label:

```json
{"category": "employee_identifier", "action": "pseudonymize", "column": "E"}
```

```json
{"category": "employee_identifier", "action": "pseudonymize", "column": "Employee ID"}
```

Use safe `sheet_id` and column letters whenever practical. Do not commit policies containing confidential worksheet titles or labels to Git.

## Excluding rows, columns, or worksheets

A worksheet-only exclusion removes an entire worksheet:

```json
{
  "sheet_id": "worksheet-003"
}
```

To remove selected columns or rows, set `allow_structural_changes` to `true` explicitly:

```json
{
  "allow_structural_changes": true,
  "exclusions": [
    {"sheet_id": "worksheet-001", "columns": ["D", "F"]},
    {"sheet_id": "worksheet-002", "rows": [18, 19]}
  ]
}
```

Row and column removal can break formulas, tables, charts, named ranges, and external references. The tool records a warning rather than attempting to repair all Excel relationships. Inspect the output manually.

## Formula, hyperlink, comment, name, and metadata behavior

| Content type | Safe behavior |
| --- | --- |
| Sensitive formula | Blocks unless `formula_action` is explicitly `remove`; then clears the formula cell |
| Non-sensitive formula | Preserved as stored; not recalculated |
| Sensitive hyperlink | Removed according to `hyperlink_action` |
| Sensitive comment | Removed according to `comment_action` |
| All comments/links | Removed when the policy uses `remove_all` |
| Sensitive defined name | Removed according to `defined_name_action` |
| Sensitive metadata | Removed according to `metadata_action` |
| Hidden/very-hidden sheet | Scanned and sanitized like a visible sheet unless explicitly excluded |

Cell-level value transformations preserve formatting where feasible. They can change the cell's value type because replacing a sensitive number or date with a safe marker cannot preserve the original value semantics.

## Understanding the sanitization audit

The audit contains no raw workbook values. It provides:

- counts and safe locations of transformations;
- category and action for each transformation;
- original and sanitized worksheet row/column counts and visibility;
- warnings about exclusions or unexpected structural changes;
- unresolved findings from the post-sanitization scan;
- an explicit statement that the tool cannot declare the output safe to share.

When `validation_passed` is `false`, do not share the output. Review the unresolved risks, update the policy if appropriate, rerun on the original workbook, and repeat validation.

When `validation_passed` is `true`, still complete the manual review checklist below.

## Manual review checklist

Before any external sharing or AI use:

1. Review both scan reports and sanitization audit reports locally.
2. Confirm all visible, hidden, and very-hidden worksheets were handled as intended.
3. Resolve every warning, `manual_review` item, and unresolved privacy risk.
4. Verify sensitive headers, formulas, links, comments, defined names, metadata, charts, images, embedded objects, macros, and external connections.
5. Confirm pseudonyms preserve only the relationships that are necessary for the intended use.
6. Confirm exclusions did not break formulas, tables, named ranges, totals, charts, or business logic.
7. Open the sanitized workbook independently and inspect representative records and calculations.
8. Confirm the output contains no unexpected personal, confidential, credential, system, or business-reference content.
9. Obtain required owner, privacy, legal, security, and business approval.
10. Do not describe the sanitized workbook as automatically safe to share.

## Testing

Tests create synthetic workbooks only in pytest-managed temporary directories.

```bash
python -m pytest
```

Coverage includes scans, hidden sheets, identifiers, formulas, comments, links, metadata, defined names, masking, pseudonymization, generalization, exclusions, source immutability, audit safety, CLI behavior, and conservative failure behavior.

## Limitations

- Pattern and contextual detection can produce false positives and false negatives.
- Personal names, unstructured free text, organization-specific identifiers, and business references cannot be classified perfectly.
- Images, charts, embedded objects, macros, encrypted workbooks, external connections, and unsupported workbook formats cannot be fully inspected or safely transformed in all cases.
- Formula results are not recalculated. Sensitive formulas must be removed explicitly.
- Structural deletions can affect dependent workbook features and require manual verification.
- The scanner cannot prove the absence of sensitive data.
- The sanitizer cannot guarantee that a workbook is safe to share.

## Troubleshooting

### `Operation failed safely. No workbook content was displayed.`

The command intentionally hides implementation exceptions because library errors can contain workbook data. Check locally that:

- the input exists and uses a supported OOXML extension;
- the output is a different path and has the same extension;
- the policy is valid JSON with `"version": 1` and `"approved": true`;
- every detected category is covered by a rule, excluded location, or an explicitly conservative `uncertain_action`;
- sensitive formulas use `"formula_action": "remove"` if they should be removed;
- row/column exclusions include `"allow_structural_changes": true`.

### Sanitization is blocked

This is expected when the policy fails closed. Run a scan, review the safe report, then add an intentional policy rule or choose a conservative removal/exclusion. Do not switch `unmatched_action` to `allow` merely to force completion without reviewing the findings.

### Validation reports unresolved risks

Treat the output as not ready for sharing. Review the audit, adjust the policy against the original workbook, rerun sanitization, and inspect the new output. Some items require manual handling because they cannot be transformed safely.

## Project layout

```text
scanner.py                                # Local scan/sanitize CLI
privacy_scanner/detector.py               # Detection and safe finding models
privacy_scanner/reporter.py               # Value-free scan reports
privacy_scanner/sanitizer.py              # Explicit copy-based sanitization/audits
examples/sanitization-policy.example.json # Local policy template
tests/                                    # Synthetic-only automated tests
```
