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
- [Preserving evidence in Excel](#preserving-evidence-in-excel)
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

Pseudonym mappings exist only in process memory while each workbook is being processed. They are not written to a mapping file, report, or workbook metadata.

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

`--output` is optional. If it is omitted, reports are written beside the source workbook as:

```text
<workbook-name>-privacy-report.json
<workbook-name>-privacy-report.md
```

When supplied, `--output` may be:

- a directory, such as `/local/path/to/privacy-report`;
- a JSON file path, such as `/local/path/to/privacy-report.json`; or
- a Markdown file path, such as `/local/path/to/privacy-report.md`.

Both report formats are always written. For a directory output, the result is:

```text
/local/path/to/privacy-report/privacy-report.json
/local/path/to/privacy-report/privacy-report.md
```

Terminal output shows value-free progress phases, safe worksheet IDs, finding counts, local output paths, and generic completion or failure status. It does not print workbook contents. Scan completion always reports `Sharing status: UNDETERMINED` because a scan cannot determine that a workbook is safe to share.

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

Create a local policy template:

```bash
python scanner.py policy init
```

This writes `sanitization-policy.json` in the current directory. To choose another local path:

```bash
python scanner.py policy init --output "/local/path/to/policy.json"
```

The generated template is deliberately **unapproved** (`"approved": false`). Review and adapt it, then explicitly change that value to `true` before it can be used. The source template is also available at:

```text
examples/sanitization-policy.example.json
```

Then run:

```bash
python scanner.py sanitize \
  --input "/local/path/to/workbook.xlsx" \
  --policy "/local/path/to/policy.json" \
  --output "/local/path/to/workbook-sanitized.xlsx"
```

`--output` is optional. If it is omitted, the sanitizer creates a distinct copy beside the source workbook using this pattern:

```text
<workbook-name>-sanitized.<original-extension>
```

The output must have the same OOXML extension as the input and must be a different path. For example, the command creates:

```text
/local/path/to/workbook-sanitized.xlsx
/local/path/to/workbook-sanitized.audit.json
/local/path/to/workbook-sanitized.audit.md
```

### Sanitize a folder

```bash
python scanner.py sanitize \
  --input-dir "/local/path/to/workbooks" \
  --policy "/local/path/to/policy.json"
```

The command applies the same approved policy to each `.xlsx` file directly in the folder. It accepts uppercase extensions and skips Excel lock files whose names start with `~$`. To use the built-in policy, replace `--policy` and its path with `--use-conservative-policy`.

Each sanitized copy and its two audits go in the `sanitized` subfolder by default. Use `--output "/local/path/to/results"` to select a different output directory. Batch output requires a filesystem that supports hard links, which the command uses to preserve existing output workbooks and audits.

The batch continues after an individual workbook is blocked or fails. The summary reports how many copies passed validation, had unresolved risks, or were blocked or failed. Exit code `2` indicates a blocked or failed workbook or an input folder with no matching workbooks. Exit code `1` indicates unresolved risks with no blocked or failed workbooks. Exit code `0` means all output copies passed rule-based validation. Manually review each copy and its audit before sharing.

### Quick conservative first pass

If a reviewed custom policy is not available, an explicit built-in conservative policy can be selected instead of `--policy`:

```bash
python scanner.py sanitize \
  --input "/local/path/to/workbook.xlsx" \
  --use-conservative-policy
```

`--policy` and `--use-conservative-policy` are mutually exclusive. The conservative option removes uncertain findings, sensitive formulas, hyperlinks, comments, metadata, and defined names; pseudonymizes names, emails, and identifiers; masks or generalizes common personal identifiers; and blocks on unmatched findings. It does not delete rows, columns, or worksheets automatically and never persists pseudonym mappings.

This is a convenience option, not a safety guarantee. Read the audit and complete manual review before sharing anything externally.

The command returns:

- exit code `0` when the output rescans without unresolved rule-based risks. The CLI reports `Sharing status: UNDETERMINED`; manual review is still required and the workbook is not declared safe.
- exit code `1` when an output was created but post-sanitization validation found unresolved risks. The CLI reports `Sharing status: UNSAFE FOR EXTERNAL SHARING PENDING MANUAL REVIEW`; review the audit before doing anything with it;
- exit code `2` when the operation is blocked or fails safely. No workbook contents are printed.

## Preserving evidence in Excel

Use an evidence policy when a note needs to retain the sequence of events around a sensitive identifier. The synthetic note `Closed the ticket after operator@example.invalid confirmed.` becomes `Closed the ticket after EMAIL_ADDRESS-0001 confirmed.` The same matched address receives the same pseudonym within a run.

```bash
python scanner.py scan --input evidence.xlsx
python scanner.py policy init --evidence --output evidence-policy.json
```

Review the scan report and generated policy locally. Set `"approved": true` after choosing where surrounding text may be retained, then run the sanitizer.

```bash
python scanner.py sanitize --input evidence.xlsx --policy evidence-policy.json --output evidence-sanitized.xlsx
```

The evidence template uses `"scope": "match"` for email addresses, Indonesian phone numbers, NIK, and NPWP. Use the existing `sheet_id` and `column` selectors to limit a match rule to reviewed notes or timeline columns. Rules use the first matching entry, so put scoped rules before category-wide fallbacks. Omit `scope` or set it to `"cell"` to transform the whole value.

- Identifiers detected only from column context and non-text values use whole-cell transformations. If a whole-cell rule applies alongside match rules, the whole-cell transformation takes precedence. Overlapping identifiers covered by match rules receive one `[REDACTED]` marker.
- The template blocks uncertain and unmatched findings. Review those locations locally before deciding whether to remove the entire value or exclude a record. The audit shows whether a transformation affected a match or the whole cell and flags residual findings after saving.
- Review retained text and linked records for details that could identify people or disclose confidential information. The rules can miss names, indirect identifiers, and sensitive meaning in a narrative. The audit records transformations for review and provides no attestation of evidentiary integrity.

## Writing a sanitization policy

A policy is a local JSON file. It must include:

```json
{
  "version": 1,
  "approved": true
}
```

`"approved": true` is deliberately required. It records that a human intentionally approved sanitization before the command can create an output. The `policy init` template starts with this field set to `false` so it cannot be used without review.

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

The CLI prints value-free progress, the local sanitized-workbook and audit paths, and a generic preservation warning if the workbook library reports unsupported features. That warning is also recorded in the audit without copying the library's potentially sensitive message. The audit contains no raw workbook values. It provides:

- counts and safe locations of transformations;
- category, action, and scope for value transformations;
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
