"""Explicit, local, non-destructive Excel workbook sanitization.

Policies are deliberately opt-in. This module keeps pseudonym mappings only in
memory for one run and emits audit metadata without source workbook values.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import tempfile
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from .detector import (
    MATCH_PATTERNS,
    SUPPORTED_EXTENSIONS,
    Finding,
    ProgressCallback,
    ScanConfig,
    _scan_loaded_workbook,
    match_spans,
)


VALUE_ACTIONS = {"mask", "pseudonymize", "generalize", "remove"}
FORMULA_ACTIONS = {"remove", "block"}
CONTENT_ACTIONS = {"remove_sensitive", "remove_all", "block"}
UNCERTAIN_ACTIONS = {"block", "remove", "allow"}


class SanitizationError(Exception):
    """A safe, value-free sanitization failure."""


class PolicyError(SanitizationError):
    """A policy is invalid, incomplete, or insufficiently explicit."""


class SanitizationBlocked(SanitizationError):
    """Sanitization was blocked to avoid an unsafe or unapproved operation."""


@dataclass(frozen=True)
class PolicyRule:
    """One category rule with location selectors and a cell or match scope."""

    category: str
    action: str
    sheet_id: str | None = None
    worksheet: str | None = None
    column: str | None = None
    scope: str = "cell"


@dataclass(frozen=True)
class Exclusion:
    """A local structural exclusion using a safe ID or a local sheet name."""

    sheet_id: str | None = None
    worksheet: str | None = None
    columns: tuple[str, ...] = ()
    rows: tuple[int, ...] = ()


@dataclass(frozen=True)
class SanitizationPolicy:
    """Validated, explicit sanitization settings loaded from local JSON."""

    rules: tuple[PolicyRule, ...]
    exclusions: tuple[Exclusion, ...]
    uncertain_action: str = "block"
    unmatched_action: str = "block"
    formula_action: str = "block"
    hyperlink_action: str = "remove_sensitive"
    comment_action: str = "remove_sensitive"
    metadata_action: str = "remove_sensitive"
    defined_name_action: str = "remove_sensitive"
    allow_structural_changes: bool = False


@dataclass(frozen=True)
class AuditEntry:
    """A value-free record of a transformation or a structural operation."""

    category: str
    action: str
    source: str
    sheet_id: str | None
    location: str
    scope: str | None = None

    def to_dict(self) -> dict[str, object]:
        return {
            "category": self.category,
            "action": self.action,
            "source": self.source,
            "sheet_id": self.sheet_id,
            "location": self.location,
            **({"scope": self.scope} if self.scope else {}),
        }


@dataclass(frozen=True)
class SanitizationResult:
    """Safe outcome metadata. It intentionally excludes paths and source values."""

    sanitized_at: str
    workbook_type: str
    transformations: tuple[AuditEntry, ...]
    warnings: tuple[str, ...]
    original_structure: tuple[dict[str, object], ...]
    sanitized_structure: tuple[dict[str, object], ...]
    unresolved_findings: tuple[Finding, ...]
    validation_passed: bool

    def to_dict(self) -> dict[str, object]:
        counts = Counter(f"{entry.category}:{entry.action}" for entry in self.transformations)
        return {
            "audit_version": 1,
            "sanitized_at": self.sanitized_at,
            "workbook_type": self.workbook_type,
            "validation_passed": self.validation_passed,
            "safe_to_share": False,
            "safe_to_share_notice": "This tool cannot determine that a sanitized workbook is safe to share.",
            "transformation_count": len(self.transformations),
            "transformation_counts": dict(sorted(counts.items())),
            "transformations": [entry.to_dict() for entry in self.transformations],
            "warnings": list(self.warnings),
            "original_structure": list(self.original_structure),
            "sanitized_structure": list(self.sanitized_structure),
            "unresolved_privacy_risks": [finding.to_dict() for finding in self.unresolved_findings],
        }


def conservative_policy() -> SanitizationPolicy:
    """Return the explicit CLI opt-in policy for a conservative first pass.

    This policy has no persistent mappings, fails closed for unmatched findings,
    removes uncertain content and related workbook features, and still requires
    the caller to review the audit before any sharing.
    """
    rules = (
        ("personal_name", "pseudonymize"),
        ("email_address", "pseudonymize"),
        ("phone_number", "mask"),
        ("nik", "generalize"),
        ("npwp", "generalize"),
        ("employee_identifier", "pseudonymize"),
        ("organizational_identifier", "pseudonymize"),
        ("internal_url", "remove"),
        ("network_path", "remove"),
        ("credential_or_secret", "remove"),
        ("internal_system_reference", "remove"),
        ("confidential_business_reference", "remove"),
    )
    return SanitizationPolicy(
        rules=tuple(PolicyRule(category, action) for category, action in rules),
        exclusions=(),
        uncertain_action="remove",
        unmatched_action="block",
        formula_action="remove",
        hyperlink_action="remove_all",
        comment_action="remove_all",
        metadata_action="remove_all",
        defined_name_action="remove_all",
        allow_structural_changes=False,
    )


def load_policy(path: str | Path) -> SanitizationPolicy:
    """Load a local JSON policy and require an explicit approval flag."""
    try:
        document = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise PolicyError("Unable to load a valid local sanitization policy.") from exc
    if not isinstance(document, dict) or document.get("version") != 1 or document.get("approved") is not True:
        raise PolicyError("Policy must have version 1 and approved set to true.")
    if document.get("persistent_mapping"):
        raise PolicyError("Persistent pseudonym mappings are not supported.")

    rules_document = document.get("rules", [])
    if not isinstance(rules_document, list):
        raise PolicyError("Policy rules must be a list.")
    rules: list[PolicyRule] = []
    for item in rules_document:
        if not isinstance(item, dict):
            raise PolicyError("Each policy rule must be an object.")
        category = item.get("category")
        action = item.get("action")
        if not isinstance(category, str) or not category or action not in VALUE_ACTIONS:
            raise PolicyError("Rules require a category and a supported value action.")
        sheet_id = _optional_string(item.get("sheet_id"))
        worksheet = _optional_string(item.get("worksheet"))
        column = _optional_string(item.get("column"))
        if sheet_id and worksheet:
            raise PolicyError("A rule may use sheet_id or worksheet, not both.")
        if column and not _valid_column_reference(column):
            raise PolicyError("Rule column must be an Excel column letter or a header label.")
        scope = item.get("scope", "cell")
        if scope not in ("cell", "match") or (scope == "match" and category not in MATCH_PATTERNS):
            raise PolicyError("Match scope is only supported for email, phone, NIK, and NPWP rules.")
        rules.append(PolicyRule(category, action, sheet_id, worksheet, column, scope))

    exclusions_document = document.get("exclusions", [])
    if not isinstance(exclusions_document, list):
        raise PolicyError("Policy exclusions must be a list.")
    exclusions: list[Exclusion] = []
    for item in exclusions_document:
        if not isinstance(item, dict):
            raise PolicyError("Each exclusion must be an object.")
        sheet_id = _optional_string(item.get("sheet_id"))
        worksheet = _optional_string(item.get("worksheet"))
        if sheet_id and worksheet:
            raise PolicyError("An exclusion may use sheet_id or worksheet, not both.")
        columns = item.get("columns", [])
        rows = item.get("rows", [])
        if not isinstance(columns, list) or not isinstance(rows, list):
            raise PolicyError("Exclusion columns and rows must be lists.")
        if not all(isinstance(column, str) and _valid_column_reference(column) for column in columns):
            raise PolicyError("Exclusion columns must be column letters or header labels.")
        if not all(isinstance(row, int) and row > 0 for row in rows):
            raise PolicyError("Exclusion rows must be positive integers.")
        if not sheet_id and not worksheet:
            raise PolicyError("An exclusion must identify a worksheet.")
        if not columns and not rows:
            # A worksheet-only exclusion is explicit and removes the sheet.
            exclusions.append(Exclusion(sheet_id, worksheet))
        else:
            exclusions.append(Exclusion(sheet_id, worksheet, tuple(columns), tuple(rows)))

    uncertain_action = document.get("uncertain_action", "block")
    unmatched_action = document.get("unmatched_action", "block")
    formula_action = document.get("formula_action", "block")
    for action, supported, label in (
        (uncertain_action, UNCERTAIN_ACTIONS, "uncertain_action"),
        (unmatched_action, {"block", "allow"}, "unmatched_action"),
        (formula_action, FORMULA_ACTIONS, "formula_action"),
        (document.get("hyperlink_action", "remove_sensitive"), CONTENT_ACTIONS, "hyperlink_action"),
        (document.get("comment_action", "remove_sensitive"), CONTENT_ACTIONS, "comment_action"),
        (document.get("metadata_action", "remove_sensitive"), CONTENT_ACTIONS, "metadata_action"),
        (document.get("defined_name_action", "remove_sensitive"), CONTENT_ACTIONS, "defined_name_action"),
    ):
        if action not in supported:
            raise PolicyError(f"Policy {label} is not supported.")

    return SanitizationPolicy(
        rules=tuple(rules),
        exclusions=tuple(exclusions),
        uncertain_action=uncertain_action,
        unmatched_action=unmatched_action,
        formula_action=formula_action,
        hyperlink_action=document.get("hyperlink_action", "remove_sensitive"),
        comment_action=document.get("comment_action", "remove_sensitive"),
        metadata_action=document.get("metadata_action", "remove_sensitive"),
        defined_name_action=document.get("defined_name_action", "remove_sensitive"),
        allow_structural_changes=document.get("allow_structural_changes", False) is True,
    )


def sanitize_workbook(
    input_path: str | Path,
    output_path: str | Path,
    policy: SanitizationPolicy,
    progress: ProgressCallback | None = None,
) -> SanitizationResult:
    """Create a sanitized copy, rescan it, and return value-free audit metadata.

    The original is never saved. The output is first written to a temporary file
    in the output directory and atomically replaced only after it can be opened.
    """
    source = Path(input_path)
    destination = Path(output_path)
    _validate_paths(source, destination)
    _notify(progress, "Opening source workbook for copy-based sanitization.")
    workbook = load_workbook(
        source,
        read_only=False,
        data_only=False,
        keep_vba=source.suffix.lower() in {".xlsm", ".xltm"},
    )
    temporary_path: Path | None = None
    try:
        _notify(progress, "Starting pre-sanitization privacy scan.")
        before_scan = _scan_loaded_workbook(workbook, source.suffix.lower(), ScanConfig(), progress)
        stable_sheet_ids = {id(worksheet): f"worksheet-{index:03d}" for index, worksheet in enumerate(workbook.worksheets, 1)}
        original_structure = _structure_snapshot(workbook, stable_sheet_ids)
        sheet_lookup = {f"worksheet-{index:03d}": worksheet for index, worksheet in enumerate(workbook.worksheets, 1)}
        _validate_exclusions(policy, sheet_lookup)
        excluded = _excluded_coordinates(policy, sheet_lookup)
        transformations: list[AuditEntry] = []
        warnings: list[str] = []
        pseudonyms: dict[tuple[str, str], str] = {}
        counters: defaultdict[str, int] = defaultdict(int)

        _notify(progress, "Applying approved value and content transformations.")
        generated_cells = _apply_finding_actions(
            workbook,
            before_scan.findings,
            policy,
            sheet_lookup,
            excluded,
            pseudonyms,
            counters,
            transformations,
            warnings,
        )
        _notify(progress, "Applying approved worksheet, row, and column exclusions.")
        _apply_structural_exclusions(workbook, policy, sheet_lookup, transformations, warnings)
        _notify(progress, "Removing approved workbook-level content.")
        _remove_all_requested_content(workbook, policy, transformations)
        sanitized_structure = _structure_snapshot(workbook, stable_sheet_ids)
        output_sheet_ids = {id(sheet): f"worksheet-{index:03d}" for index, sheet in enumerate(workbook.worksheets, 1)}
        generated_values = {
            (output_sheet_ids[id(cell.parent)], cell.coordinate): value
            for cell, value in generated_cells.items()
            if id(cell.parent) in output_sheet_ids and cell.parent[cell.coordinate] is cell
        }

        _notify(progress, "Saving a separate sanitized workbook copy locally.")
        temporary_path = _temporary_output_path(destination)
        workbook.save(temporary_path)
    except Exception:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)
        raise
    finally:
        workbook.close()

    try:
        # Confirm the saved copy is readable before it replaces a requested output.
        _notify(progress, "Running post-sanitization validation scan.")
        saved_workbook = load_workbook(temporary_path, data_only=False)
        try:
            post_scan = _scan_loaded_workbook(
                saved_workbook, destination.suffix.lower(), ScanConfig(), progress, generated_values=generated_values
            )
        finally:
            saved_workbook.close()
        unresolved = [finding for finding in post_scan.findings if finding.source != "column_header"]
        validation_passed = not unresolved
        _notify(progress, "Comparing workbook structure and validation findings.")
        if unresolved:
            warnings.append("Post-sanitization scanning found unresolved privacy risks requiring manual review.")
        warnings.extend(_compare_structure(original_structure, sanitized_structure, policy))
        os.replace(temporary_path, destination)
        temporary_path = None
        result = SanitizationResult(
            sanitized_at=datetime.now(timezone.utc).isoformat(timespec="seconds"),
            workbook_type=destination.suffix.lower(),
            transformations=tuple(transformations),
            warnings=tuple(dict.fromkeys(warnings)),
            original_structure=tuple(original_structure),
            sanitized_structure=tuple(sanitized_structure),
            unresolved_findings=tuple(unresolved),
            validation_passed=validation_passed,
        )
        _notify(progress, "Sanitization and validation completed locally.")
        return result
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def _notify(progress: ProgressCallback | None, message: str) -> None:
    """Emit progress messages that contain no workbook content."""
    if progress:
        progress(message)


def write_audit_report(result: SanitizationResult, output_workbook: str | Path) -> tuple[Path, Path]:
    """Write JSON and Markdown audit reports beside a sanitized output file."""
    output = Path(output_workbook)
    json_path = output.with_suffix(".audit.json")
    markdown_path = output.with_suffix(".audit.md")
    with json_path.open("w", encoding="utf-8") as audit_file:
        json.dump(result.to_dict(), audit_file, indent=2, sort_keys=True)
        audit_file.write("\n")
    markdown_path.write_text(_render_audit_markdown(result), encoding="utf-8")
    return json_path, markdown_path


def _apply_finding_actions(
    workbook: Any,
    findings: Iterable[Finding],
    policy: SanitizationPolicy,
    sheet_lookup: dict[str, Any],
    excluded: dict[str, dict[str, set[int]]],
    pseudonyms: dict[tuple[str, str], str],
    counters: defaultdict[str, int],
    transformations: list[AuditEntry],
    warnings: list[str],
) -> dict[Any, str]:
    """Apply only approved rules; block on unknown sensitive content by default."""
    cell_actions: defaultdict[tuple[str, str], list[tuple[Finding, str, str]]] = defaultdict(list)
    for finding in findings:
        if finding.source == "column_header":
            continue  # Headers are retained by design; their labels contain no matched value.
        worksheet = sheet_lookup.get(finding.sheet_id) if finding.sheet_id else None
        if _finding_is_excluded(finding, excluded):
            continue
        rule = _matching_rule(policy, finding, worksheet)
        action = rule.action if rule else None
        scope = rule.scope if rule else "cell"
        if finding.manual_review and policy.uncertain_action != "allow":
            if policy.uncertain_action == "block":
                raise SanitizationBlocked("Manual-review finding requires an explicit conservative policy action.")
            action = "remove"
            scope = "cell"
        if action is None:
            if policy.unmatched_action == "block":
                raise SanitizationBlocked("Sensitive content is not covered by the approved policy.")
            warnings.append("The policy explicitly allowed one or more unmatched findings; manual review is required.")
            continue

        if finding.source == "formula":
            if policy.formula_action == "block":
                raise SanitizationBlocked("A sensitive formula requires formula_action set to remove.")
            cell = worksheet[finding.location]
            cell.value = None
            transformations.append(_entry(finding, "remove"))
            continue
        if finding.source == "hyperlink":
            _apply_related_content_action(worksheet, finding, policy.hyperlink_action, "hyperlink", transformations)
            continue
        if finding.source == "comment":
            _apply_related_content_action(worksheet, finding, policy.comment_action, "comment", transformations)
            continue
        if finding.source == "defined_name":
            if policy.defined_name_action == "block":
                raise SanitizationBlocked("Sensitive defined names require an explicit removal policy.")
            if policy.defined_name_action != "remove_all":
                _remove_defined_name_by_position(workbook, finding.location)
                transformations.append(_entry(finding, "remove"))
            continue
        if finding.source == "workbook_metadata":
            if policy.metadata_action == "block":
                raise SanitizationBlocked("Sensitive workbook metadata requires an explicit removal policy.")
            if policy.metadata_action != "remove_all":
                _remove_metadata_by_location(workbook, finding.location)
                transformations.append(_entry(finding, "remove"))
            continue
        if finding.source != "cell_value" or worksheet is None:
            raise SanitizationBlocked("An unsupported sensitive workbook feature requires manual handling.")

        cell_actions[finding.sheet_id, finding.location].append((finding, action, scope))

    generated_cells = {}
    for (sheet_id, location), actions in cell_actions.items():
        cell = sheet_lookup[sheet_id][location]
        if _apply_cell_actions(cell, actions, pseudonyms, counters, transformations) and isinstance(cell.value, str):
            generated_cells[cell] = cell.value
    return generated_cells


def _apply_cell_actions(
    cell: Any,
    actions: list[tuple[Finding, str, str]],
    pseudonyms: dict[tuple[str, str], str],
    counters: defaultdict[str, int],
    transformations: list[AuditEntry],
) -> bool:
    """Transform the original once per cell. Return whether the entire value was replaced."""
    value = cell.value
    spans = []
    whole_cell = []
    for finding, action, scope in actions:
        matches = (
            match_spans(value, finding.category)
            if scope == "match" and isinstance(value, str) and not finding.context_only
            else ()
        )
        if matches:
            spans.extend((start, end, finding, action) for start, end in matches)
        else:
            whole_cell.append((finding, action))

    if whole_cell:
        precedence = {"pseudonymize": 0, "mask": 1, "generalize": 2, "remove": 3}
        finding, action = max(whole_cell, key=lambda item: precedence[item[1]])
        cell.value = _transform_value(value, finding.category, action, pseudonyms, counters)
        transformations.append(_entry(finding, action, "cell"))
        return True

    parts = []
    cursor = 0
    ordered = iter(sorted(spans, key=lambda span: (span[0], span[1])))
    span = next(ordered, None)
    recorded = set()
    while span is not None:
        start, end, finding, action = span
        following = next(ordered, None)
        overlap = following is not None and following[0] < end
        while following is not None and following[0] < end:
            end = max(end, following[1])
            following = next(ordered, None)
        parts.append(value[cursor:start])
        if overlap:
            parts.append("[REDACTED]")
            recorded.add(AuditEntry(
                "overlapping_identifiers", "mask", finding.source, finding.sheet_id, finding.location, "match"
            ))
        else:
            parts.append(_transform_value(value[start:end], finding.category, action, pseudonyms, counters) or "")
            recorded.add(_entry(finding, action, "match"))
        cursor = end
        span = following
    parts.append(value[cursor:])
    replacement = "".join(parts)
    if len(replacement) > 32_767:
        raise SanitizationBlocked("Redaction would exceed Excel's cell text limit and truncate evidence.")
    cell.value = replacement or None
    if cell.value is not None:
        cell.data_type = "s"  # Redaction can expose a leading '=' in originally literal text.
    transformations.extend(sorted(recorded, key=lambda entry: (entry.category, entry.action)))
    return False


def _apply_related_content_action(
    worksheet: Any, finding: Finding, configured_action: str, content_type: str, transformations: list[AuditEntry]
) -> None:
    if configured_action == "block":
        raise SanitizationBlocked("Sensitive related content requires an explicit removal policy.")
    if configured_action == "remove_all" or configured_action == "remove_sensitive":
        cell = worksheet[finding.location]
        if content_type == "hyperlink":
            cell.hyperlink = None
        else:
            cell.comment = None
        transformations.append(_entry(finding, "remove"))


def _remove_defined_name_by_position(workbook: Any, location: str) -> None:
    try:
        position = int(location.rsplit("-", 1)[1]) - 1
        name = list(workbook.defined_names)[position]
        del workbook.defined_names[name]
    except (IndexError, KeyError, ValueError) as exc:
        raise SanitizationBlocked("A sensitive defined name could not be safely removed.") from exc


def _remove_metadata_by_location(workbook: Any, location: str) -> None:
    if location.startswith("metadata:"):
        field_name = location.split(":", 1)[1]
        if not hasattr(workbook.properties, field_name):
            raise SanitizationBlocked("A sensitive metadata field could not be safely removed.")
        setattr(workbook.properties, field_name, None)
        return
    if location.startswith("custom-property-"):
        try:
            position = int(location.rsplit("-", 1)[1]) - 1
            property_ = list(workbook.custom_doc_props)[position]
            del workbook.custom_doc_props[property_.name]
        except (AttributeError, IndexError, KeyError, ValueError) as exc:
            raise SanitizationBlocked("A sensitive custom property could not be safely removed.") from exc
        return
    raise SanitizationBlocked("An unknown metadata location could not be safely removed.")


def _remove_all_requested_content(workbook: Any, policy: SanitizationPolicy, transformations: list[AuditEntry]) -> None:
    """Remove all requested comments, links, metadata, or names without logging content."""
    if policy.comment_action == "remove_all":
        for index, worksheet in enumerate(workbook.worksheets, 1):
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.comment:
                        cell.comment = None
                        transformations.append(AuditEntry("comment", "remove", "comment", f"worksheet-{index:03d}", cell.coordinate))
    if policy.hyperlink_action == "remove_all":
        for index, worksheet in enumerate(workbook.worksheets, 1):
            for row in worksheet.iter_rows():
                for cell in row:
                    if cell.hyperlink:
                        cell.hyperlink = None
                        transformations.append(AuditEntry("hyperlink", "remove", "hyperlink", f"worksheet-{index:03d}", cell.coordinate))
    if policy.metadata_action == "remove_all":
        for field_name in ("title", "subject", "creator", "keywords", "description", "category", "lastModifiedBy"):
            setattr(workbook.properties, field_name, None)
        for property_ in list(getattr(workbook, "custom_doc_props", ())):
            del workbook.custom_doc_props[property_.name]
        transformations.append(AuditEntry("workbook_metadata", "remove", "workbook_metadata", None, "all-standard-properties"))
    if policy.defined_name_action == "remove_all":
        count = len(workbook.defined_names)
        workbook.defined_names.clear()
        if count:
            transformations.append(AuditEntry("defined_name", "remove", "defined_name", None, "all-defined-names"))


def _apply_structural_exclusions(
    workbook: Any,
    policy: SanitizationPolicy,
    sheet_lookup: dict[str, Any],
    transformations: list[AuditEntry],
    warnings: list[str],
) -> None:
    for exclusion in policy.exclusions:
        worksheet_id, worksheet = _resolve_exclusion_worksheet(exclusion, sheet_lookup)
        if not exclusion.columns and not exclusion.rows:
            if len(workbook.worksheets) == 1:
                raise SanitizationBlocked("The only worksheet cannot be excluded.")
            workbook.remove(worksheet)
            transformations.append(AuditEntry("worksheet", "exclude", "worksheet", worksheet_id, "worksheet"))
            warnings.append("A worksheet was excluded; formulas, names, and external references require manual review.")
            continue
        if not policy.allow_structural_changes:
            raise SanitizationBlocked("Row or column exclusion requires allow_structural_changes set to true.")
        columns = sorted({_column_number(worksheet, column) for column in exclusion.columns}, reverse=True)
        for column in columns:
            worksheet.delete_cols(column)
            transformations.append(AuditEntry("column", "exclude", "column", worksheet_id, f"column-{column}"))
        for row in sorted(set(exclusion.rows), reverse=True):
            worksheet.delete_rows(row)
            transformations.append(AuditEntry("row", "exclude", "row", worksheet_id, f"row-{row}"))
        warnings.append("Row or column deletion can affect formulas, names, tables, and external references; manual review is required.")


def _matching_rule(policy: SanitizationPolicy, finding: Finding, worksheet: Any | None) -> PolicyRule | None:
    for rule in policy.rules:
        if rule.category != finding.category:
            continue
        if rule.sheet_id and rule.sheet_id != finding.sheet_id:
            continue
        if rule.worksheet and (worksheet is None or rule.worksheet != worksheet.title):
            continue
        if rule.column:
            if worksheet is None or not _finding_in_column(finding, worksheet, rule.column):
                continue
        return rule
    return None


def _finding_in_column(finding: Finding, worksheet: Any, column: str) -> bool:
    try:
        column_letter, _ = coordinate_from_string(finding.location)
    except (TypeError, ValueError):
        return False
    return _column_number(worksheet, column) == column_index_from_string(column_letter)


def _transform_value(
    value: object,
    category: str,
    action: str,
    pseudonyms: dict[tuple[str, str], str],
    counters: defaultdict[str, int],
) -> object:
    if action == "remove":
        return None
    if action == "mask":
        return f"[MASKED:{category.upper()}]" if isinstance(value, str) else None
    if action == "generalize":
        labels = {
            "email_address": "[EMAIL]",
            "phone_number": "[PHONE]",
            "nik": "[NATIONAL_IDENTIFIER]",
            "npwp": "[TAX_IDENTIFIER]",
            "personal_name": "[PERSON]",
            "employee_identifier": "[EMPLOYEE_IDENTIFIER]",
        }
        return labels.get(category, "[GENERALIZED]")
    if action == "pseudonymize":
        key = (category, str(value))
        if key not in pseudonyms:
            counters[category] += 1
            pseudonyms[key] = f"{category.upper()}-{counters[category]:04d}"
        return pseudonyms[key]
    raise PolicyError("Unsupported value transformation action.")


def _excluded_coordinates(policy: SanitizationPolicy, sheet_lookup: dict[str, Any]) -> dict[str, dict[str, set[int]]]:
    excluded: dict[str, dict[str, set[int]]] = defaultdict(lambda: {"rows": set(), "columns": set(), "sheet": set()})
    for exclusion in policy.exclusions:
        sheet_id, worksheet = _resolve_exclusion_worksheet(exclusion, sheet_lookup)
        if not exclusion.columns and not exclusion.rows:
            excluded[sheet_id]["sheet"].add(1)
        excluded[sheet_id]["columns"].update(_column_number(worksheet, column) for column in exclusion.columns)
        excluded[sheet_id]["rows"].update(exclusion.rows)
    return excluded


def _finding_is_excluded(finding: Finding, excluded: dict[str, dict[str, set[int]]]) -> bool:
    if not finding.sheet_id or finding.sheet_id not in excluded:
        return False
    scope = excluded[finding.sheet_id]
    if scope["sheet"]:
        return True
    try:
        column_letter, row = coordinate_from_string(finding.location)
    except (TypeError, ValueError):
        return False
    return row in scope["rows"] or column_index_from_string(column_letter) in scope["columns"]


def _validate_exclusions(policy: SanitizationPolicy, sheet_lookup: dict[str, Any]) -> None:
    for exclusion in policy.exclusions:
        _resolve_exclusion_worksheet(exclusion, sheet_lookup)


def _resolve_exclusion_worksheet(exclusion: Exclusion, sheet_lookup: dict[str, Any]) -> tuple[str, Any]:
    if exclusion.sheet_id:
        worksheet = sheet_lookup.get(exclusion.sheet_id)
        if worksheet is None:
            raise PolicyError("An exclusion references an unknown worksheet ID.")
        return exclusion.sheet_id, worksheet
    for sheet_id, worksheet in sheet_lookup.items():
        if worksheet.title == exclusion.worksheet:
            return sheet_id, worksheet
    raise PolicyError("An exclusion references an unknown worksheet.")


def _column_number(worksheet: Any, column: str) -> int:
    if column.isalpha() and len(column) <= 3:
        return column_index_from_string(column.upper())
    for cell in worksheet[1]:
        if cell.value == column:
            return cell.column
    raise PolicyError("A policy references an unknown column.")


def _valid_column_reference(column: str) -> bool:
    return bool(column.strip())


def _optional_string(value: object) -> str | None:
    if value is None:
        return None
    if not isinstance(value, str) or not value:
        raise PolicyError("Optional policy selectors must be non-empty strings.")
    return value


def _entry(finding: Finding, action: str, scope: str | None = None) -> AuditEntry:
    return AuditEntry(finding.category, action, finding.source, finding.sheet_id, finding.location, scope)


def _validate_paths(source: Path, destination: Path) -> None:
    if source.suffix.lower() not in SUPPORTED_EXTENSIONS or destination.suffix.lower() not in SUPPORTED_EXTENSIONS:
        raise PolicyError("Input and output must be supported OOXML workbook types.")
    if not source.is_file():
        raise PolicyError("Input workbook was not found.")
    if source.suffix.lower() != destination.suffix.lower():
        raise PolicyError("Input and output workbook types must match to preserve features safely.")
    if source.resolve() == destination.resolve():
        raise PolicyError("Sanitized output must use a different path from the original workbook.")
    destination.parent.mkdir(parents=True, exist_ok=True)


def _temporary_output_path(destination: Path) -> Path:
    handle = tempfile.NamedTemporaryFile(
        prefix=f".{destination.stem}-",
        suffix=destination.suffix,
        dir=destination.parent,
        delete=False,
    )
    handle.close()
    return Path(handle.name)


def _structure_snapshot(workbook: Any, stable_sheet_ids: dict[int, str] | None = None) -> list[dict[str, object]]:
    return [
        {
            "sheet_id": (stable_sheet_ids or {}).get(id(worksheet), f"worksheet-{index:03d}"),
            "visibility": worksheet.sheet_state,
            "rows": worksheet.max_row,
            "columns": worksheet.max_column,
        }
        for index, worksheet in enumerate(workbook.worksheets, 1)
    ]


def _compare_structure(
    original: list[dict[str, object]], sanitized: list[dict[str, object]], policy: SanitizationPolicy
) -> list[str]:
    if original == sanitized:
        return []
    if policy.exclusions:
        return ["Workbook structure changed as explicitly requested by the exclusion policy; manually verify references and formatting."]
    return ["Workbook structure changed unexpectedly; manually review the sanitized copy before any use."]


def _render_audit_markdown(result: SanitizationResult) -> str:
    lines = [
        "# Excel Sanitization Audit",
        "",
        "> This audit contains locations and actions, never raw workbook values.",
        "> **No automatic safety declaration:** this tool cannot determine that a sanitized workbook is safe to share.",
        "",
        "## Validation",
        "",
        f"- Post-sanitization validation passed: {'Yes' if result.validation_passed else 'No'}",
        f"- Transformations: {len(result.transformations)}",
        f"- Unresolved privacy risks: {len(result.unresolved_findings)}",
        "",
        "## Transformations",
        "",
    ]
    if result.transformations:
        lines.extend(["| Worksheet | Location | Source | Category | Action | Scope |", "| --- | --- | --- | --- | --- | --- |"])
        for entry in result.transformations:
            lines.append(f"| {entry.sheet_id or 'workbook'} | {entry.location} | {entry.source} | {entry.category} | {entry.action} | {entry.scope or '—'} |")
    else:
        lines.append("No transformations were recorded.")
    lines.extend(["", "## Unresolved privacy risks", ""])
    if result.unresolved_findings:
        lines.extend(["| Worksheet | Location | Source | Category | Severity | Confidence | Manual review |", "| --- | --- | --- | --- | --- | --- | --- |"])
        for finding in result.unresolved_findings:
            lines.append(f"| {finding.sheet_id or 'workbook'} | {finding.location} | {finding.source} | {finding.category} | {finding.severity} | {finding.confidence} | {'Yes' if finding.manual_review else 'No'} |")
    else:
        lines.append("No rule-based unresolved risks were found; manual review is still required.")
    lines.extend(["", "## Structure comparison", ""])
    lines.extend(["| Worksheet | Original rows | Original columns | Sanitized rows | Sanitized columns |", "| --- | ---: | ---: | ---: | ---: |"])
    original_by_id = {item["sheet_id"]: item for item in result.original_structure}
    sanitized_by_id = {item["sheet_id"]: item for item in result.sanitized_structure}
    for sheet_id in sorted(set(original_by_id) | set(sanitized_by_id)):
        before = original_by_id.get(sheet_id)
        after = sanitized_by_id.get(sheet_id)
        lines.append(
            f"| {sheet_id} | {before['rows'] if before else 'excluded'} | "
            f"{before['columns'] if before else 'excluded'} | {after['rows'] if after else 'excluded'} | "
            f"{after['columns'] if after else 'excluded'} |"
        )
    lines.extend(["", "## Warnings", ""])
    lines.extend(f"- {warning}" for warning in result.warnings) if result.warnings else lines.append("- None recorded.")
    lines.append("")
    return "\n".join(lines)
