from __future__ import annotations

from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from schemas import ExcelMapRequest, ExcelReconciliationRule, ExcelValidationIssue
from schemas import RefreshDataChange


def _issue(
    severity: str,
    code: str,
    message: str,
    mapping: ExcelMapRequest,
    cell: str,
) -> ExcelValidationIssue:
    return ExcelValidationIssue(
        severity=severity,
        code=code,
        message=message,
        sheet=mapping.sheet,
        cell=cell,
    )


def validate_excel_source(
    source_id: str,
    source_hash: str,
    path: Path,
    mappings: list[ExcelMapRequest],
    reconciliation: list[ExcelReconciliationRule] | None = None,
) -> tuple[dict[str, str], list[ExcelValidationIssue]]:
    values: dict[str, str] = {}
    issues: list[ExcelValidationIssue] = []
    cached_workbook = load_workbook(path, data_only=True, read_only=True)
    formula_workbook = load_workbook(path, data_only=False, read_only=True)
    seen_fields: set[tuple[str | None, str]] = set()
    field_cells: dict[str, tuple[str, str]] = {}

    try:
        for mapping in mappings:
            cell = f"{get_column_letter(mapping.column)}{mapping.row}"
            value_key = f"{mapping.record}.{mapping.field}" if mapping.record else mapping.field
            field_cells[value_key] = (mapping.sheet, cell)
            if (mapping.record, mapping.field) in seen_fields:
                issues.append(
                    _issue(
                        "error",
                        "duplicate_mapping",
                        f"Trường {mapping.field} được map nhiều lần.",
                        mapping,
                        cell,
                    )
                )
            seen_fields.add((mapping.record, mapping.field))

            if mapping.sheet not in cached_workbook.sheetnames:
                issues.append(
                    _issue(
                        "error",
                        "sheet_not_found",
                        f"Không tìm thấy sheet {mapping.sheet}.",
                        mapping,
                        cell,
                    )
                )
                continue

            cached_cell = cached_workbook[mapping.sheet].cell(
                row=mapping.row,
                column=mapping.column,
            )
            formula_cell = formula_workbook[mapping.sheet].cell(
                row=mapping.row,
                column=mapping.column,
            )

            if formula_cell.data_type == "f" and cached_cell.value is None:
                issues.append(
                    _issue(
                        "error",
                        "formula_missing_cache",
                        "Công thức chưa có giá trị tính sẵn.",
                        mapping,
                        cell,
                    )
                )
                continue

            value = cached_cell.value
            if value is None:
                issues.append(
                    _issue(
                        "warning",
                        "blank_cell",
                        "Ô trống; giá trị sẽ hiển thị N/A.",
                        mapping,
                        cell,
                    )
                )
                continue

            if isinstance(value, str) and value.strip() == "-":
                issues.append(
                    _issue(
                        "warning",
                        "dash_cell",
                        "Dấu gạch được giữ riêng với ô trống.",
                        mapping,
                        cell,
                    )
                )
                continue

            if mapping.field in {"indicator", "period", "unit"}:
                values[value_key] = str(value).strip()
                continue

            if isinstance(value, bool):
                issues.append(
                    _issue(
                        "error",
                        "invalid_type",
                        "Giá trị boolean không hợp lệ cho dữ liệu tài chính.",
                        mapping,
                        cell,
                    )
                )
                continue

            try:
                decimal_value = Decimal(str(value))
            except (InvalidOperation, ValueError):
                issues.append(
                    _issue(
                        "error",
                        "invalid_type",
                        "Giá trị không phải số tài chính.",
                        mapping,
                        cell,
                    )
                )
                continue
            values[value_key] = str(decimal_value)
    finally:
        cached_workbook.close()
        formula_workbook.close()

    for rule in reconciliation or []:
        rule_issues = _validate_reconciliation(rule, values, field_cells)
        issues.extend(rule_issues)

    return values, issues


def _reconciliation_issue(
    rule: ExcelReconciliationRule,
    code: str,
    message: str,
    field_cells: dict[str, tuple[str, str]],
) -> ExcelValidationIssue:
    sheet, cell = field_cells.get(
        rule.fields[0],
        ("", "A1"),
    )
    return ExcelValidationIssue(
        severity="error",
        code=code,
        message=message,
        sheet=sheet,
        cell=cell,
    )


def _validate_reconciliation(
    rule: ExcelReconciliationRule,
    values: dict[str, str],
    field_cells: dict[str, tuple[str, str]],
) -> list[ExcelValidationIssue]:
    issues: list[ExcelValidationIssue] = []
    if rule.kind == "duplicate_indicator_period":
        if len(rule.fields) != 2:
            raise ValueError("duplicate_indicator_period requires indicator and period fields")
        records: dict[str, tuple[str, str]] = {}
        for key in values:
            parts = key.split(".", 1)
            if len(parts) != 2:
                continue
            record, field = parts
            if field not in rule.fields:
                continue
            record_values = records.setdefault(record, ("", ""))
            index = rule.fields.index(field)
            record_values_list = list(record_values)
            record_values_list[index] = values[key]
            records[record] = tuple(record_values_list)

        seen: set[tuple[str, str]] = set()
        for indicator, period in records.values():
            pair = (indicator, period)
            if pair in seen:
                issues.append(
                    _reconciliation_issue(
                        rule,
                        "duplicate_indicator_period",
                        "Trùng chỉ tiêu và kỳ.",
                        field_cells,
                    )
                    )
            seen.add(pair)
        return issues

    missing = [field for field in rule.fields if field not in values]
    if missing:
        issues.append(
            _reconciliation_issue(
                rule,
                "missing_reconciliation_field",
                f"Thiếu trường reconciliation: {', '.join(missing)}.",
                field_cells,
            )
        )
        return issues

    if rule.kind == "unit_consistency":
        unit_values = {values[field] for field in rule.fields}
        expected = rule.expectedUnit
        if (expected and unit_values != {expected}) or (not expected and len(unit_values) > 1):
            issues.append(
                _reconciliation_issue(
                    rule,
                    "unit_mismatch",
                    "Đơn vị không nhất quán.",
                    field_cells,
                )
            )
        return issues

    try:
        numbers = [Decimal(values[field]) for field in rule.fields]
    except (InvalidOperation, ValueError):
        issues.append(
            _reconciliation_issue(
                rule,
                "invalid_reconciliation_value",
                "Giá trị reconciliation không phải số.",
                field_cells,
            )
        )
        return issues

    lhs = numbers[0]
    rhs = sum(numbers[1:], Decimal("0"))
    if rule.kind == "balance_sheet":
        rhs = sum(numbers[1:], Decimal("0"))
        code = "balance_sheet_mismatch"
        message = "Tài sản khác Nợ phải trả cộng Vốn chủ."
    else:
        code = "detail_total_mismatch"
        message = "Tổng khác tổng chi tiết."

    if abs(lhs - rhs) > rule.tolerance:
        issues.append(
            _reconciliation_issue(rule, code, message, field_cells)
        )
    return issues


def build_refresh_changes(
    project: dict[str, Any],
    values: dict[str, str],
    apply: bool,
) -> tuple[dict[str, Any], list[RefreshDataChange]]:
    changes: list[RefreshDataChange] = []
    updated_project = project
    for slide in updated_project.get("slides", []):
        for element in slide.get("elements", []):
            binding = element.get("dataBinding")
            if not isinstance(binding, dict):
                continue
            field = binding.get("field")
            if not field or field not in values:
                continue
            old_value = element.get("text")
            new_value = values[field]
            preserved = bool(element.get("manualText", False))
            changes.append(
                RefreshDataChange(
                    elementId=element["id"],
                    field=field,
                    oldValue=None if old_value is None else str(old_value),
                    newValue=new_value,
                    preserved=preserved,
                )
            )
            if apply and not preserved:
                element["text"] = new_value
    return updated_project, changes
