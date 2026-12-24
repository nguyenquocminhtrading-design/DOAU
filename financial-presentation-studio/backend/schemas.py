from decimal import Decimal
from typing import Any, Literal

from pydantic import BaseModel, Field


class ExcelMapRequest(BaseModel):
    sheet: str
    field: str
    row: int = Field(gt=0)
    column: int = Field(gt=0)
    record: str | None = None


class ExcelReconciliationRule(BaseModel):
    kind: Literal[
        "duplicate_indicator_period",
        "balance_sheet",
        "detail_total",
        "unit_consistency",
    ]
    fields: list[str]
    tolerance: Decimal = Decimal("0")
    expectedUnit: str | None = None


class ExcelValidationIssue(BaseModel):
    severity: Literal["error", "warning"]
    code: str
    message: str
    sheet: str
    cell: str


class ExcelValidationRequest(BaseModel):
    mappings: list[ExcelMapRequest]
    reconciliation: list[ExcelReconciliationRule] = []


class ExcelValidationResponse(BaseModel):
    valid: bool
    sourceId: str
    sourceHash: str
    values: dict[str, str]
    issues: list[ExcelValidationIssue]


class RefreshDataRequest(BaseModel):
    sourceId: str
    mappings: list[ExcelMapRequest]
    apply: bool = False
    reconciliation: list[ExcelReconciliationRule] = []


class RefreshDataChange(BaseModel):
    elementId: str
    field: str
    oldValue: str | None
    newValue: str
    preserved: bool


class RefreshDataResponse(BaseModel):
    sourceHash: str
    applied: bool
    changes: list[RefreshDataChange]


class VersionRequest(BaseModel):
    name: str
    note: str = ""


class CloneProjectRequest(BaseModel):
    name: str
    period: str | None = None


class ComponentRequest(BaseModel):
    name: str
    elements: list[dict[str, Any]]


class ComponentInsertRequest(BaseModel):
    slideIndex: int = Field(ge=0)
