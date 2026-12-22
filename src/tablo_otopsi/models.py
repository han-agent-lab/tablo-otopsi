"""Tablo Otopsi çekirdek veri modelleri ve hücre adres yardımcıları."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from enum import StrEnum
from typing import Any

_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")


class CellDataType(StrEnum):
    """Hücre değerinin temel veri tipi."""

    STRING = "string"
    NUMBER = "number"
    BOOLEAN = "boolean"
    ERROR = "error"
    DATE = "date"
    EMPTY = "empty"


class SheetVisibility(StrEnum):
    """Çalışma sayfasının görünürlük durumu."""

    VISIBLE = "visible"
    HIDDEN = "hidden"
    VERY_HIDDEN = "veryHidden"


class FindingSeverity(StrEnum):
    """Denetim bulgusunun önem seviyesi."""

    INFO = "info"
    LOW = "low"
    MEDIUM = "medium"
    HIGH = "high"
    CRITICAL = "critical"


class FindingCategory(StrEnum):
    """Denetim bulgusunun kategorisi."""

    HIDDEN_COLUMN = "hidden_column"
    HIDDEN_ROW = "hidden_row"
    HIDDEN_SHEET = "hidden_sheet"
    EXTERNAL_LINK = "external_link"
    MANUAL_OVERRIDE = "manual_override"
    FORMULA_DEVIATION = "formula_deviation"
    MAGIC_NUMBER = "magic_number"
    CIRCULAR_REFERENCE = "circular_reference"
    CACHED_VALUE_STALE = "cached_value_stale"
    VOLATILE_FUNCTION = "volatile_function"
    HARDCODED_THRESHOLD = "hardcoded_threshold"
    COMPLEX_CONDITION = "complex_condition"


class DiffReason(StrEnum):
    """Gölge çalıştırma (shadow replay) farkının kök nedeni."""

    MANUAL_OVERRIDE = "MANUAL_OVERRIDE"
    FORMULA_DEVIATION = "FORMULA_DEVIATION"
    CACHED_VALUE_STALE = "CACHED_VALUE_STALE"
    EXTERNAL_LINK_MISSING = "EXTERNAL_LINK_MISSING"
    FLOATING_POINT_DRIFT = "FLOATING_POINT_DRIFT"
    MISSING_INPUT = "MISSING_INPUT"
    TYPE_MISMATCH = "TYPE_MISMATCH"
    ERROR_MISMATCH = "ERROR_MISMATCH"


def column_letter_to_index(col: str) -> int:
    """Sütun harfini 1 tabanlı sayısal indekse çevirir (A->1, Z->26, AA->27)."""
    cleaned = col.strip().upper()
    if not cleaned or not cleaned.isalpha():
        raise ValueError(f"Geçersiz sütun harfi: {col!r}")
    index = 0
    for ch in cleaned:
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return index


def index_to_column_letter(index: int) -> str:
    """1 tabanlı sütun indeksini Excel sütun harfine çevirir (1->A, 27->AA)."""
    if index < 1:
        raise ValueError(f"Sütun indeksi 1 veya daha büyük olmalıdır: {index}")
    chars: list[str] = []
    remaining = index
    while remaining > 0:
        remaining, remainder = divmod(remaining - 1, 26)
        chars.append(chr(ord("A") + remainder))
    return "".join(reversed(chars))


def parse_cell_ref(ref: str) -> tuple[str, int]:
    """Hücre referansını (sütun_harfi, satır_no) çiftine ayrıştırır."""
    match = _CELL_REF_RE.match(ref.strip())
    if not match:
        raise ValueError(f"Geçersiz hücre referansı: {ref!r}")
    col_letter = match.group(1).upper()
    row_number = int(match.group(2))
    if row_number < 1:
        raise ValueError(f"Satır numarası 1 veya daha büyük olmalıdır: {ref!r}")
    return col_letter, row_number


def make_cell_address(sheet: str, ref: str) -> str:
    """Sayfa adı ve hücre referansını tam Excel adresine dönüştürür."""
    col_letter, row_number = parse_cell_ref(ref)
    normalized_ref = f"{col_letter}{row_number}"
    if any(ch in sheet for ch in (" ", "!", "'", "-", "+")):
        escaped = sheet.replace("'", "''")
        return f"'{escaped}'!{normalized_ref}"
    return f"{sheet}!{normalized_ref}"


@dataclass(slots=True)
class ExternalLink:
    """Çalışma kitabındaki harici dosya veya kaynak bağlantısı."""

    index: int
    target: str
    relation_id: str = ""
    description: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "index": self.index,
            "target": self.target,
            "relation_id": self.relation_id,
            "description": self.description,
        }


@dataclass(slots=True)
class DefinedName:
    """Çalışma kitabı veya sayfa kapsamındaki tanımlı ad."""

    name: str
    formula: str
    scope: str | None = None
    hidden: bool = False

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "formula": self.formula,
            "scope": self.scope,
            "hidden": self.hidden,
        }


@dataclass(slots=True)
class Cell:
    """Tek bir çalışma sayfası hücresinin değeri, formülü ve üstverisi."""

    sheet: str
    ref: str
    row: int
    col: int
    col_letter: str
    value: Any = None
    formula: str | None = None
    data_type: CellDataType = CellDataType.EMPTY
    number_format: str | None = None
    is_hidden: bool = False
    is_shared_formula: bool = False
    shared_group: str | None = None
    comment: str | None = None

    @property
    def address(self) -> str:
        """Hücrenin tam sayfa nitelikli adresini döndürür."""
        return make_cell_address(self.sheet, self.ref)

    @property
    def has_formula(self) -> bool:
        """Hücrede formül tanımlı olup olmadığını döndürür."""
        return self.formula is not None and len(self.formula.strip()) > 0

    @property
    def is_error(self) -> bool:
        """Hücrenin bir Excel hata değeri taşıyıp taşımadığını döndürür."""
        return self.data_type == CellDataType.ERROR

    @property
    def is_empty(self) -> bool:
        """Hücrenin hem değersiz hem formülsüz olup olmadığını döndürür."""
        return not self.has_formula and self.value is None and self.data_type == CellDataType.EMPTY

    def to_dict(self) -> dict[str, Any]:
        return {
            "sheet": self.sheet,
            "ref": self.ref,
            "row": self.row,
            "col": self.col,
            "col_letter": self.col_letter,
            "value": self.value,
            "formula": self.formula,
            "data_type": self.data_type.value,
            "number_format": self.number_format,
            "is_hidden": self.is_hidden,
            "is_shared_formula": self.is_shared_formula,
            "shared_group": self.shared_group,
            "comment": self.comment,
        }


@dataclass(slots=True)
class Sheet:
    """Bir çalışma sayfası ve hücre koleksiyonu."""

    name: str
    index: int = 0
    visibility: SheetVisibility = SheetVisibility.VISIBLE
    cells: dict[str, Cell] = field(default_factory=dict)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[str] = field(default_factory=set)
    max_row: int = 0
    max_col: int = 0

    @property
    def is_hidden(self) -> bool:
        """Sayfanın gizli veya çok gizli olup olmadığını döndürür."""
        return self.visibility != SheetVisibility.VISIBLE

    def get_cell(self, ref: str) -> Cell | None:
        """Referansa göre hücreyi döndürür (büyük/küçük harf ve '$' duyarsız)."""
        col_letter, row_number = parse_cell_ref(ref)
        return self.cells.get(f"{col_letter}{row_number}")

    def row_values(self, row: int) -> dict[str, Any]:
        """Belirtilen satırdaki hücre değerlerini sütun harfine göre döndürür."""
        result: dict[str, Any] = {}
        for cell in self.cells.values():
            if cell.row == row:
                result[cell.col_letter] = cell.value
        return result

    def formula_cells(self) -> list[Cell]:
        """Sayfadaki formül içeren tüm hücreleri satır-sütun sırasıyla döndürür."""
        return sorted(
            (cell for cell in self.cells.values() if cell.has_formula),
            key=lambda c: (c.row, c.col),
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "index": self.index,
            "visibility": self.visibility.value,
            "hidden_rows": sorted(self.hidden_rows),
            "hidden_cols": sorted(self.hidden_cols),
            "max_row": self.max_row,
            "max_col": self.max_col,
            "cell_count": len(self.cells),
            "formula_count": sum(1 for c in self.cells.values() if c.has_formula),
        }


@dataclass(slots=True)
class Workbook:
    """Ayrıştırılmış çalışma kitabının tam temsili."""

    path: str
    file_format: str = "xlsx"
    sheets: list[Sheet] = field(default_factory=list)
    defined_names: list[DefinedName] = field(default_factory=list)
    external_links: list[ExternalLink] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)

    @property
    def sheet_names(self) -> list[str]:
        """Tüm sayfa adlarını sırayla döndürür."""
        return [sheet.name for sheet in self.sheets]

    @property
    def total_cells(self) -> int:
        """Kitaptaki toplam hücre sayısını döndürür."""
        return sum(len(sheet.cells) for sheet in self.sheets)

    @property
    def total_formulas(self) -> int:
        """Kitaptaki toplam formüllü hücre sayısını döndürür."""
        return sum(
            1 for sheet in self.sheets for cell in sheet.cells.values() if cell.has_formula
        )

    def get_sheet(self, name: str) -> Sheet | None:
        """Ada göre çalışma sayfasını döndürür."""
        for sheet in self.sheets:
            if sheet.name == name:
                return sheet
        return None

    def get_cell(self, sheet_name: str, ref: str) -> Cell | None:
        """Sayfa adı ve hücre referansına göre hücreyi döndürür."""
        sheet = self.get_sheet(sheet_name)
        if sheet is None:
            return None
        return sheet.get_cell(ref)

    def to_dict(self) -> dict[str, Any]:
        return {
            "path": self.path,
            "file_format": self.file_format,
            "sheets": [sheet.to_dict() for sheet in self.sheets],
            "defined_names": [dn.to_dict() for dn in self.defined_names],
            "external_links": [link.to_dict() for link in self.external_links],
            "total_cells": self.total_cells,
            "total_formulas": self.total_formulas,
            "metadata": self.metadata,
        }


@dataclass(slots=True)
class AuditFinding:
    """Tekil denetim bulgusu."""

    id: str
    category: FindingCategory
    severity: FindingSeverity
    sheet: str
    cell_ref: str
    message: str
    details: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "category": self.category.value,
            "severity": self.severity.value,
            "sheet": self.sheet,
            "cell_ref": self.cell_ref,
            "message": self.message,
            "details": self.details,
        }


@dataclass(slots=True)
class DoNotTouchEntry:
    """'Bu Hücreye Dokunma' risk sıralaması kaydı."""

    sheet: str
    cell_ref: str
    risk_score: int
    reasons: list[str] = field(default_factory=list)
    blast_radius: int = 0
    dependents: list[str] = field(default_factory=list)
    formula: str | None = None

    def __post_init__(self) -> None:
        if self.risk_score < 0:
            self.risk_score = 0
        elif self.risk_score > 100:
            self.risk_score = 100

    def to_dict(self) -> dict[str, Any]:
        return {
            "sheet": self.sheet,
            "cell_ref": self.cell_ref,
            "risk_score": self.risk_score,
            "reasons": self.reasons,
            "blast_radius": self.blast_radius,
            "dependents": self.dependents,
            "formula": self.formula,
        }


@dataclass(slots=True)
class AuditReport:
    """Denetçi modülünün ürettiği kapsamlı denetim raporu."""

    source_path: str
    summary: dict[str, Any] = field(default_factory=dict)
    findings: list[AuditFinding] = field(default_factory=list)
    do_not_touch: list[DoNotTouchEntry] = field(default_factory=list)
    cycles: list[list[str]] = field(default_factory=list)
    dependency_stats: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_path": self.source_path,
            "summary": self.summary,
            "findings": [finding.to_dict() for finding in self.findings],
            "do_not_touch": [entry.to_dict() for entry in self.do_not_touch],
            "cycles": self.cycles,
            "dependency_stats": self.dependency_stats,
        }


@dataclass(slots=True)
class DiffRecord:
    """Gölge çalıştırma sırasında tespit edilen tekil fark kaydı."""

    sheet: str
    row: int
    column: str
    cell_ref: str
    expected: Any
    actual: Any
    reason: DiffReason
    explanation: str = ""
    formula: str | None = None
    delta: float | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "sheet": self.sheet,
            "row": self.row,
            "column": self.column,
            "cell_ref": self.cell_ref,
            "expected": self.expected,
            "actual": self.actual,
            "reason": self.reason.value,
            "explanation": self.explanation,
            "formula": self.formula,
            "delta": self.delta,
        }


@dataclass(slots=True)
class ShadowReport:
    """Paralel (shadow) çalıştırma karşılaştırma raporu."""

    source_path: str
    total_checked: int = 0
    matched_count: int = 0
    mismatch_count: int = 0
    diffs: list[DiffRecord] = field(default_factory=list)
    reason_counts: dict[str, int] = field(default_factory=dict)

    @property
    def match_rate(self) -> float:
        """Eşleşme oranını 0.0 ile 1.0 arasında döndürür."""
        if self.total_checked <= 0:
            return 1.0
        return self.matched_count / self.total_checked

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_path": self.source_path,
            "total_checked": self.total_checked,
            "matched_count": self.matched_count,
            "mismatch_count": self.mismatch_count,
            "match_rate": round(self.match_rate, 6),
            "diffs": [diff.to_dict() for diff in self.diffs],
            "reason_counts": self.reason_counts,
        }


@dataclass(slots=True)
class AutopsyBundle:
    """Bir otopsi çalıştırmasının tüm çıktılarını bir araya getiren paket."""

    workbook: Workbook
    audit_report: AuditReport
    shadow_report: ShadowReport | None = None
    generated_logic_path: str | None = None
    generated_tests_path: str | None = None
    behavior_spec_path: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "workbook": self.workbook.to_dict(),
            "audit_report": self.audit_report.to_dict(),
            "shadow_report": self.shadow_report.to_dict() if self.shadow_report else None,
            "generated_logic_path": self.generated_logic_path,
            "generated_tests_path": self.generated_tests_path,
            "behavior_spec_path": self.behavior_spec_path,
        }
