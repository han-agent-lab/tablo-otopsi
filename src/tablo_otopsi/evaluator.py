"""AST üzerinde deterministik ve güvenli çalışan saf Python Excel formül değerlendiricisi."""

from __future__ import annotations

import math
import re
from collections.abc import Callable, Mapping
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from typing import Any

from tablo_otopsi.auditor import build_dependency_graph, compute_topological_order
from tablo_otopsi.formula_parser import (
    AxisRangeNode,
    BinaryOpNode,
    BooleanNode,
    CellRefNode,
    ErrorNode,
    FormulaNode,
    FormulaParseError,
    FuncCallNode,
    NameRefNode,
    NumberNode,
    RangeRefNode,
    StringNode,
    UnaryOpNode,
    parse_formula,
)
from tablo_otopsi.models import (
    Cell,
    CellDataType,
    DefinedName,
    Sheet,
    Workbook,
    column_letter_to_index,
    index_to_column_letter,
    make_cell_address,
    parse_cell_ref,
)

ERROR_CODES: frozenset[str] = frozenset(
    {
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#NULL!",
        "#N/A",
        "#SPILL!",
        "#CALC!",
    }
)

_NUMBER_RE = re.compile(r"^[+-]?(?:(?:\d+\.\d*|\.\d+)(?:[eE][+-]?\d+)?|\d+(?:[eE][+-]?\d+)?)$")
_INT_STR_RE = re.compile(r"^[+-]?\d+$")
_CRITERIA_OP_RE = re.compile(r"^(<=|>=|<>|<|>|=)(.*)$", re.DOTALL)

_ERR_DIV0 = "#DIV/0!"
_ERR_VALUE = "#VALUE!"
_ERR_REF = "#REF!"
_ERR_NAME = "#NAME?"
_ERR_NUM = "#NUM!"
_ERR_NA = "#N/A"

_TYPE_RANK_NUMBER = 0
_TYPE_RANK_STRING = 1
_TYPE_RANK_BOOL = 2

_MAX_EVAL_DEPTH = 256


@dataclass(frozen=True, slots=True)
class ExcelError:
    """Değerlendirme sırasında metin sabitlerinden ayrışan Excel hata nesnesi."""

    code: str

    def __str__(self) -> str:
        return self.code


def is_error_code(value: Any) -> bool:
    """Verilen değerin geçerli bir Excel hata kodu veya ExcelError olup olmadığını döndürür."""
    if isinstance(value, ExcelError):
        return True
    return isinstance(value, str) and value in ERROR_CODES


def _err(code: str) -> ExcelError:
    return ExcelError(code=code)


def _unwrap_value(value: Any) -> Any:
    if isinstance(value, ExcelError):
        return value.code
    if isinstance(value, _RangeValue):
        if value.num_rows == 1 and value.num_cols == 1:
            return _unwrap_value(value.get(0, 0))
        return _ERR_VALUE
    return value


@dataclass(frozen=True, slots=True)
class _RangeValue:
    """Hücre aralığının iki boyutlu iç gösterimi."""

    rows: tuple[tuple[Any, ...], ...]
    num_rows: int
    num_cols: int

    def get(self, row_idx: int, col_idx: int) -> Any:
        if 0 <= row_idx < self.num_rows and 0 <= col_idx < self.num_cols:
            return self.rows[row_idx][col_idx]
        return None

    def iter_values(self) -> list[Any]:
        result: list[Any] = []
        for row in self.rows:
            result.extend(row)
        return result


@dataclass(slots=True)
class EvaluationResult:
    """Çalışma kitabı değerlendirme sonucu ve geri dönüş (fallback) kayıtları."""

    values: dict[str, Any] = field(default_factory=dict)
    fallbacks: dict[str, str] = field(default_factory=dict)
    errors: dict[str, str] = field(default_factory=dict)
    evaluation_order: list[str] = field(default_factory=list)

    def get(self, address: str, default: Any = None) -> Any:
        """Verilen hücre adresinin hesaplanmış değerini döndürür."""
        return self.values.get(address, default)

    def to_dict(self) -> dict[str, Any]:
        """Sonucu JSON uyumlu sözlüğe dönüştürür."""
        return {
            "values": dict(self.values),
            "fallbacks": dict(self.fallbacks),
            "errors": dict(self.errors),
            "evaluation_order": list(self.evaluation_order),
        }


class EvaluationContext:
    """AST değerlendirmesi sırasında hücre, sayfa ve tanımlı ad çözümleme bağlamı."""

    def __init__(
        self,
        workbook: Workbook | None = None,
        values: Mapping[str, Any] | None = None,
        current_sheet: str = "",
    ) -> None:
        self.workbook = workbook
        self.current_sheet = current_sheet
        self._values: dict[str, Any] = dict(values) if values else {}
        self.sheets_by_name: dict[str, Sheet] = {}
        self.sheets_by_lower: dict[str, Sheet] = {}
        self.defined_names_global: dict[str, DefinedName] = {}
        self.defined_names_local: dict[tuple[str, str], DefinedName] = {}
        self.visited_names: frozenset[tuple[str, str]] = frozenset()
        self.depth: int = 0

        if workbook is not None:
            for sheet in workbook.sheets:
                self.sheets_by_name[sheet.name] = sheet
                self.sheets_by_lower[sheet.name.lower()] = sheet
            for dn in workbook.defined_names:
                key = dn.name.lower()
                if dn.scope is None:
                    self.defined_names_global[key] = dn
                else:
                    self.defined_names_local[(dn.scope.lower(), key)] = dn

    def resolve_sheet_name(self, raw_sheet: str | None) -> str:
        """Sayfa adını büyük/küçük harf duyarsız olarak çözümler."""
        if raw_sheet is None:
            return self.current_sheet
        if raw_sheet in self.sheets_by_name:
            return raw_sheet
        matched = self.sheets_by_lower.get(raw_sheet.lower())
        if matched is not None:
            return matched.name
        return raw_sheet

    def sheet_exists(self, sheet_name: str) -> bool:
        """Çalışma kitabı bağlıysa sayfanın mevcut olup olmadığını kontrol eder."""
        if self.workbook is None:
            return True
        return sheet_name in self.sheets_by_name or sheet_name.lower() in self.sheets_by_lower

    def get_cell_value(self, sheet_name: str, col_letter: str, row: int) -> Any:
        """Tekil hücre değerini bağlamdan okur; olmayan sayfa için #REF! döndürür."""
        resolved_sheet = self.resolve_sheet_name(sheet_name or None)
        addr = make_cell_address(resolved_sheet, f"{col_letter}{row}")
        if addr in self._values:
            return self._values[addr]
        if self.workbook is not None and not self.sheet_exists(resolved_sheet):
            return _err(_ERR_REF)
        return None

    def set_cell_value(self, address: str, value: Any) -> None:
        """Hücre adresinin önbellek değerini günceller."""
        self._values[address] = value

    def get_range(
        self,
        start_sheet: str | None,
        end_sheet: str | None,
        r1: int,
        r2: int,
        c1: int,
        c2: int,
    ) -> _RangeValue | ExcelError:
        """Belirtilen dikdörtgen hücre aralığını 2B matris olarak okur."""
        resolved_start = self.resolve_sheet_name(start_sheet)
        resolved_end = self.resolve_sheet_name(end_sheet) if end_sheet else resolved_start
        if resolved_start != resolved_end:
            return _err(_ERR_REF)
        if self.workbook is not None and not self.sheet_exists(resolved_start):
            return _err(_ERR_REF)

        low_r, high_r = sorted((r1, r2))
        low_c, high_c = sorted((c1, c2))

        sheet = self.sheets_by_name.get(resolved_start)
        if sheet is not None and sheet.max_row > 0:
            effective_high_r = min(high_r, max(sheet.max_row, low_r))
        else:
            effective_high_r = high_r
        if sheet is not None and sheet.max_col > 0:
            effective_high_c = min(high_c, max(sheet.max_col, low_c))
        else:
            effective_high_c = high_c

        rows: list[tuple[Any, ...]] = []
        for row_num in range(low_r, effective_high_r + 1):
            row_items: list[Any] = []
            for col_idx in range(low_c, effective_high_c + 1):
                col_letter = index_to_column_letter(col_idx)
                addr = make_cell_address(resolved_start, f"{col_letter}{row_num}")
                row_items.append(self._values.get(addr))
            rows.append(tuple(row_items))

        return _RangeValue(
            rows=tuple(rows),
            num_rows=len(rows),
            num_cols=(effective_high_c - low_c + 1),
        )

    def get_axis_range(
        self,
        raw_sheet: str | None,
        kind: str,
        start: str | int,
        end: str | int,
    ) -> _RangeValue | ExcelError:
        """Tam sütun (A:C) veya tam satır (1:5) aralığını veri sınırlarına göre okur."""
        resolved_sheet = self.resolve_sheet_name(raw_sheet)
        if self.workbook is None:
            return _err(_ERR_REF)
        sheet = self.sheets_by_name.get(resolved_sheet)
        if sheet is None:
            return _err(_ERR_REF)

        if kind == "col":
            c1, c2 = sorted(
                (column_letter_to_index(str(start)), column_letter_to_index(str(end)))
            )
            inferred_row = sheet.max_row or max((c.row for c in sheet.cells.values()), default=1)
            return self.get_range(resolved_sheet, resolved_sheet, 1, max(inferred_row, 1), c1, c2)

        r1, r2 = sorted((int(start), int(end)))
        inferred_col = sheet.max_col or max((c.col for c in sheet.cells.values()), default=1)
        return self.get_range(resolved_sheet, resolved_sheet, r1, r2, 1, max(inferred_col, 1))

    def resolve_defined_name(self, name: str, prefix_sheet: str | None) -> DefinedName | None:
        """Sayfa yerel veya çalışma kitabı genelindeki tanımlı adı çözümler."""
        lower_name = name.lower()
        scope_sheet = self.resolve_sheet_name(prefix_sheet).lower()
        local_match = self.defined_names_local.get((scope_sheet, lower_name))
        if local_match is not None:
            return local_match
        return self.defined_names_global.get(lower_name)

    def child_for_defined_name(
        self,
        sheet_name: str,
        guard_key: tuple[str, str],
    ) -> EvaluationContext:
        """Tanımlı ad değerlendirmesi için yeni bir alt bağlam oluşturur."""
        child = EvaluationContext.__new__(EvaluationContext)
        child.workbook = self.workbook
        child.current_sheet = sheet_name
        child._values = self._values
        child.sheets_by_name = self.sheets_by_name
        child.sheets_by_lower = self.sheets_by_lower
        child.defined_names_global = self.defined_names_global
        child.defined_names_local = self.defined_names_local
        child.visited_names = self.visited_names | {guard_key}
        child.depth = self.depth + 1
        return child


def _cell_initial_value(cell: Cell) -> Any:
    if cell.data_type == CellDataType.ERROR and isinstance(cell.value, str):
        code = cell.value if cell.value in ERROR_CODES else _ERR_VALUE
        return _err(code)
    if cell.data_type == CellDataType.EMPTY:
        return None
    return cell.value


def _is_number(value: Any) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _check_finite(value: int | float) -> int | float | ExcelError:
    if isinstance(value, float) and not math.isfinite(value):
        return _err(_ERR_NUM)
    return value


def _to_number(value: Any) -> int | float | ExcelError:
    if isinstance(value, ExcelError):
        return value
    if value is None:
        return 0
    if isinstance(value, bool):
        return 1 if value else 0
    if _is_number(value):
        return _check_finite(value)
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped or not _NUMBER_RE.match(stripped):
            return _err(_ERR_VALUE)
        if _INT_STR_RE.match(stripped):
            return int(stripped)
        parsed = float(stripped)
        return _check_finite(parsed)
    return _err(_ERR_VALUE)


def _to_bool(value: Any) -> bool | ExcelError:
    if isinstance(value, ExcelError):
        return value
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    if _is_number(value):
        if isinstance(value, float) and not math.isfinite(value):
            return _err(_ERR_NUM)
        return value != 0
    if isinstance(value, str):
        upper = value.strip().upper()
        if upper == "TRUE":
            return True
        if upper == "FALSE":
            return False
        return _err(_ERR_VALUE)
    return _err(_ERR_VALUE)


def _to_text(value: Any) -> str | ExcelError:
    if isinstance(value, ExcelError):
        return value
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return _err(_ERR_NUM)
        if value.is_integer():
            return str(int(value))
        return f"{value:.15g}"
    if isinstance(value, str):
        return value
    return str(value)


def _scalarize(value: Any) -> Any:
    if isinstance(value, _RangeValue):
        if value.num_rows == 1 and value.num_cols == 1:
            return value.get(0, 0)
        return _err(_ERR_VALUE)
    return value


def _type_rank(value: Any) -> int:
    if _is_number(value):
        return _TYPE_RANK_NUMBER
    if isinstance(value, str):
        return _TYPE_RANK_STRING
    return _TYPE_RANK_BOOL


def _compare_values(left: Any, right: Any) -> int | ExcelError:
    """İki skaler değeri Excel sıralama kurallarına göre karşılaştırır (-1, 0, +1)."""
    if isinstance(left, ExcelError):
        return left
    if isinstance(right, ExcelError):
        return right

    if left is None and right is None:
        return 0
    if left is None:
        if _is_number(right):
            left = 0
        elif isinstance(right, str):
            left = ""
        elif isinstance(right, bool):
            left = False
    elif right is None:
        if _is_number(left):
            right = 0
        elif isinstance(left, str):
            right = ""
        elif isinstance(left, bool):
            right = False

    left_rank = _type_rank(left)
    right_rank = _type_rank(right)
    if left_rank != right_rank:
        return -1 if left_rank < right_rank else 1

    if left_rank == _TYPE_RANK_NUMBER:
        if left < right:
            return -1
        if left > right:
            return 1
        return 0

    if left_rank == _TYPE_RANK_STRING:
        l_str = left.lower()
        r_str = right.lower()
        if l_str < r_str:
            return -1
        if l_str > r_str:
            return 1
        return 0

    if left == right:
        return 0
    return -1 if (not left and right) else 1


def _apply_comparison(op: str, left: Any, right: Any) -> bool | ExcelError:
    cmp_result = _compare_values(left, right)
    if isinstance(cmp_result, ExcelError):
        return cmp_result
    if op == "=":
        return cmp_result == 0
    if op == "<>":
        return cmp_result != 0
    if op == "<":
        return cmp_result < 0
    if op == "<=":
        return cmp_result <= 0
    if op == ">":
        return cmp_result > 0
    if op == ">=":
        return cmp_result >= 0
    return _err(_ERR_VALUE)


def _apply_binary_op(op: str, raw_left: Any, raw_right: Any) -> Any:
    left = _scalarize(raw_left)
    right = _scalarize(raw_right)
    if isinstance(left, ExcelError):
        return left
    if isinstance(right, ExcelError):
        return right

    if op in {"=", "<>", "<", "<=", ">", ">="}:
        return _apply_comparison(op, left, right)

    if op == "&":
        l_text = _to_text(left)
        if isinstance(l_text, ExcelError):
            return l_text
        r_text = _to_text(right)
        if isinstance(r_text, ExcelError):
            return r_text
        return l_text + r_text

    l_num = _to_number(left)
    if isinstance(l_num, ExcelError):
        return l_num
    r_num = _to_number(right)
    if isinstance(r_num, ExcelError):
        return r_num

    try:
        if op == "+":
            return _check_finite(l_num + r_num)
        if op == "-":
            return _check_finite(l_num - r_num)
        if op == "*":
            return _check_finite(l_num * r_num)
        if op == "/":
            if r_num == 0:
                return _err(_ERR_DIV0)
            return _check_finite(l_num / r_num)
        if op == "^":
            if l_num == 0 and r_num < 0:
                return _err(_ERR_DIV0)
            if l_num == 0 and r_num == 0:
                return _err(_ERR_NUM)
            if l_num < 0 and not float(r_num).is_integer():
                return _err(_ERR_NUM)
            powered = l_num**r_num
            if isinstance(powered, complex):
                return _err(_ERR_NUM)
            return _check_finite(powered)
    except OverflowError:
        return _err(_ERR_NUM)
    except ZeroDivisionError:
        return _err(_ERR_DIV0)
    except ValueError:
        return _err(_ERR_NUM)

    return _err(_ERR_VALUE)


def _has_unescaped_wildcard(pattern: str) -> bool:
    i = 0
    length = len(pattern)
    while i < length:
        ch = pattern[i]
        if ch == "~" and i + 1 < length and pattern[i + 1] in {"*", "?", "~"}:
            i += 2
            continue
        if ch in {"*", "?"}:
            return True
        i += 1
    return False


def _wildcard_to_regex(pattern: str) -> re.Pattern[str]:
    parts: list[str] = ["^"]
    i = 0
    length = len(pattern)
    while i < length:
        ch = pattern[i]
        if ch == "~" and i + 1 < length and pattern[i + 1] in {"*", "?", "~"}:
            parts.append(re.escape(pattern[i + 1]))
            i += 2
        elif ch == "*":
            parts.append(".*")
            i += 1
        elif ch == "?":
            parts.append(".")
            i += 1
        else:
            parts.append(re.escape(ch))
            i += 1
    parts.append("$")
    return re.compile("".join(parts), re.IGNORECASE | re.DOTALL)


def _unescape_excel_pattern(pattern: str) -> str:
    chars: list[str] = []
    i = 0
    length = len(pattern)
    while i < length:
        ch = pattern[i]
        if ch == "~" and i + 1 < length and pattern[i + 1] in {"*", "?", "~"}:
            chars.append(pattern[i + 1])
            i += 2
        else:
            chars.append(ch)
            i += 1
    return "".join(chars)


def _try_parse_numeric_string(text: str) -> int | float | None:
    stripped = text.strip()
    if not stripped or not _NUMBER_RE.match(stripped):
        return None
    if _INT_STR_RE.match(stripped):
        return int(stripped)
    parsed = float(stripped)
    return parsed if math.isfinite(parsed) else None


def _build_criteria_matcher(criteria: Any) -> Callable[[Any], bool]:
    """COUNTIF ve SUMIF için Excel ölçüt eşleştirme fonksiyonu üretir."""
    if isinstance(criteria, ExcelError):
        return lambda val: isinstance(val, ExcelError) and val.code == criteria.code

    if criteria is None:
        return lambda val: val is None or val == "" or (_is_number(val) and val == 0)

    if isinstance(criteria, bool):
        return lambda val: isinstance(val, bool) and val == criteria

    if _is_number(criteria):
        return lambda val: _is_number(val) and val == criteria

    if not isinstance(criteria, str):
        return lambda val: val == criteria

    match = _CRITERIA_OP_RE.match(criteria)
    if match:
        op = match.group(1)
        rhs = match.group(2)
    else:
        op = "="
        rhs = criteria

    if op in {"=", "<>"}:
        negate = op == "<>"
        if rhs == "":
            if negate:
                return lambda val: val is not None and val != ""
            return lambda val: val is None or val == ""

        if _has_unescaped_wildcard(rhs):
            regex = _wildcard_to_regex(rhs)

            def _match_wild(val: Any) -> bool:
                matched = isinstance(val, str) and bool(regex.match(val))
                return (not matched) if negate else matched

            return _match_wild

        num_rhs = _try_parse_numeric_string(rhs)
        if num_rhs is not None:

            def _match_num(val: Any) -> bool:
                if _is_number(val):
                    matched = val == num_rhs
                else:
                    matched = False
                return (not matched) if negate else matched

            return _match_num

        rhs_upper = rhs.strip().upper()
        if rhs_upper in {"TRUE", "FALSE"}:
            bool_rhs = rhs_upper == "TRUE"

            def _match_bool(val: Any) -> bool:
                matched = isinstance(val, bool) and val == bool_rhs
                return (not matched) if negate else matched

            return _match_bool

        unescaped_lower = _unescape_excel_pattern(rhs).lower()

        def _match_str(val: Any) -> bool:
            matched = isinstance(val, str) and val.lower() == unescaped_lower
            return (not matched) if negate else matched

        return _match_str

    # Sıralama karşılaştırmaları: <, <=, >, >=
    num_rhs = _try_parse_numeric_string(rhs)
    if num_rhs is not None:

        def _match_ord_num(val: Any) -> bool:
            if not _is_number(val):
                return False
            res = _apply_comparison(op, val, num_rhs)
            return res is True

        return _match_ord_num

    rhs_upper = rhs.strip().upper()
    if rhs_upper in {"TRUE", "FALSE"}:
        bool_rhs = rhs_upper == "TRUE"

        def _match_ord_bool(val: Any) -> bool:
            if not isinstance(val, bool):
                return False
            res = _apply_comparison(op, val, bool_rhs)
            return res is True

        return _match_ord_bool

    def _match_ord_str(val: Any) -> bool:
        if not isinstance(val, str):
            return False
        res = _apply_comparison(op, val, rhs)
        return res is True

    return _match_ord_str


def _collect_numeric_values(
    args: tuple[FormulaNode, ...],
    ctx: EvaluationContext,
    *,
    ignore_direct_none: bool = False,
) -> list[int | float] | ExcelError:
    """SUM/AVERAGE/MIN/MAX için sayısal değerleri Excel kurallarıyla toplar."""
    numbers: list[int | float] = []
    for arg in args:
        value = _eval_node(arg, ctx)
        if isinstance(value, ExcelError):
            return value
        if isinstance(value, _RangeValue):
            for item in value.iter_values():
                if isinstance(item, ExcelError):
                    return item
                if _is_number(item):
                    checked = _check_finite(item)
                    if isinstance(checked, ExcelError):
                        return checked
                    numbers.append(checked)
        else:
            if value is None and ignore_direct_none:
                continue
            num = _to_number(value)
            if isinstance(num, ExcelError):
                return num
            numbers.append(num)
    return numbers


def _sum_numbers(numbers: list[int | float]) -> int | float | ExcelError:
    if not numbers:
        return 0
    if all(isinstance(n, int) for n in numbers):
        return sum(numbers)
    total = float(sum(numbers))
    return _check_finite(total)


def _eval_if(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> Any:
    if len(args) not in {2, 3}:
        return _err(_ERR_VALUE)
    cond_val = _scalarize(_eval_node(args[0], ctx))
    cond_bool = _to_bool(cond_val)
    if isinstance(cond_bool, ExcelError):
        return cond_bool
    if cond_bool:
        return _eval_node(args[1], ctx)
    if len(args) == 3:
        return _eval_node(args[2], ctx)
    return False


def _eval_ifs(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> Any:
    if len(args) < 2 or len(args) % 2 != 0:
        return _err(_ERR_VALUE)
    for idx in range(0, len(args), 2):
        cond_val = _scalarize(_eval_node(args[idx], ctx))
        cond_bool = _to_bool(cond_val)
        if isinstance(cond_bool, ExcelError):
            return cond_bool
        if cond_bool:
            return _eval_node(args[idx + 1], ctx)
    return _err(_ERR_NA)


def _eval_and_or(
    args: tuple[FormulaNode, ...],
    ctx: EvaluationContext,
    *,
    is_and: bool,
) -> bool | ExcelError:
    if not args:
        return _err(_ERR_VALUE)
    seen_logical = False
    result = is_and

    for arg in args:
        value = _eval_node(arg, ctx)
        if isinstance(value, ExcelError):
            return value
        if isinstance(value, _RangeValue):
            for item in value.iter_values():
                if isinstance(item, ExcelError):
                    return item
                if isinstance(item, bool):
                    seen_logical = True
                    result = (result and item) if is_and else (result or item)
                elif _is_number(item):
                    seen_logical = True
                    flag = item != 0
                    result = (result and flag) if is_and else (result or flag)
        else:
            if value is None:
                continue
            flag = _to_bool(value)
            if isinstance(flag, ExcelError):
                return flag
            seen_logical = True
            result = (result and flag) if is_and else (result or flag)

    if not seen_logical:
        return _err(_ERR_VALUE)
    return result


def _eval_not(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> bool | ExcelError:
    if len(args) != 1:
        return _err(_ERR_VALUE)
    value = _scalarize(_eval_node(args[0], ctx))
    flag = _to_bool(value)
    if isinstance(flag, ExcelError):
        return flag
    return not flag


def _eval_iferror(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> Any:
    if len(args) != 2:
        return _err(_ERR_VALUE)
    value = _eval_node(args[0], ctx)
    if isinstance(value, ExcelError):
        return _eval_node(args[1], ctx)
    return value


def _eval_ifna(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> Any:
    if len(args) != 2:
        return _err(_ERR_VALUE)
    value = _eval_node(args[0], ctx)
    if isinstance(value, ExcelError) and value.code == _ERR_NA:
        return _eval_node(args[1], ctx)
    return value


def _eval_sum(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | float | ExcelError:
    if not args:
        return _err(_ERR_VALUE)
    numbers = _collect_numeric_values(args, ctx, ignore_direct_none=False)
    if isinstance(numbers, ExcelError):
        return numbers
    return _sum_numbers(numbers)


def _eval_average(
    args: tuple[FormulaNode, ...],
    ctx: EvaluationContext,
) -> int | float | ExcelError:
    if not args:
        return _err(_ERR_VALUE)
    numbers = _collect_numeric_values(args, ctx, ignore_direct_none=True)
    if isinstance(numbers, ExcelError):
        return numbers
    if not numbers:
        return _err(_ERR_DIV0)
    total = _sum_numbers(numbers)
    if isinstance(total, ExcelError):
        return total
    return _check_finite(total / len(numbers))


def _eval_min_max(
    args: tuple[FormulaNode, ...],
    ctx: EvaluationContext,
    *,
    is_min: bool,
) -> int | float | ExcelError:
    if not args:
        return _err(_ERR_VALUE)
    numbers = _collect_numeric_values(args, ctx, ignore_direct_none=True)
    if isinstance(numbers, ExcelError):
        return numbers
    if not numbers:
        return 0
    return min(numbers) if is_min else max(numbers)


def _eval_count(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | ExcelError:
    if not args:
        return _err(_ERR_VALUE)
    count = 0
    for arg in args:
        value = _eval_node(arg, ctx)
        if isinstance(value, _RangeValue):
            for item in value.iter_values():
                if _is_number(item):
                    count += 1
        elif isinstance(value, ExcelError) or value is None:
            continue
        elif _is_number(value) or isinstance(value, bool):
            count += 1
        elif isinstance(value, str) and _try_parse_numeric_string(value) is not None:
            count += 1
    return count


def _eval_counta(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | ExcelError:
    if not args:
        return _err(_ERR_VALUE)
    count = 0
    for arg in args:
        value = _eval_node(arg, ctx)
        if isinstance(value, _RangeValue):
            for item in value.iter_values():
                if item is not None:
                    count += 1
        elif value is not None:
            count += 1
    return count


def _eval_round(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | float | ExcelError:
    if len(args) != 2:
        return _err(_ERR_VALUE)
    num = _to_number(_scalarize(_eval_node(args[0], ctx)))
    if isinstance(num, ExcelError):
        return num
    digits_raw = _to_number(_scalarize(_eval_node(args[1], ctx)))
    if isinstance(digits_raw, ExcelError):
        return digits_raw

    try:
        digits = int(digits_raw)
        dec = Decimal(str(num))
        quant = Decimal(1).scaleb(-digits)
        rounded = dec.quantize(quant, rounding=ROUND_HALF_UP)
        if digits <= 0:
            return int(rounded)
        result = float(rounded)
        checked = _check_finite(result)
        if isinstance(checked, ExcelError):
            return checked
        return 0.0 if checked == 0 else checked
    except (InvalidOperation, OverflowError, ValueError):
        return _err(_ERR_NUM)


def _eval_abs(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | float | ExcelError:
    if len(args) != 1:
        return _err(_ERR_VALUE)
    num = _to_number(_scalarize(_eval_node(args[0], ctx)))
    if isinstance(num, ExcelError):
        return num
    return abs(num)


def _eval_int(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | ExcelError:
    if len(args) != 1:
        return _err(_ERR_VALUE)
    num = _to_number(_scalarize(_eval_node(args[0], ctx)))
    if isinstance(num, ExcelError):
        return num
    return math.floor(num)


def _as_range(value: Any) -> _RangeValue | ExcelError:
    if isinstance(value, ExcelError):
        return value
    if isinstance(value, _RangeValue):
        return value
    return _RangeValue(rows=((value,),), num_rows=1, num_cols=1)


def _eval_countif(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | ExcelError:
    if len(args) != 2:
        return _err(_ERR_VALUE)
    rng = _as_range(_eval_node(args[0], ctx))
    if isinstance(rng, ExcelError):
        return rng
    criteria = _scalarize(_eval_node(args[1], ctx))
    if isinstance(criteria, ExcelError):
        return 0
    matcher = _build_criteria_matcher(criteria)
    return sum(1 for item in rng.iter_values() if matcher(item))


def _eval_sumif(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | float | ExcelError:
    if len(args) not in {2, 3}:
        return _err(_ERR_VALUE)
    crit_rng = _as_range(_eval_node(args[0], ctx))
    if isinstance(crit_rng, ExcelError):
        return crit_rng
    criteria = _scalarize(_eval_node(args[1], ctx))
    if isinstance(criteria, ExcelError):
        return 0
    if len(args) == 3:
        sum_rng = _as_range(_eval_node(args[2], ctx))
        if isinstance(sum_rng, ExcelError):
            return sum_rng
    else:
        sum_rng = crit_rng

    matcher = _build_criteria_matcher(criteria)
    values_to_sum: list[int | float] = []
    for r_idx in range(crit_rng.num_rows):
        for c_idx in range(crit_rng.num_cols):
            if matcher(crit_rng.get(r_idx, c_idx)):
                val = sum_rng.get(r_idx, c_idx)
                if isinstance(val, ExcelError):
                    return val
                if _is_number(val):
                    values_to_sum.append(val)
    return _sum_numbers(values_to_sum)


def _exact_lookup_matches(
    lookup_value: Any,
    candidate: Any,
    regex: re.Pattern[str] | None,
) -> bool:
    if isinstance(candidate, ExcelError) or candidate is None:
        return False
    if isinstance(lookup_value, str):
        if not isinstance(candidate, str):
            return False
        if regex is not None:
            return bool(regex.match(candidate))
        return candidate.lower() == _unescape_excel_pattern(lookup_value).lower()
    if _is_number(lookup_value):
        return _is_number(candidate) and candidate == lookup_value
    if isinstance(lookup_value, bool):
        return isinstance(candidate, bool) and candidate == lookup_value
    return False


def _same_lookup_type(left: Any, right: Any) -> bool:
    if _is_number(left) and _is_number(right):
        return True
    if isinstance(left, str) and isinstance(right, str):
        return True
    return isinstance(left, bool) and isinstance(right, bool)


def _search_vector(
    lookup_value: Any,
    items: list[Any],
    match_type: int,
) -> int | None:
    """Arama vektöründe 0 tabanlı eşleşme indeksini döndürür (bulunamazsa None)."""
    if lookup_value is None:
        lookup_value = 0

    if match_type == 0:
        regex = (
            _wildcard_to_regex(lookup_value)
            if isinstance(lookup_value, str) and _has_unescaped_wildcard(lookup_value)
            else None
        )
        for idx, candidate in enumerate(items):
            if _exact_lookup_matches(lookup_value, candidate, regex):
                return idx
        return None

    best_idx: int | None = None
    if match_type > 0:
        for idx, candidate in enumerate(items):
            if isinstance(candidate, ExcelError) or candidate is None:
                continue
            if not _same_lookup_type(lookup_value, candidate):
                continue
            cmp_res = _compare_values(candidate, lookup_value)
            if isinstance(cmp_res, ExcelError):
                continue
            if cmp_res <= 0:
                best_idx = idx
            else:
                break
        return best_idx

    for idx, candidate in enumerate(items):
        if isinstance(candidate, ExcelError) or candidate is None:
            continue
        if not _same_lookup_type(lookup_value, candidate):
            continue
        cmp_res = _compare_values(candidate, lookup_value)
        if isinstance(cmp_res, ExcelError):
            continue
        if cmp_res >= 0:
            best_idx = idx
        else:
            break
    return best_idx


def _eval_match(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> int | ExcelError:
    if len(args) not in {2, 3}:
        return _err(_ERR_VALUE)
    lookup_value = _scalarize(_eval_node(args[0], ctx))
    if isinstance(lookup_value, ExcelError):
        return lookup_value
    lookup_rng = _as_range(_eval_node(args[1], ctx))
    if isinstance(lookup_rng, ExcelError):
        return lookup_rng

    if len(args) == 3:
        mt_num = _to_number(_scalarize(_eval_node(args[2], ctx)))
        if isinstance(mt_num, ExcelError):
            return mt_num
        match_type = int(mt_num)
    else:
        match_type = 1

    if lookup_rng.num_rows > 1 and lookup_rng.num_cols > 1:
        return _err(_ERR_NA)

    if lookup_rng.num_rows == 1:
        vector = list(lookup_rng.rows[0])
    else:
        vector = [lookup_rng.get(r, 0) for r in range(lookup_rng.num_rows)]

    found = _search_vector(lookup_value, vector, match_type)
    if found is None:
        return _err(_ERR_NA)
    return found + 1


def _eval_vlookup(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> Any:
    if len(args) not in {3, 4}:
        return _err(_ERR_VALUE)
    lookup_value = _scalarize(_eval_node(args[0], ctx))
    if isinstance(lookup_value, ExcelError):
        return lookup_value
    table = _as_range(_eval_node(args[1], ctx))
    if isinstance(table, ExcelError):
        return table
    col_num = _to_number(_scalarize(_eval_node(args[2], ctx)))
    if isinstance(col_num, ExcelError):
        return col_num
    col_index = int(col_num)
    if col_index < 1:
        return _err(_ERR_VALUE)
    if col_index > table.num_cols:
        return _err(_ERR_REF)

    if len(args) == 4:
        range_lookup = _to_bool(_scalarize(_eval_node(args[3], ctx)))
        if isinstance(range_lookup, ExcelError):
            return range_lookup
        approx = range_lookup
    else:
        approx = True

    first_col = [table.get(r, 0) for r in range(table.num_rows)]
    found_row = _search_vector(lookup_value, first_col, 1 if approx else 0)
    if found_row is None:
        return _err(_ERR_NA)
    return table.get(found_row, col_index - 1)


def _eval_index(args: tuple[FormulaNode, ...], ctx: EvaluationContext) -> Any:
    if len(args) not in {2, 3}:
        return _err(_ERR_VALUE)
    array = _as_range(_eval_node(args[0], ctx))
    if isinstance(array, ExcelError):
        return array

    row_num = _to_number(_scalarize(_eval_node(args[1], ctx)))
    if isinstance(row_num, ExcelError):
        return row_num
    row_idx = int(row_num)

    if len(args) == 3:
        col_num = _to_number(_scalarize(_eval_node(args[2], ctx)))
        if isinstance(col_num, ExcelError):
            return col_num
        col_idx = int(col_num)
    elif array.num_rows == 1 and array.num_cols > 1:
        col_idx = row_idx
        row_idx = 1
    else:
        col_idx = 1 if array.num_cols == 1 else 0

    if row_idx < 0 or col_idx < 0:
        return _err(_ERR_VALUE)
    if row_idx > array.num_rows or col_idx > array.num_cols:
        return _err(_ERR_REF)

    if row_idx == 0 and col_idx == 0:
        return array
    if row_idx == 0:
        col_slice = tuple((array.get(r, col_idx - 1),) for r in range(array.num_rows))
        return _RangeValue(rows=col_slice, num_rows=array.num_rows, num_cols=1)
    if col_idx == 0:
        row_slice = array.rows[row_idx - 1]
        return _RangeValue(rows=(row_slice,), num_rows=1, num_cols=array.num_cols)

    return array.get(row_idx - 1, col_idx - 1)


def _eval_func_call(node: FuncCallNode, ctx: EvaluationContext) -> Any:
    fn = node.name.upper()
    args = node.args

    if fn == "IF":
        return _eval_if(args, ctx)
    if fn == "IFS":
        return _eval_ifs(args, ctx)
    if fn == "AND":
        return _eval_and_or(args, ctx, is_and=True)
    if fn == "OR":
        return _eval_and_or(args, ctx, is_and=False)
    if fn == "NOT":
        return _eval_not(args, ctx)
    if fn == "IFERROR":
        return _eval_iferror(args, ctx)
    if fn == "IFNA":
        return _eval_ifna(args, ctx)
    if fn == "SUM":
        return _eval_sum(args, ctx)
    if fn == "AVERAGE":
        return _eval_average(args, ctx)
    if fn == "MIN":
        return _eval_min_max(args, ctx, is_min=True)
    if fn == "MAX":
        return _eval_min_max(args, ctx, is_min=False)
    if fn == "COUNT":
        return _eval_count(args, ctx)
    if fn == "COUNTA":
        return _eval_counta(args, ctx)
    if fn == "ROUND":
        return _eval_round(args, ctx)
    if fn == "ABS":
        return _eval_abs(args, ctx)
    if fn == "INT":
        return _eval_int(args, ctx)
    if fn == "COUNTIF":
        return _eval_countif(args, ctx)
    if fn == "SUMIF":
        return _eval_sumif(args, ctx)
    if fn == "MATCH":
        return _eval_match(args, ctx)
    if fn == "VLOOKUP":
        return _eval_vlookup(args, ctx)
    if fn == "INDEX":
        return _eval_index(args, ctx)

    return _err(_ERR_NAME)


def _eval_name_ref(node: NameRefNode, ctx: EvaluationContext) -> Any:
    if node.external_book is not None:
        return _err(_ERR_REF)
    dn = ctx.resolve_defined_name(node.name, node.sheet)
    if dn is None or not dn.formula:
        return _err(_ERR_NAME)
    guard_key = ((dn.scope or "").lower(), dn.name.lower())
    if guard_key in ctx.visited_names or ctx.depth >= _MAX_EVAL_DEPTH:
        return _err(_ERR_REF)
    try:
        dn_ast = parse_formula(dn.formula)
    except FormulaParseError:
        return _err(_ERR_VALUE)
    dn_sheet = dn.scope if dn.scope in ctx.sheets_by_name else ctx.current_sheet
    child_ctx = ctx.child_for_defined_name(dn_sheet, guard_key)
    return _eval_node(dn_ast, child_ctx)


def _eval_node(node: FormulaNode, ctx: EvaluationContext) -> Any:
    if isinstance(node, NumberNode):
        return node.value
    if isinstance(node, StringNode):
        return node.value
    if isinstance(node, BooleanNode):
        return node.value
    if isinstance(node, ErrorNode):
        return _err(node.code)

    if isinstance(node, CellRefNode):
        if node.external_book is not None:
            return _err(_ERR_REF)
        return ctx.get_cell_value(node.sheet or ctx.current_sheet, node.col, node.row)

    if isinstance(node, RangeRefNode):
        if node.start.external_book is not None or node.end.external_book is not None:
            return _err(_ERR_REF)
        start_sheet = node.start.sheet or ctx.current_sheet
        end_sheet = node.end.sheet or start_sheet
        return ctx.get_range(
            start_sheet,
            end_sheet,
            node.start.row,
            node.end.row,
            node.start.col_index,
            node.end.col_index,
        )

    if isinstance(node, AxisRangeNode):
        if node.external_book is not None:
            return _err(_ERR_REF)
        return ctx.get_axis_range(node.sheet or ctx.current_sheet, node.kind, node.start, node.end)

    if isinstance(node, NameRefNode):
        return _eval_name_ref(node, ctx)

    if isinstance(node, UnaryOpNode):
        operand = _scalarize(_eval_node(node.operand, ctx))
        num = _to_number(operand)
        if isinstance(num, ExcelError):
            return num
        if node.op == "+":
            return num
        if node.op == "-":
            return _check_finite(-num)
        if node.op == "%":
            return _check_finite(num / 100)
        return _err(_ERR_VALUE)

    if isinstance(node, BinaryOpNode):
        left = _eval_node(node.left, ctx)
        right = _eval_node(node.right, ctx)
        return _apply_binary_op(node.op, left, right)

    if isinstance(node, FuncCallNode):
        return _eval_func_call(node, ctx)

    return _err(_ERR_VALUE)


def _normalize_override_key(workbook: Workbook, raw_key: str) -> str:
    cleaned = raw_key.strip()
    sheets_by_lower = {sheet.name.lower(): sheet.name for sheet in workbook.sheets}

    if "!" in cleaned:
        sheet_part, ref_part = cleaned.rsplit("!", 1)
        sheet_part = sheet_part.strip()
        if sheet_part.startswith("'") and sheet_part.endswith("'"):
            sheet_part = sheet_part[1:-1].replace("''", "'")
        matched_sheet = sheets_by_lower.get(sheet_part.lower(), sheet_part)
        try:
            col_letter, row_num = parse_cell_ref(ref_part)
        except ValueError:
            return cleaned
        return make_cell_address(matched_sheet, f"{col_letter}{row_num}")

    if len(workbook.sheets) == 1:
        try:
            col_letter, row_num = parse_cell_ref(cleaned)
        except ValueError:
            return cleaned
        return make_cell_address(workbook.sheets[0].name, f"{col_letter}{row_num}")

    return cleaned


def evaluate_ast(
    node: FormulaNode,
    context: EvaluationContext | None = None,
    *,
    current_sheet: str = "",
) -> Any:
    """Verilen AST düğümünü deterministik Excel semantiğiyle değerlendirir."""
    ctx = context if context is not None else EvaluationContext(current_sheet=current_sheet)
    if current_sheet and not ctx.current_sheet:
        ctx.current_sheet = current_sheet
    return _unwrap_value(_eval_node(node, ctx))


def evaluate_formula(
    formula: str,
    context: EvaluationContext | None = None,
    *,
    current_sheet: str = "",
    overrides: Mapping[str, Any] | None = None,
) -> Any:
    """Tek bir Excel formül metnini ayrıştırıp değerlendirir."""
    try:
        ast = parse_formula(formula)
    except FormulaParseError:
        return _ERR_VALUE

    if context is None:
        ctx = EvaluationContext(values=overrides, current_sheet=current_sheet)
    elif overrides:
        merged = dict(context._values)
        merged.update(overrides)
        ctx = EvaluationContext(
            workbook=context.workbook,
            values=merged,
            current_sheet=current_sheet or context.current_sheet,
        )
    else:
        ctx = context
    return evaluate_ast(ast, ctx, current_sheet=current_sheet)


def evaluate_workbook(
    workbook: Workbook,
    overrides: Mapping[str, Any] | None = None,
) -> EvaluationResult:
    """Çalışma kitabındaki tüm formülleri topolojik sırayla deterministik hesaplar."""
    graph = build_dependency_graph(workbook)

    normalized_overrides: dict[str, Any] = {}
    if overrides:
        for raw_key, raw_val in overrides.items():
            norm_key = _normalize_override_key(workbook, raw_key)
            normalized_overrides[norm_key] = raw_val

    cells_by_address: dict[str, Cell] = {}
    initial_values: dict[str, Any] = {}

    for sheet in workbook.sheets:
        for cell in sheet.cells.values():
            addr = make_cell_address(sheet.name, cell.ref)
            cells_by_address[addr] = cell
            if addr in normalized_overrides:
                initial_values[addr] = normalized_overrides[addr]
            elif not cell.has_formula:
                initial_values[addr] = _cell_initial_value(cell)

    for ov_addr, ov_val in normalized_overrides.items():
        if ov_addr not in initial_values:
            initial_values[ov_addr] = ov_val

    ctx = EvaluationContext(workbook=workbook, values=initial_values)

    formula_addrs = {
        addr
        for addr, cell in cells_by_address.items()
        if cell.has_formula and addr not in normalized_overrides
    }
    fallbacks: dict[str, str] = {}
    fallback_addrs: set[str] = set()
    for addr in sorted(formula_addrs):
        cell = cells_by_address[addr]
        if addr in graph.cyclic_nodes:
            fallbacks[addr] = "circular_reference"
            fallback_addrs.add(addr)
            ctx.set_cell_value(addr, _cell_initial_value(cell))
        elif addr in graph.external_refs:
            fallbacks[addr] = "external_link"
            fallback_addrs.add(addr)
            ctx.set_cell_value(addr, _cell_initial_value(cell))

    active_formulas = formula_addrs - fallback_addrs
    active_deps = {
        addr: graph.dependencies.get(addr, set()) & active_formulas for addr in active_formulas
    }
    ordered_active, remaining_active = compute_topological_order(active_deps, active_formulas)
    evaluation_order = [*sorted(fallback_addrs), *ordered_active, *remaining_active]

    for addr in [*ordered_active, *remaining_active]:
        cell = cells_by_address[addr]
        if not cell.formula:
            ctx.set_cell_value(addr, _cell_initial_value(cell))
            continue

        try:
            ast = parse_formula(cell.formula)
        except FormulaParseError:
            fallbacks[addr] = "parse_error"
            ctx.set_cell_value(addr, _cell_initial_value(cell))
            continue

        ctx.current_sheet = cell.sheet
        evaluated = _eval_node(ast, ctx)
        if isinstance(evaluated, _RangeValue):
            evaluated = (
                evaluated.get(0, 0)
                if evaluated.num_rows == 1 and evaluated.num_cols == 1
                else _err(_ERR_VALUE)
            )
        ctx.set_cell_value(addr, evaluated)

    final_values: dict[str, Any] = {}
    errors: dict[str, str] = {}
    for addr, val in ctx._values.items():
        unwrapped = _unwrap_value(val)
        final_values[addr] = unwrapped
        if isinstance(val, ExcelError):
            errors[addr] = val.code

    return EvaluationResult(
        values=final_values,
        fallbacks=fallbacks,
        errors=errors,
        evaluation_order=evaluation_order,
    )


__all__ = [
    "ERROR_CODES",
    "EvaluationContext",
    "EvaluationResult",
    "ExcelError",
    "evaluate_ast",
    "evaluate_formula",
    "evaluate_workbook",
    "is_error_code",
]
