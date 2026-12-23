"""Baskın sütun formül örüntülerinden bağımsız Python mantık modülü üreticisi."""

from __future__ import annotations

import ast
import heapq
import keyword
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from typing import Any

from tablo_otopsi.evaluator import evaluate_formula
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
    format_formula,
    normalize_formula_pattern,
    parse_formula,
)
from tablo_otopsi.models import (
    AuditReport,
    Cell,
    CellDataType,
    DefinedName,
    FindingCategory,
    Sheet,
    Workbook,
    column_letter_to_index,
    index_to_column_letter,
    make_cell_address,
)

_TURKISH_CHAR_MAP = str.maketrans(
    {
        "ç": "c",
        "Ç": "C",
        "ğ": "g",
        "Ğ": "G",
        "ı": "i",
        "İ": "I",
        "ö": "o",
        "Ö": "O",
        "ş": "s",
        "Ş": "S",
        "ü": "u",
        "Ü": "U",
    }
)
_CAMEL_BOUNDARY_1_RE = re.compile(r"([a-z0-9])([A-Z])")
_CAMEL_BOUNDARY_2_RE = re.compile(r"([A-Z]+)([A-Z][a-z])")
_NON_IDENT_RE = re.compile(r"[^a-z0-9_]+")
_MULTI_UNDERSCORE_RE = re.compile(r"_+")
_MAX_CONSTANT_RANGE_CELLS = 2000

_BINARY_HELPER_MAP: dict[str, str] = {
    "+": "_excel_add",
    "-": "_excel_sub",
    "*": "_excel_mul",
    "/": "_excel_div",
    "^": "_excel_pow",
    "&": "_excel_concat",
}
_COMPARISON_OPS = frozenset({"=", "<>", "<", "<=", ">", ">="})

_RUNTIME_HELPERS = '''\
_EXCEL_ERROR_CODES = frozenset(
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
_EXCEL_NUM_RE = re.compile(
    r"^[+-]?(?:(?:\\d+\\.\\d*|\\.\\d+)(?:[eE][+-]?\\d+)?|\\d+(?:[eE][+-]?\\d+)?)$"
)
_EXCEL_INT_RE = re.compile(r"^[+-]?\\d+$")
_EXCEL_CRITERIA_OP_RE = re.compile(r"^(<=|>=|<>|<|>|=)(.*)$", re.DOTALL)


class _ExcelError(str):
    """Excel hata değerini metin sabitlerinden ayıran iç hata tipi."""


def _excel_is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _excel_check_finite(value: int | float) -> int | float | _ExcelError:
    if isinstance(value, float) and not math.isfinite(value):
        return _ExcelError("#NUM!")
    return value


def _excel_to_number(value: Any) -> int | float | _ExcelError:
    if isinstance(value, _ExcelError):
        return value
    if value is None:
        return 0
    if isinstance(value, bool):
        return 1 if value else 0
    if _excel_is_number(value):
        return _excel_check_finite(value)
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped or not _EXCEL_NUM_RE.match(stripped):
            return _ExcelError("#VALUE!")
        if _EXCEL_INT_RE.match(stripped):
            return int(stripped)
        return _excel_check_finite(float(stripped))
    return _ExcelError("#VALUE!")


def _excel_to_bool(value: Any) -> bool | _ExcelError:
    if isinstance(value, _ExcelError):
        return value
    if isinstance(value, bool):
        return value
    if value is None:
        return False
    if _excel_is_number(value):
        if isinstance(value, float) and not math.isfinite(value):
            return _ExcelError("#NUM!")
        return value != 0
    if isinstance(value, str):
        upper = value.strip().upper()
        if upper == "TRUE":
            return True
        if upper == "FALSE":
            return False
        return _ExcelError("#VALUE!")
    return _ExcelError("#VALUE!")


def _excel_to_text(value: Any) -> str | _ExcelError:
    if isinstance(value, _ExcelError):
        return value
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return _ExcelError("#NUM!")
        if value.is_integer():
            return str(int(value))
        return f"{value:.15g}"
    return str(value)


def _excel_compare_values(left: Any, right: Any) -> int | _ExcelError:
    if isinstance(left, _ExcelError):
        return left
    if isinstance(right, _ExcelError):
        return right
    if left is None and right is None:
        return 0
    if left is None:
        if _excel_is_number(right):
            left = 0
        elif isinstance(right, str):
            left = ""
        elif isinstance(right, bool):
            left = False
    elif right is None:
        if _excel_is_number(left):
            right = 0
        elif isinstance(left, str):
            right = ""
        elif isinstance(left, bool):
            right = False

    def _rank(item: Any) -> int:
        if _excel_is_number(item):
            return 0
        if isinstance(item, str):
            return 1
        return 2

    l_rank = _rank(left)
    r_rank = _rank(right)
    if l_rank != r_rank:
        return -1 if l_rank < r_rank else 1
    if l_rank == 0:
        return -1 if left < right else (1 if left > right else 0)
    if l_rank == 1:
        l_str = left.lower()
        r_str = right.lower()
        return -1 if l_str < r_str else (1 if l_str > r_str else 0)
    if left == right:
        return 0
    return -1 if (not left and right) else 1


def _excel_cmp(op: str, left: Any, right: Any) -> bool | _ExcelError:
    res = _excel_compare_values(left, right)
    if isinstance(res, _ExcelError):
        return res
    if op == "=":
        return res == 0
    if op == "<>":
        return res != 0
    if op == "<":
        return res < 0
    if op == "<=":
        return res <= 0
    if op == ">":
        return res > 0
    if op == ">=":
        return res >= 0
    return _ExcelError("#VALUE!")


def _excel_pos(value: Any) -> int | float | _ExcelError:
    return _excel_to_number(value)


def _excel_neg(value: Any) -> int | float | _ExcelError:
    num = _excel_to_number(value)
    if isinstance(num, _ExcelError):
        return num
    return _excel_check_finite(-num)


def _excel_add(left: Any, right: Any) -> int | float | _ExcelError:
    l_num = _excel_to_number(left)
    if isinstance(l_num, _ExcelError):
        return l_num
    r_num = _excel_to_number(right)
    if isinstance(r_num, _ExcelError):
        return r_num
    return _excel_check_finite(l_num + r_num)


def _excel_sub(left: Any, right: Any) -> int | float | _ExcelError:
    l_num = _excel_to_number(left)
    if isinstance(l_num, _ExcelError):
        return l_num
    r_num = _excel_to_number(right)
    if isinstance(r_num, _ExcelError):
        return r_num
    return _excel_check_finite(l_num - r_num)


def _excel_mul(left: Any, right: Any) -> int | float | _ExcelError:
    l_num = _excel_to_number(left)
    if isinstance(l_num, _ExcelError):
        return l_num
    r_num = _excel_to_number(right)
    if isinstance(r_num, _ExcelError):
        return r_num
    return _excel_check_finite(l_num * r_num)


def _excel_div(left: Any, right: Any) -> int | float | _ExcelError:
    l_num = _excel_to_number(left)
    if isinstance(l_num, _ExcelError):
        return l_num
    r_num = _excel_to_number(right)
    if isinstance(r_num, _ExcelError):
        return r_num
    if r_num == 0:
        return _ExcelError("#DIV/0!")
    return _excel_check_finite(l_num / r_num)


def _excel_pow(left: Any, right: Any) -> int | float | _ExcelError:
    l_num = _excel_to_number(left)
    if isinstance(l_num, _ExcelError):
        return l_num
    r_num = _excel_to_number(right)
    if isinstance(r_num, _ExcelError):
        return r_num
    if l_num == 0 and r_num < 0:
        return _ExcelError("#DIV/0!")
    if l_num == 0 and r_num == 0:
        return _ExcelError("#NUM!")
    if l_num < 0 and not float(r_num).is_integer():
        return _ExcelError("#NUM!")
    try:
        powered = l_num**r_num
    except (OverflowError, ZeroDivisionError, ValueError):
        return _ExcelError("#NUM!")
    if isinstance(powered, complex):
        return _ExcelError("#NUM!")
    return _excel_check_finite(powered)


def _excel_concat(left: Any, right: Any) -> str | _ExcelError:
    l_txt = _excel_to_text(left)
    if isinstance(l_txt, _ExcelError):
        return l_txt
    r_txt = _excel_to_text(right)
    if isinstance(r_txt, _ExcelError):
        return r_txt
    return l_txt + r_txt


def _excel_if(cond: Any, true_fn: Any, false_fn: Any) -> Any:
    flag = _excel_to_bool(cond)
    if isinstance(flag, _ExcelError):
        return flag
    return true_fn() if flag else false_fn()


def _excel_ifs(pairs: list[tuple[Any, Any]]) -> Any:
    for cond_fn, val_fn in pairs:
        flag = _excel_to_bool(cond_fn())
        if isinstance(flag, _ExcelError):
            return flag
        if flag:
            return val_fn()
    return _ExcelError("#N/A")


def _excel_iferror(expr_fn: Any, fallback_fn: Any) -> Any:
    value = expr_fn()
    if isinstance(value, _ExcelError):
        return fallback_fn()
    return value


def _excel_ifna(expr_fn: Any, fallback_fn: Any) -> Any:
    value = expr_fn()
    if isinstance(value, _ExcelError) and str(value) == "#N/A":
        return fallback_fn()
    return value


def _excel_switch(expr: Any, cases: list[tuple[Any, Any]], default_fn: Any = None) -> Any:
    if isinstance(expr, _ExcelError):
        return expr
    for case_val, val_fn in cases:
        if _excel_cmp("=", expr, case_val) is True:
            return val_fn()
    if default_fn is not None:
        return default_fn()
    return _ExcelError("#N/A")


def _excel_flatten(items: list[Any]) -> list[Any]:
    out: list[Any] = []
    for item in items:
        if isinstance(item, (list, tuple)):
            for sub in item:
                if isinstance(sub, (list, tuple)):
                    out.extend(sub)
                else:
                    out.append(sub)
        else:
            out.append(item)
    return out


def _excel_collect_numbers(
    items: list[Any],
    *,
    ignore_direct_none: bool = False,
) -> list[int | float] | _ExcelError:
    numbers: list[int | float] = []
    for item in items:
        if isinstance(item, (list, tuple)):
            for sub in _excel_flatten([item]):
                if isinstance(sub, _ExcelError):
                    return sub
                if _excel_is_number(sub):
                    numbers.append(sub)
        else:
            if isinstance(item, _ExcelError):
                return item
            if item is None and ignore_direct_none:
                continue
            num = _excel_to_number(item)
            if isinstance(num, _ExcelError):
                return num
            numbers.append(num)
    return numbers


def _excel_and(items: list[Any]) -> bool | _ExcelError:
    seen = False
    result = True
    for item in _excel_flatten(items):
        if isinstance(item, _ExcelError):
            return item
        if item is None:
            continue
        flag = _excel_to_bool(item)
        if isinstance(flag, _ExcelError):
            return flag
        seen = True
        result = result and flag
    return result if seen else _ExcelError("#VALUE!")


def _excel_or(items: list[Any]) -> bool | _ExcelError:
    seen = False
    result = False
    for item in _excel_flatten(items):
        if isinstance(item, _ExcelError):
            return item
        if item is None:
            continue
        flag = _excel_to_bool(item)
        if isinstance(flag, _ExcelError):
            return flag
        seen = True
        result = result or flag
    return result if seen else _ExcelError("#VALUE!")


def _excel_not(value: Any) -> bool | _ExcelError:
    flag = _excel_to_bool(value)
    if isinstance(flag, _ExcelError):
        return flag
    return not flag


def _excel_sum(items: list[Any]) -> int | float | _ExcelError:
    nums = _excel_collect_numbers(items, ignore_direct_none=False)
    if isinstance(nums, _ExcelError):
        return nums
    if not nums:
        return 0
    if all(isinstance(n, int) for n in nums):
        return sum(nums)
    return _excel_check_finite(float(sum(nums)))


def _excel_average(items: list[Any]) -> int | float | _ExcelError:
    nums = _excel_collect_numbers(items, ignore_direct_none=True)
    if isinstance(nums, _ExcelError):
        return nums
    if not nums:
        return _ExcelError("#DIV/0!")
    return _excel_check_finite(sum(nums) / len(nums))


def _excel_min(items: list[Any]) -> int | float | _ExcelError:
    nums = _excel_collect_numbers(items, ignore_direct_none=True)
    if isinstance(nums, _ExcelError):
        return nums
    return min(nums) if nums else 0


def _excel_max(items: list[Any]) -> int | float | _ExcelError:
    nums = _excel_collect_numbers(items, ignore_direct_none=True)
    if isinstance(nums, _ExcelError):
        return nums
    return max(nums) if nums else 0


def _excel_count(items: list[Any]) -> int:
    count = 0
    for item in items:
        if isinstance(item, (list, tuple)):
            for sub in _excel_flatten([item]):
                if _excel_is_number(sub):
                    count += 1
        elif isinstance(item, _ExcelError) or item is None:
            continue
        elif _excel_is_number(item) or isinstance(item, bool):
            count += 1
        elif isinstance(item, str) and _EXCEL_NUM_RE.match(item.strip()):
            count += 1
    return count


def _excel_counta(items: list[Any]) -> int:
    return sum(1 for item in _excel_flatten(items) if item is not None)


def _excel_round(value: Any, digits: Any) -> int | float | _ExcelError:
    num = _excel_to_number(value)
    if isinstance(num, _ExcelError):
        return num
    d_num = _excel_to_number(digits)
    if isinstance(d_num, _ExcelError):
        return d_num
    try:
        d_int = int(d_num)
        dec = Decimal(str(num))
        quant = Decimal(1).scaleb(-d_int)
        rounded = dec.quantize(quant, rounding=ROUND_HALF_UP)
        if d_int <= 0:
            return int(rounded)
        out = float(rounded)
        return 0.0 if out == 0 else out
    except (InvalidOperation, OverflowError, ValueError):
        return _ExcelError("#NUM!")


def _excel_abs(value: Any) -> int | float | _ExcelError:
    num = _excel_to_number(value)
    if isinstance(num, _ExcelError):
        return num
    return abs(num)


def _excel_int(value: Any) -> int | _ExcelError:
    num = _excel_to_number(value)
    if isinstance(num, _ExcelError):
        return num
    return math.floor(num)


def _excel_wildcard_regex(pattern: str) -> re.Pattern[str]:
    parts = ["^"]
    idx = 0
    while idx < len(pattern):
        ch = pattern[idx]
        if ch == "~" and idx + 1 < len(pattern) and pattern[idx + 1] in {"*", "?", "~"}:
            parts.append(re.escape(pattern[idx + 1]))
            idx += 2
        elif ch == "*":
            parts.append(".*")
            idx += 1
        elif ch == "?":
            parts.append(".")
            idx += 1
        else:
            parts.append(re.escape(ch))
            idx += 1
    parts.append("$")
    return re.compile("".join(parts), re.IGNORECASE | re.DOTALL)


def _excel_has_wildcard(pattern: str) -> bool:
    idx = 0
    while idx < len(pattern):
        ch = pattern[idx]
        if ch == "~" and idx + 1 < len(pattern) and pattern[idx + 1] in {"*", "?", "~"}:
            idx += 2
            continue
        if ch in {"*", "?"}:
            return True
        idx += 1
    return False


def _excel_unescape(pattern: str) -> str:
    chars: list[str] = []
    idx = 0
    while idx < len(pattern):
        ch = pattern[idx]
        if ch == "~" and idx + 1 < len(pattern) and pattern[idx + 1] in {"*", "?", "~"}:
            chars.append(pattern[idx + 1])
            idx += 2
        else:
            chars.append(ch)
            idx += 1
    return "".join(chars)


def _excel_match_criteria(candidate: Any, criteria: Any) -> bool:
    if isinstance(criteria, _ExcelError):
        return isinstance(candidate, _ExcelError) and str(candidate) == str(criteria)
    if criteria is None:
        return (
            candidate is None
            or candidate == ""
            or (_excel_is_number(candidate) and candidate == 0)
        )
    if isinstance(criteria, bool):
        return isinstance(candidate, bool) and candidate == criteria
    if _excel_is_number(criteria):
        return _excel_is_number(candidate) and candidate == criteria
    if not isinstance(criteria, str):
        return candidate == criteria
    match = _EXCEL_CRITERIA_OP_RE.match(criteria)
    op, rhs = (match.group(1), match.group(2)) if match else ("=", criteria)
    if op in {"=", "<>"}:
        neg = op == "<>"
        if rhs == "":
            matched = candidate is None or candidate == ""
        elif _excel_has_wildcard(rhs):
            matched = isinstance(candidate, str) and bool(
                _excel_wildcard_regex(rhs).match(candidate)
            )
        elif _EXCEL_NUM_RE.match(rhs.strip()):
            stripped = rhs.strip()
            num_rhs = int(stripped) if _EXCEL_INT_RE.match(stripped) else float(stripped)
            matched = _excel_is_number(candidate) and candidate == num_rhs
        elif rhs.strip().upper() in {"TRUE", "FALSE"}:
            b_rhs = rhs.strip().upper() == "TRUE"
            matched = isinstance(candidate, bool) and candidate == b_rhs
        else:
            matched = (
                isinstance(candidate, str)
                and candidate.lower() == _excel_unescape(rhs).lower()
            )
        return (not matched) if neg else matched
    if _EXCEL_NUM_RE.match(rhs.strip()):
        if not _excel_is_number(candidate):
            return False
        num_rhs = int(rhs.strip()) if _EXCEL_INT_RE.match(rhs.strip()) else float(rhs.strip())
        return _excel_cmp(op, candidate, num_rhs) is True
    if not isinstance(candidate, str):
        return False
    return _excel_cmp(op, candidate, rhs) is True


def _excel_countif(rng: Any, criteria: Any) -> int:
    if isinstance(criteria, _ExcelError):
        return 0
    return sum(1 for item in _excel_flatten([rng]) if _excel_match_criteria(item, criteria))


def _excel_sumif(crit_rng: Any, criteria: Any, sum_rng: Any = None) -> int | float | _ExcelError:
    if isinstance(criteria, _ExcelError):
        return 0
    c_items = _excel_flatten([crit_rng])
    s_items = c_items if sum_rng is None else _excel_flatten([sum_rng])
    nums: list[int | float] = []
    for idx, crit_val in enumerate(c_items):
        if _excel_match_criteria(crit_val, criteria) and idx < len(s_items):
            val = s_items[idx]
            if isinstance(val, _ExcelError):
                return val
            if _excel_is_number(val):
                nums.append(val)
    return _excel_sum(nums)


def _excel_as_matrix(value: Any) -> tuple[tuple[Any, ...], ...] | _ExcelError:
    if isinstance(value, _ExcelError):
        return value
    if isinstance(value, (list, tuple)):
        if not value:
            return ()
        if isinstance(value[0], (list, tuple)):
            return tuple(tuple(row) for row in value)
        return (tuple(value),)
    return ((value,),)


def _excel_search_vector(lookup_value: Any, items: list[Any], match_type: int) -> int | None:
    if lookup_value is None:
        lookup_value = 0
    if match_type == 0:
        regex = (
            _excel_wildcard_regex(lookup_value)
            if isinstance(lookup_value, str) and _excel_has_wildcard(lookup_value)
            else None
        )
        for idx, cand in enumerate(items):
            if isinstance(cand, _ExcelError) or cand is None:
                continue
            if isinstance(lookup_value, str) and isinstance(cand, str):
                if regex is not None:
                    ok = bool(regex.match(cand))
                else:
                    ok = cand.lower() == _excel_unescape(lookup_value).lower()
                if ok:
                    return idx
            elif (
                _excel_is_number(lookup_value)
                and _excel_is_number(cand)
                and cand == lookup_value
            ):
                return idx
            elif (
                isinstance(lookup_value, bool)
                and isinstance(cand, bool)
                and cand == lookup_value
            ):
                return idx
        return None
    best_idx: int | None = None
    for idx, cand in enumerate(items):
        if isinstance(cand, _ExcelError) or cand is None:
            continue
        same = (
            (_excel_is_number(lookup_value) and _excel_is_number(cand))
            or (isinstance(lookup_value, str) and isinstance(cand, str))
            or (isinstance(lookup_value, bool) and isinstance(cand, bool))
        )
        if not same:
            continue
        cmp_res = _excel_compare_values(cand, lookup_value)
        if isinstance(cmp_res, _ExcelError):
            continue
        if (match_type > 0 and cmp_res <= 0) or (match_type < 0 and cmp_res >= 0):
            best_idx = idx
        else:
            break
    return best_idx


def _excel_match(lookup_value: Any, lookup_rng: Any, match_type: Any = 1) -> int | _ExcelError:
    if isinstance(lookup_value, _ExcelError):
        return lookup_value
    matrix = _excel_as_matrix(lookup_rng)
    if isinstance(matrix, _ExcelError):
        return matrix
    mt_num = _excel_to_number(match_type)
    if isinstance(mt_num, _ExcelError):
        return mt_num
    num_rows = len(matrix)
    num_cols = len(matrix[0]) if num_rows else 0
    if num_rows > 1 and num_cols > 1:
        return _ExcelError("#N/A")
    vector = list(matrix[0]) if num_rows == 1 else [row[0] for row in matrix]
    found = _excel_search_vector(lookup_value, vector, int(mt_num))
    return _ExcelError("#N/A") if found is None else found + 1


def _excel_vlookup(lookup_value: Any, table: Any, col_index: Any, approx: Any = True) -> Any:
    if isinstance(lookup_value, _ExcelError):
        return lookup_value
    matrix = _excel_as_matrix(table)
    if isinstance(matrix, _ExcelError):
        return matrix
    c_num = _excel_to_number(col_index)
    if isinstance(c_num, _ExcelError):
        return c_num
    c_idx = int(c_num)
    if c_idx < 1:
        return _ExcelError("#VALUE!")
    num_cols = len(matrix[0]) if matrix else 0
    if c_idx > num_cols:
        return _ExcelError("#REF!")
    ap_bool = _excel_to_bool(approx)
    if isinstance(ap_bool, _ExcelError):
        return ap_bool
    first_col = [row[0] for row in matrix]
    found = _excel_search_vector(lookup_value, first_col, 1 if ap_bool else 0)
    if found is None:
        return _ExcelError("#N/A")
    return matrix[found][c_idx - 1]


def _excel_index(array: Any, row_num: Any, col_num: Any = None) -> Any:
    matrix = _excel_as_matrix(array)
    if isinstance(matrix, _ExcelError):
        return matrix
    r_num = _excel_to_number(row_num)
    if isinstance(r_num, _ExcelError):
        return r_num
    r_idx = int(r_num)
    num_rows = len(matrix)
    num_cols = len(matrix[0]) if num_rows else 0
    if col_num is None:
        if num_rows == 1 and num_cols > 1:
            c_idx = r_idx
            r_idx = 1
        else:
            c_idx = 1 if num_cols == 1 else 0
    else:
        c_num = _excel_to_number(col_num)
        if isinstance(c_num, _ExcelError):
            return c_num
        c_idx = int(c_num)
    if r_idx < 0 or c_idx < 0:
        return _ExcelError("#VALUE!")
    if r_idx > num_rows or c_idx > num_cols:
        return _ExcelError("#REF!")
    if r_idx == 0 and c_idx == 0:
        return matrix
    if r_idx == 0:
        return tuple((matrix[r][c_idx - 1],) for r in range(num_rows))
    if c_idx == 0:
        return (matrix[r_idx - 1],)
    return matrix[r_idx - 1][c_idx - 1]


def _get_input(row: Mapping[str, Any], header: str, col_letter: str, field_name: str) -> Any:
    if header in row:
        return row[header]
    if col_letter in row:
        return row[col_letter]
    if field_name in row:
        return row[field_name]
    return None'''


class TranspilationError(ValueError):
    """Sayfa mantığı Python koduna dönüştürülemediğinde fırlatılan hata."""


@dataclass(frozen=True, slots=True)
class TranspiledColumn:
    """Dönüştürülen baskın formüllü bir sütunun üstveri özeti."""

    col_letter: str
    col_index: int
    header: str
    field_name: str
    formula_pattern: str
    sample_formula: str
    sample_row: int
    dependencies: tuple[str, ...] = ()
    has_external_link: bool = False

    def to_dict(self) -> dict[str, Any]:
        return {
            "col_letter": self.col_letter,
            "col_index": self.col_index,
            "header": self.header,
            "field_name": self.field_name,
            "formula_pattern": self.formula_pattern,
            "sample_formula": self.sample_formula,
            "sample_row": self.sample_row,
            "dependencies": list(self.dependencies),
            "has_external_link": self.has_external_link,
        }


@dataclass(slots=True)
class TranspilationResult:
    """Bir çalışma sayfasının şema çıkarımı ve üretilen Python kaynak kodu."""

    sheet_name: str
    header_row: int | None
    data_start_row: int
    data_end_row: int
    input_columns: list[str] = field(default_factory=list)
    calculated_columns: list[str] = field(default_factory=list)
    headers_by_col: dict[str, str] = field(default_factory=dict)
    field_names_by_col: dict[str, str] = field(default_factory=dict)
    columns: dict[str, TranspiledColumn] = field(default_factory=dict)
    external_columns: list[str] = field(default_factory=list)
    constants: dict[str, Any] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    source_code: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "sheet_name": self.sheet_name,
            "header_row": self.header_row,
            "data_start_row": self.data_start_row,
            "data_end_row": self.data_end_row,
            "input_columns": list(self.input_columns),
            "calculated_columns": list(self.calculated_columns),
            "headers_by_col": dict(self.headers_by_col),
            "field_names_by_col": dict(self.field_names_by_col),
            "columns": {k: v.to_dict() for k, v in self.columns.items()},
            "external_columns": list(self.external_columns),
            "constants": dict(self.constants),
            "warnings": list(self.warnings),
            "source_code": self.source_code,
        }


def sanitize_identifier(raw: str, fallback: str) -> str:
    """Türkçe başlık metnini geçerli ve okunabilir bir Python değişken adına çevirir."""
    translated = raw.translate(_TURKISH_CHAR_MAP).strip()
    translated = _CAMEL_BOUNDARY_1_RE.sub(r"\1_\2", translated)
    translated = _CAMEL_BOUNDARY_2_RE.sub(r"\1_\2", translated)
    cleaned = _NON_IDENT_RE.sub("_", translated.lower())
    cleaned = _MULTI_UNDERSCORE_RE.sub("_", cleaned).strip("_")
    if not cleaned:
        cleaned = fallback.lower()
    if cleaned[0].isdigit():
        cleaned = f"col_{cleaned}"
    if keyword.iskeyword(cleaned):
        cleaned = f"{cleaned}_col"
    return cleaned


def _select_sheet(workbook: Workbook, sheet_name: str | None) -> Sheet:
    if not workbook.sheets:
        raise TranspilationError("Çalışma kitabında dönüştürülecek sayfa yok.")
    if sheet_name is None:
        return max(
            workbook.sheets,
            key=lambda s: (
                sum(1 for c in s.cells.values() if c.has_formula),
                len(s.cells),
                -s.index,
            ),
        )
    sheet = workbook.get_sheet(sheet_name)
    if sheet is None:
        raise TranspilationError(f"Sayfa bulunamadı: {sheet_name!r}")
    return sheet


def _detect_header_row(sheet: Sheet) -> int | None:
    if not sheet.cells:
        return None
    rows_map: dict[int, list[Cell]] = defaultdict(list)
    first_formula_row: int | None = None
    for cell in sheet.cells.values():
        if not cell.is_empty:
            rows_map[cell.row].append(cell)
        if cell.has_formula:
            if first_formula_row is None or cell.row < first_formula_row:
                first_formula_row = cell.row

    max_candidate = (
        first_formula_row - 1
        if first_formula_row is not None and first_formula_row > 1
        else min(5, max(rows_map))
    )
    if max_candidate < 1:
        return None

    best_row: int | None = None
    best_score: tuple[int, int] = (-1, -1)
    for row_num in range(1, max_candidate + 1):
        row_cells = rows_map.get(row_num, [])
        if not row_cells:
            continue
        if any(cell.has_formula for cell in row_cells):
            continue
        string_count = sum(1 for cell in row_cells if cell.data_type == CellDataType.STRING)
        non_string_count = len(row_cells) - string_count
        if string_count == 0 or non_string_count > 0:
            continue
        score = (string_count, row_num)
        if score > best_score:
            best_score = score
            best_row = row_num

    if best_row is None:
        return None

    # Tek satırlık başlık dışı tabloları yanlışlıkla başlık olarak işaretleme.
    has_data_below = any(r > best_row for r in rows_map)
    if not has_data_below:
        return None
    return best_row


def _resolve_sheet_name(workbook: Workbook, raw_name: str | None, fallback: str) -> str:
    if raw_name is None:
        return fallback
    if workbook.get_sheet(raw_name) is not None:
        return raw_name
    lowered = raw_name.lower()
    for sheet in workbook.sheets:
        if sheet.name.lower() == lowered:
            return sheet.name
    return raw_name


def _resolve_defined_name(
    workbook: Workbook,
    name: str,
    current_sheet: str,
    prefix_sheet: str | None,
) -> DefinedName | None:
    lowered = name.lower()
    scope_sheet = _resolve_sheet_name(workbook, prefix_sheet, current_sheet).lower()
    for dn in workbook.defined_names:
        if dn.scope is not None and dn.scope.lower() == scope_sheet and dn.name.lower() == lowered:
            return dn
    for dn in workbook.defined_names:
        if dn.scope is None and dn.name.lower() == lowered:
            return dn
    return None


def _build_unique_field_names(
    col_letters: list[str],
    headers_by_col: dict[str, str],
) -> dict[str, str]:
    used: set[str] = set()
    result: dict[str, str] = {}
    for col_letter in col_letters:
        raw_header = headers_by_col[col_letter]
        base = sanitize_identifier(raw_header, fallback=f"col_{col_letter.lower()}")
        candidate = base
        counter = 2
        while candidate in used or candidate.startswith("_"):
            candidate = f"{base}_{counter}"
            counter += 1
        used.add(candidate)
        result[col_letter] = candidate
    return result


def _collect_same_row_deps(
    ast_node: FormulaNode,
    current_sheet: str,
    sample_row: int,
    workbook: Workbook,
) -> tuple[set[str], bool]:
    deps: set[str] = set()
    has_external = False

    def _walk(node: FormulaNode) -> None:
        nonlocal has_external
        if isinstance(node, CellRefNode):
            if node.external_book is not None:
                has_external = True
                return
            target_sheet = _resolve_sheet_name(workbook, node.sheet, current_sheet)
            if target_sheet == current_sheet and not node.row_abs and node.row == sample_row:
                deps.add(node.col.upper())
            return
        if isinstance(node, RangeRefNode):
            if node.start.external_book is not None or node.end.external_book is not None:
                has_external = True
                return
            start_sheet = _resolve_sheet_name(workbook, node.start.sheet, current_sheet)
            end_sheet = _resolve_sheet_name(workbook, node.end.sheet, start_sheet)
            if (
                start_sheet == current_sheet
                and end_sheet == current_sheet
                and not node.start.row_abs
                and not node.end.row_abs
                and node.start.row == sample_row
                and node.end.row == sample_row
            ):
                c1, c2 = sorted((node.start.col_index, node.end.col_index))
                for c_idx in range(c1, c2 + 1):
                    deps.add(index_to_column_letter(c_idx))
            return
        if isinstance(node, AxisRangeNode):
            if node.external_book is not None:
                has_external = True
            return
        if isinstance(node, NameRefNode):
            if node.external_book is not None:
                has_external = True
            return
        if isinstance(node, UnaryOpNode):
            _walk(node.operand)
            return
        if isinstance(node, BinaryOpNode):
            _walk(node.left)
            _walk(node.right)
            return
        if isinstance(node, FuncCallNode):
            for arg in node.args:
                _walk(arg)

    _walk(ast_node)
    return deps, has_external


def _topological_sort_columns(
    calc_cols: list[str],
    deps_by_col: dict[str, set[str]],
) -> tuple[list[str], list[str]]:
    calc_set = set(calc_cols)
    in_degree: dict[str, int] = {}
    dependents: dict[str, set[str]] = defaultdict(set)

    for col in calc_cols:
        col_deps = {d for d in deps_by_col.get(col, set()) if d in calc_set and d != col}
        in_degree[col] = len(col_deps)
        for dep in col_deps:
            dependents[dep].add(col)

    heap = [
        (column_letter_to_index(col), col) for col, deg in in_degree.items() if deg == 0
    ]
    heapq.heapify(heap)
    order: list[str] = []

    while heap:
        _, current = heapq.heappop(heap)
        order.append(current)
        for nxt in sorted(dependents.get(current, ()), key=column_letter_to_index):
            in_degree[nxt] -= 1
            if in_degree[nxt] == 0:
                heapq.heappush(heap, (column_letter_to_index(nxt), nxt))

    cyclic = sorted(
        (col for col, deg in in_degree.items() if deg > 0),
        key=column_letter_to_index,
    )
    order.extend(cyclic)
    return order, cyclic


class _CodeEmitter:
    """AST düğümlerini bağımsız Python ifade dizelerine dönüştüren iç yardımcı."""

    def __init__(
        self,
        workbook: Workbook,
        sheet: Sheet,
        field_names_by_col: dict[str, str],
        headers_by_col: dict[str, str],
        warnings: list[str],
    ) -> None:
        self.workbook = workbook
        self.sheet = sheet
        self.field_names_by_col = field_names_by_col
        self.headers_by_col = headers_by_col
        self.warnings = warnings
        self.constants: dict[str, Any] = {}
        self._const_names: dict[str, str] = {}
        self._const_counter = 0

    def _register_constant(self, key: str, value: Any, prefix: str = "_CONST") -> str:
        if key in self._const_names:
            return self._const_names[key]
        self._const_counter += 1
        name = f"{prefix}_{self._const_counter}"
        self._const_names[key] = name
        self.constants[name] = value
        return name

    def _read_cell_constant(self, sheet_name: str, col_letter: str, row: int) -> Any:
        cell = self.workbook.get_cell(sheet_name, f"{col_letter}{row}")
        if cell is None:
            return None
        if cell.data_type == CellDataType.ERROR and isinstance(cell.value, str):
            return ("__excel_error__", cell.value)
        return cell.value

    def _format_const_literal(self, value: Any) -> str:
        if isinstance(value, tuple) and len(value) == 2 and value[0] == "__excel_error__":
            return f"_ExcelError({value[1]!r})"
        if isinstance(value, tuple):
            inner = ", ".join(self._format_const_literal(v) for v in value)
            return f"({inner},)" if len(value) == 1 else f"({inner})"
        if isinstance(value, list):
            inner = ", ".join(self._format_const_literal(v) for v in value)
            return f"[{inner}]"
        return repr(value)

    def render_constants(self) -> list[str]:
        lines: list[str] = []
        for name, val in self.constants.items():
            lines.append(f"{name} = {self._format_const_literal(val)}")
        return lines

    def _materialize_range(self, node: RangeRefNode) -> tuple[tuple[Any, ...], ...] | None:
        start_sheet = _resolve_sheet_name(self.workbook, node.start.sheet, self.sheet.name)
        end_sheet = _resolve_sheet_name(self.workbook, node.end.sheet, start_sheet)
        if start_sheet != end_sheet:
            return None
        c1, c2 = sorted((node.start.col_index, node.end.col_index))
        r1, r2 = sorted((node.start.row, node.end.row))
        if (c2 - c1 + 1) * (r2 - r1 + 1) > _MAX_CONSTANT_RANGE_CELLS:
            return None
        rows: list[tuple[Any, ...]] = []
        for r in range(r1, r2 + 1):
            row_vals: list[Any] = []
            for c in range(c1, c2 + 1):
                row_vals.append(
                    self._read_cell_constant(start_sheet, index_to_column_letter(c), r)
                )
            rows.append(tuple(row_vals))
        return tuple(rows)

    def _materialize_axis_range(self, node: AxisRangeNode) -> tuple[tuple[Any, ...], ...] | None:
        target_name = _resolve_sheet_name(self.workbook, node.sheet, self.sheet.name)
        target_sheet = self.workbook.get_sheet(target_name)
        if target_sheet is None:
            return None
        if node.kind == "col":
            c1, c2 = sorted(
                (column_letter_to_index(str(node.start)), column_letter_to_index(str(node.end)))
            )
            max_r = target_sheet.max_row or max(
                (c.row for c in target_sheet.cells.values()), default=1
            )
            r1, r2 = 1, max(max_r, 1)
        else:
            r1, r2 = sorted((int(node.start), int(node.end)))
            max_c = target_sheet.max_col or max(
                (c.col for c in target_sheet.cells.values()), default=1
            )
            c1, c2 = 1, max(max_c, 1)
        if (c2 - c1 + 1) * (r2 - r1 + 1) > _MAX_CONSTANT_RANGE_CELLS:
            return None
        rows: list[tuple[Any, ...]] = []
        for r in range(r1, r2 + 1):
            row_vals = [
                self._read_cell_constant(target_name, index_to_column_letter(c), r)
                for c in range(c1, c2 + 1)
            ]
            rows.append(tuple(row_vals))
        return tuple(rows)

    def emit(self, node: FormulaNode, sample_row: int, current_col: str) -> str:
        if isinstance(node, NumberNode):
            return repr(node.value)
        if isinstance(node, StringNode):
            return repr(node.value)
        if isinstance(node, BooleanNode):
            return "True" if node.value else "False"
        if isinstance(node, ErrorNode):
            return f"_ExcelError({node.code!r})"

        if isinstance(node, CellRefNode):
            if node.external_book is not None:
                return '_ExcelError("#REF!")'
            target_sheet = _resolve_sheet_name(self.workbook, node.sheet, self.sheet.name)
            col_letter = node.col.upper()
            if target_sheet == self.sheet.name and not node.row_abs and node.row == sample_row:
                if col_letter == current_col:
                    field_name = self.field_names_by_col.get(col_letter, col_letter.lower())
                    header = self.headers_by_col.get(col_letter, col_letter)
                    return f"_get_input(row, {header!r}, {col_letter!r}, {field_name!r})"
                var_name = self.field_names_by_col.get(col_letter)
                if var_name is not None:
                    return var_name
                return "None"
            const_val = self._read_cell_constant(target_sheet, col_letter, node.row)
            key = make_cell_address(target_sheet, f"{col_letter}{node.row}")
            if not node.row_abs and target_sheet == self.sheet.name and node.row != sample_row:
                self.warnings.append(
                    f"{current_col} sütununda satırlar arası göreli başvuru tespit edildi: {key}."
                )
            return self._register_constant(key, const_val, prefix="_CELL")

        if isinstance(node, RangeRefNode):
            if node.start.external_book is not None or node.end.external_book is not None:
                return '_ExcelError("#REF!")'
            start_sheet = _resolve_sheet_name(self.workbook, node.start.sheet, self.sheet.name)
            end_sheet = _resolve_sheet_name(self.workbook, node.end.sheet, start_sheet)
            if (
                start_sheet == self.sheet.name
                and end_sheet == self.sheet.name
                and not node.start.row_abs
                and not node.end.row_abs
                and node.start.row == sample_row
                and node.end.row == sample_row
            ):
                c1, c2 = sorted((node.start.col_index, node.end.col_index))
                items = [
                    self.field_names_by_col.get(index_to_column_letter(c), "None")
                    for c in range(c1, c2 + 1)
                ]
                return f"[{', '.join(items)}]"
            matrix = self._materialize_range(node)
            if matrix is None:
                return '_ExcelError("#REF!")'
            key = f"RANGE:{format_formula(node)}"
            return self._register_constant(key, matrix, prefix="_RANGE")

        if isinstance(node, AxisRangeNode):
            if node.external_book is not None:
                return '_ExcelError("#REF!")'
            matrix = self._materialize_axis_range(node)
            if matrix is None:
                return '_ExcelError("#REF!")'
            key = f"AXIS:{format_formula(node)}"
            return self._register_constant(key, matrix, prefix="_RANGE")

        if isinstance(node, NameRefNode):
            if node.external_book is not None:
                return '_ExcelError("#REF!")'
            dn = _resolve_defined_name(self.workbook, node.name, self.sheet.name, node.sheet)
            if dn is None or not dn.formula:
                return '_ExcelError("#NAME?")'
            try:
                val = evaluate_formula(dn.formula, current_sheet=self.sheet.name)
            except Exception:
                return '_ExcelError("#VALUE!")'
            if isinstance(val, str) and val.startswith("#"):
                return f"_ExcelError({val!r})"
            name_key = f"NAME:{dn.scope or ''}:{dn.name}"
            return self._register_constant(name_key, val, prefix="_NAME")

        if isinstance(node, UnaryOpNode):
            operand = self.emit(node.operand, sample_row, current_col)
            if node.op == "+":
                return f"_excel_pos({operand})"
            if node.op == "-":
                return f"_excel_neg({operand})"
            if node.op == "%":
                return f"_excel_div({operand}, 100)"
            return '_ExcelError("#VALUE!")'

        if isinstance(node, BinaryOpNode):
            left = self.emit(node.left, sample_row, current_col)
            right = self.emit(node.right, sample_row, current_col)
            if node.op in _COMPARISON_OPS:
                return f"_excel_cmp({node.op!r}, {left}, {right})"
            helper = _BINARY_HELPER_MAP.get(node.op)
            if helper is not None:
                return f"{helper}({left}, {right})"
            return '_ExcelError("#VALUE!")'

        if isinstance(node, FuncCallNode):
            return self._emit_func_call(node, sample_row, current_col)

        return '_ExcelError("#VALUE!")'

    def _emit_func_call(self, node: FuncCallNode, sample_row: int, current_col: str) -> str:
        fn = node.name.upper()
        args = node.args

        if fn == "IF":
            if len(args) not in {2, 3}:
                return '_ExcelError("#VALUE!")'
            cond = self.emit(args[0], sample_row, current_col)
            t_expr = self.emit(args[1], sample_row, current_col)
            f_expr = self.emit(args[2], sample_row, current_col) if len(args) == 3 else "False"
            return f"_excel_if({cond}, lambda: {t_expr}, lambda: {f_expr})"

        if fn == "IFS":
            if len(args) < 2 or len(args) % 2 != 0:
                return '_ExcelError("#VALUE!")'
            pairs = [
                f"(lambda: {self.emit(args[i], sample_row, current_col)}, "
                f"lambda: {self.emit(args[i + 1], sample_row, current_col)})"
                for i in range(0, len(args), 2)
            ]
            return f"_excel_ifs([{', '.join(pairs)}])"

        if fn == "IFERROR":
            if len(args) != 2:
                return '_ExcelError("#VALUE!")'
            first = self.emit(args[0], sample_row, current_col)
            second = self.emit(args[1], sample_row, current_col)
            return f"_excel_iferror(lambda: {first}, lambda: {second})"

        if fn == "IFNA":
            if len(args) != 2:
                return '_ExcelError("#VALUE!")'
            first = self.emit(args[0], sample_row, current_col)
            second = self.emit(args[1], sample_row, current_col)
            return f"_excel_ifna(lambda: {first}, lambda: {second})"

        if fn == "SWITCH":
            if len(args) < 3:
                return '_ExcelError("#VALUE!")'
            expr = self.emit(args[0], sample_row, current_col)
            tail_len = len(args) - 1
            pair_count = tail_len // 2
            cases = [
                f"({self.emit(args[1 + i * 2], sample_row, current_col)}, "
                f"lambda: {self.emit(args[2 + i * 2], sample_row, current_col)})"
                for i in range(pair_count)
            ]
            default_arg = "None"
            if tail_len % 2 == 1:
                default_arg = f"lambda: {self.emit(args[-1], sample_row, current_col)}"
            return f"_excel_switch({expr}, [{', '.join(cases)}], {default_arg})"

        rendered = [self.emit(arg, sample_row, current_col) for arg in args]
        if fn == "AND":
            return f"_excel_and([{', '.join(rendered)}])"
        if fn == "OR":
            return f"_excel_or([{', '.join(rendered)}])"
        if fn == "NOT" and len(rendered) == 1:
            return f"_excel_not({rendered[0]})"
        if fn == "SUM":
            return f"_excel_sum([{', '.join(rendered)}])"
        if fn == "AVERAGE":
            return f"_excel_average([{', '.join(rendered)}])"
        if fn == "MIN":
            return f"_excel_min([{', '.join(rendered)}])"
        if fn == "MAX":
            return f"_excel_max([{', '.join(rendered)}])"
        if fn == "COUNT":
            return f"_excel_count([{', '.join(rendered)}])"
        if fn == "COUNTA":
            return f"_excel_counta([{', '.join(rendered)}])"
        if fn == "ROUND" and len(rendered) == 2:
            return f"_excel_round({rendered[0]}, {rendered[1]})"
        if fn == "ABS" and len(rendered) == 1:
            return f"_excel_abs({rendered[0]})"
        if fn == "INT" and len(rendered) == 1:
            return f"_excel_int({rendered[0]})"
        if fn == "COUNTIF" and len(rendered) == 2:
            return f"_excel_countif({rendered[0]}, {rendered[1]})"
        if fn == "SUMIF" and len(rendered) in {2, 3}:
            return f"_excel_sumif({', '.join(rendered)})"
        if fn == "MATCH" and len(rendered) in {2, 3}:
            return f"_excel_match({', '.join(rendered)})"
        if fn == "VLOOKUP" and len(rendered) in {3, 4}:
            return f"_excel_vlookup({', '.join(rendered)})"
        if fn == "INDEX" and len(rendered) in {2, 3}:
            return f"_excel_index({', '.join(rendered)})"

        return '_ExcelError("#NAME?")'


def analyze_sheet_logic(
    workbook: Workbook,
    audit: AuditReport | None = None,
    sheet_name: str | None = None,
    *,
    dominant_ratio: float = 0.60,
    min_formula_ratio: float = 0.50,
) -> TranspilationResult:
    """Sayfanın başlık satırını, girdi ve baskın formüllü sütunlarını analiz edip kod üretir."""
    if not (0.0 < dominant_ratio <= 1.0):
        raise TranspilationError(f"dominant_ratio 0 ile 1 arasında olmalıdır: {dominant_ratio}")
    if not (0.0 < min_formula_ratio <= 1.0):
        raise TranspilationError(
            f"min_formula_ratio 0 ile 1 arasında olmalıdır: {min_formula_ratio}"
        )

    sheet = _select_sheet(workbook, sheet_name)
    warnings: list[str] = []
    if not sheet.cells:
        source_code = _render_empty_module(sheet.name, warnings)
        return TranspilationResult(
            sheet_name=sheet.name,
            header_row=None,
            data_start_row=1,
            data_end_row=0,
            warnings=warnings,
            source_code=source_code,
        )

    header_row = _detect_header_row(sheet)
    data_start_row = (header_row + 1) if header_row is not None else min(
        c.row for c in sheet.cells.values()
    )
    data_end_row = max((c.row for c in sheet.cells.values()), default=0)

    col_indices = sorted({c.col for c in sheet.cells.values() if not c.is_empty})
    all_col_letters = [index_to_column_letter(idx) for idx in col_indices]

    headers_by_col: dict[str, str] = {}
    for col_letter in all_col_letters:
        header_cell = (
            sheet.cells.get(f"{col_letter}{header_row}") if header_row is not None else None
        )
        if header_cell is not None and header_cell.value not in (None, ""):
            headers_by_col[col_letter] = str(header_cell.value).strip()
        else:
            headers_by_col[col_letter] = col_letter

    field_names_by_col = _build_unique_field_names(all_col_letters, headers_by_col)

    audit_overrides: set[str] = set()
    audit_ext_refs: set[str] = set()
    if audit is not None:
        for finding in audit.findings:
            if finding.sheet != sheet.name:
                continue
            if finding.category == FindingCategory.MANUAL_OVERRIDE:
                audit_overrides.add(finding.cell_ref)
            elif finding.category == FindingCategory.EXTERNAL_LINK:
                audit_ext_refs.add(finding.cell_ref)

    col_cells_map: dict[str, list[Cell]] = defaultdict(list)
    for cell in sheet.cells.values():
        if cell.row >= data_start_row and not cell.is_empty:
            col_cells_map[cell.col_letter].append(cell)

    dominant_ast_by_col: dict[str, tuple[str, str, int, FormulaNode]] = {}
    deps_by_col: dict[str, set[str]] = {}
    external_cols: list[str] = []

    for col_letter in all_col_letters:
        data_cells = sorted(col_cells_map.get(col_letter, []), key=lambda c: c.row)
        if not data_cells:
            continue
        formula_cells = [c for c in data_cells if c.has_formula and c.formula]
        if not formula_cells:
            continue
        formula_share = len(formula_cells) / len(data_cells)
        if formula_share < min_formula_ratio:
            continue

        pattern_counts: Counter[str] = Counter()
        parsed_by_pattern: dict[str, list[tuple[Cell, FormulaNode]]] = defaultdict(list)
        for cell in formula_cells:
            try:
                ast_node = parse_formula(cell.formula or "")
            except FormulaParseError:
                continue
            pattern = normalize_formula_pattern(ast_node, cell.row, cell.col)
            pattern_counts[pattern] += 1
            parsed_by_pattern[pattern].append((cell, ast_node))

        if not pattern_counts:
            continue

        dominant_pattern, dominant_count = min(
            pattern_counts.items(),
            key=lambda item: (-item[1], item[0]),
        )
        pattern_share = dominant_count / len(formula_cells)
        if pattern_share < dominant_ratio:
            continue

        sample_cell, sample_ast = parsed_by_pattern[dominant_pattern][0]
        dominant_ast_by_col[col_letter] = (
            dominant_pattern,
            sample_cell.formula or "",
            sample_cell.row,
            sample_ast,
        )
        deps, has_ext = _collect_same_row_deps(sample_ast, sheet.name, sample_cell.row, workbook)
        deps_by_col[col_letter] = deps
        if has_ext or sample_cell.ref in audit_ext_refs:
            external_cols.append(col_letter)

        override_in_col = [c.ref for c in data_cells if c.ref in audit_overrides]
        if override_in_col:
            warnings.append(
                f"{col_letter} ({headers_by_col[col_letter]}) sütununda manuel istisna "
                f"hücreleri var: {', '.join(override_in_col)}."
            )

    calc_cols_raw = sorted(dominant_ast_by_col.keys(), key=column_letter_to_index)
    calc_order, cyclic_cols = _topological_sort_columns(calc_cols_raw, deps_by_col)
    if cyclic_cols:
        warnings.append(
            f"Hesaplanan sütunlarda döngüsel bağımlılık tespit edildi: {', '.join(cyclic_cols)}."
        )

    calc_set = set(calc_order)
    input_cols = [c for c in all_col_letters if c not in calc_set]

    emitter = _CodeEmitter(
        workbook=workbook,
        sheet=sheet,
        field_names_by_col=field_names_by_col,
        headers_by_col=headers_by_col,
        warnings=warnings,
    )

    col_expressions: dict[str, str] = {}
    columns_meta: dict[str, TranspiledColumn] = {}
    for col_letter in calc_order:
        pattern, sample_formula, sample_row, sample_ast = dominant_ast_by_col[col_letter]
        expr_code = emitter.emit(sample_ast, sample_row, col_letter)
        col_expressions[col_letter] = expr_code
        sorted_deps = tuple(sorted(deps_by_col.get(col_letter, set()), key=column_letter_to_index))
        columns_meta[col_letter] = TranspiledColumn(
            col_letter=col_letter,
            col_index=column_letter_to_index(col_letter),
            header=headers_by_col[col_letter],
            field_name=field_names_by_col[col_letter],
            formula_pattern=pattern,
            sample_formula=sample_formula,
            sample_row=sample_row,
            dependencies=sorted_deps,
            has_external_link=(col_letter in external_cols),
        )

    source_code = _render_module_source(
        sheet_name=sheet.name,
        header_row=header_row,
        input_cols=input_cols,
        calc_order=calc_order,
        headers_by_col=headers_by_col,
        field_names_by_col=field_names_by_col,
        columns_meta=columns_meta,
        col_expressions=col_expressions,
        external_cols=external_cols,
        emitter=emitter,
        warnings=warnings,
    )

    try:
        ast.parse(source_code)
    except SyntaxError as exc:
        raise TranspilationError(
            f"Üretilen Python kaynak kodu sözdizimi doğrulamasından geçemedi: {exc}"
        ) from exc

    return TranspilationResult(
        sheet_name=sheet.name,
        header_row=header_row,
        data_start_row=data_start_row,
        data_end_row=data_end_row,
        input_columns=input_cols,
        calculated_columns=calc_order,
        headers_by_col=headers_by_col,
        field_names_by_col=field_names_by_col,
        columns=columns_meta,
        external_columns=external_cols,
        constants=dict(emitter.constants),
        warnings=warnings,
        source_code=source_code,
    )


def _render_empty_module(sheet_name: str, warnings: list[str]) -> str:
    lines = [
        f'"""Tablo Otopsi: {sheet_name!r} sayfasından otomatik üretilen iş mantığı."""',
        "",
        "from __future__ import annotations",
        "",
        "from collections.abc import Mapping",
        "from typing import Any",
        "",
        f"SHEET_NAME = {sheet_name!r}",
        "HEADER_ROW: int | None = None",
        "INPUT_COLUMNS: list[str] = []",
        "CALCULATED_COLUMNS: list[str] = []",
        "EXTERNAL_COLUMNS: list[str] = []",
        "COLUMN_HEADERS: dict[str, str] = {}",
        f"WARNINGS: list[str] = {warnings!r}",
        "",
        "",
        "def calculate_row(row: Mapping[str, Any]) -> dict[str, Any]:",
        '    """Sayfada hesaplanan sütun bulunmadığı için satırı olduğu gibi döndürür."""',
        "    return dict(row)",
        "",
        "",
        "def calculate_rows(rows: list[Mapping[str, Any]]) -> list[dict[str, Any]]:",
        '    """Birden fazla satırı sırayla hesaplar."""',
        "    return [calculate_row(item) for item in rows]",
        "",
    ]
    source_code = "\n".join(lines)
    ast.parse(source_code)
    return source_code


def _render_module_source(
    *,
    sheet_name: str,
    header_row: int | None,
    input_cols: list[str],
    calc_order: list[str],
    headers_by_col: dict[str, str],
    field_names_by_col: dict[str, str],
    columns_meta: dict[str, TranspiledColumn],
    col_expressions: dict[str, str],
    external_cols: list[str],
    emitter: _CodeEmitter,
    warnings: list[str],
) -> str:
    input_headers = [headers_by_col[c] for c in input_cols]
    calc_headers = [headers_by_col[c] for c in calc_order]
    ext_headers = [headers_by_col[c] for c in external_cols]

    lines: list[str] = [
        f'"""Tablo Otopsi: {sheet_name!r} sayfasından otomatik üretilen iş mantığı."""',
        "",
        "from __future__ import annotations",
        "",
        "import math",
        "import re",
        "from collections.abc import Mapping",
        "from decimal import ROUND_HALF_UP, Decimal, InvalidOperation",
        "from typing import Any",
        "",
        f"SHEET_NAME = {sheet_name!r}",
        f"HEADER_ROW: int | None = {header_row!r}",
        f"INPUT_COLUMNS: list[str] = {input_headers!r}",
        f"CALCULATED_COLUMNS: list[str] = {calc_headers!r}",
        f"EXTERNAL_COLUMNS: list[str] = {ext_headers!r}",
        f"COLUMN_HEADERS: dict[str, str] = {headers_by_col!r}",
        f"WARNINGS: list[str] = {warnings!r}",
    ]

    const_lines = emitter.render_constants()
    if const_lines:
        lines.append("")
        lines.extend(const_lines)

    lines.extend(
        [
            "",
            _RUNTIME_HELPERS,
            "",
            "",
            "def calculate_row(row: Mapping[str, Any]) -> dict[str, Any]:",
        ]
    )
    lines.append('    """Tek bir veri satırı için baskın tablo formül mantığını hesaplar."""')
    lines.append("    result = dict(row)")

    if input_cols:
        lines.append("")
        lines.append("    # Girdi sütunları")
        for col_letter in input_cols:
            field_name = field_names_by_col[col_letter]
            header = headers_by_col[col_letter]
            lines.append(
                f"    {field_name} = _get_input(row, {header!r}, {col_letter!r}, {field_name!r})"
            )

    if calc_order:
        lines.append("")
        lines.append("    # Hesaplanan sütunlar (topolojik bağımlılık sırasıyla)")
        for col_letter in calc_order:
            meta = columns_meta[col_letter]
            expr = col_expressions[col_letter]
            lines.append(f"    # {col_letter} ({meta.header}): ={meta.sample_formula}")
            lines.append(f"    {meta.field_name} = {expr}")

        lines.append("")
        for col_letter in calc_order:
            meta = columns_meta[col_letter]
            lines.append(f"    result[{meta.header!r}] = {meta.field_name}")

    lines.extend(
        [
            "    return result",
            "",
            "",
            "def calculate_rows(rows: list[Mapping[str, Any]]) -> list[dict[str, Any]]:",
            '    """Birden fazla veri satırını sırayla hesaplar."""',
            "    return [calculate_row(item) for item in rows]",
            "",
        ]
    )
    return "\n".join(lines)


def transpile_sheet_logic(
    workbook: Workbook,
    audit: AuditReport | None = None,
    sheet_name: str | None = None,
    *,
    dominant_ratio: float = 0.60,
    min_formula_ratio: float = 0.50,
) -> str:
    """Belirtilen sayfanın baskın satır mantığını bağımsız Python kaynak koduna çevirir."""
    result = analyze_sheet_logic(
        workbook,
        audit,
        sheet_name,
        dominant_ratio=dominant_ratio,
        min_formula_ratio=min_formula_ratio,
    )
    return result.source_code


__all__ = [
    "TranspilationError",
    "TranspilationResult",
    "TranspiledColumn",
    "analyze_sheet_logic",
    "sanitize_identifier",
    "transpile_sheet_logic",
]
