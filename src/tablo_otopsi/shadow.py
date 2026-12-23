"""Eski tablo davranışı ile üretilen Python kodunu paralel çalıştıran gölge motor."""

from __future__ import annotations

import ast
import math
from collections import Counter
from collections.abc import Callable, Mapping
from pathlib import Path
from typing import Any

from tablo_otopsi.auditor import audit_workbook
from tablo_otopsi.evaluator import evaluate_workbook, is_error_code
from tablo_otopsi.formula_parser import (
    FormulaParseError,
    normalize_formula_pattern,
    parse_formula,
)
from tablo_otopsi.loader import load_csv
from tablo_otopsi.models import (
    AuditReport,
    Cell,
    CellDataType,
    DiffReason,
    DiffRecord,
    FindingCategory,
    ShadowReport,
    Sheet,
    Workbook,
    make_cell_address,
)
from tablo_otopsi.transpiler import (
    TranspilationResult,
    analyze_sheet_logic,
    sanitize_identifier,
)


class ShadowExecutionError(RuntimeError):
    """Üretilen Python modülü yüklenemediğinde veya çalıştırılamadığında fırlatılır."""


def _load_calculate_row(
    source_code: str,
) -> Callable[[Mapping[str, Any]], dict[str, Any]]:
    try:
        ast.parse(source_code)
    except SyntaxError as exc:
        raise ShadowExecutionError(
            f"Üretilen Python kodu sözdizimi hatası içeriyor: {exc}"
        ) from exc

    namespace: dict[str, Any] = {"__name__": "tablo_otopsi_generated_logic"}
    try:
        compiled = compile(source_code, "<generated_logic>", "exec")
        exec(compiled, namespace)
    except Exception as exc:
        raise ShadowExecutionError(f"Üretilen Python modülü yüklenemedi: {exc}") from exc

    calc_fn = namespace.get("calculate_row")
    if not callable(calc_fn):
        raise ShadowExecutionError("Üretilen modülde çağrılabilir 'calculate_row' bulunamadı.")
    return calc_fn


def _is_numeric(value: Any) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _normalize_value(value: Any) -> Any:
    if is_error_code(value):
        return str(value)
    return value


def _values_match(
    expected: Any,
    actual: Any,
    tolerance: float,
) -> tuple[bool, float | None]:
    exp = _normalize_value(expected)
    act = _normalize_value(actual)

    if exp is None and act is None:
        return True, None

    if is_error_code(exp) or is_error_code(act):
        return (is_error_code(exp) and is_error_code(act) and str(exp) == str(act)), None

    if isinstance(exp, bool) or isinstance(act, bool):
        return (isinstance(exp, bool) and isinstance(act, bool) and exp is act), None

    if _is_numeric(exp) and _is_numeric(act):
        f_exp = float(exp)
        f_act = float(act)
        if not (math.isfinite(f_exp) and math.isfinite(f_act)):
            if math.isnan(f_exp) and math.isnan(f_act):
                return True, None
            return f_exp == f_act, None
        delta = f_act - f_exp
        return abs(delta) <= tolerance, delta

    return exp == act, None


def _is_floating_point_drift(
    expected: Any,
    actual: Any,
    delta: float | None,
    tolerance: float,
    drift_tolerance: float,
) -> bool:
    if delta is None or not (_is_numeric(expected) and _is_numeric(actual)):
        return False
    abs_delta = abs(delta)
    if abs_delta <= tolerance:
        return False
    if abs_delta <= drift_tolerance:
        return True
    scale = max(abs(float(expected)), abs(float(actual)), 1.0)
    return (abs_delta / scale) <= drift_tolerance


def _cell_cached_value(cell: Cell | None) -> Any:
    if cell is None:
        return None
    if cell.data_type == CellDataType.EMPTY and cell.value is None:
        return None
    return cell.value


def _classify_workbook_diff(
    *,
    cell: Cell | None,
    expected: Any,
    actual: Any,
    cached_value: Any,
    evaluated_value: Any,
    delta: float | None,
    tolerance: float,
    drift_tolerance: float,
    is_external: bool,
    is_manual_override: bool,
    is_formula_deviation: bool,
    upstream_reasons: list[tuple[str, DiffReason]],
    has_eval_error: bool,
) -> tuple[DiffReason, str]:
    if is_external:
        return (
            DiffReason.EXTERNAL_LINK_MISSING,
            "Dış çalışma kitabı bağlantısı çevrimdışı ortamda çözülemediği için sonuç uyuşmadı.",
        )

    for dep_ref, dep_reason in upstream_reasons:
        if dep_reason == DiffReason.EXTERNAL_LINK_MISSING:
            return (
                DiffReason.EXTERNAL_LINK_MISSING,
                f"Bağımlı hücre ({dep_ref}) dış bağlantıya dayandığı için sonuç uyuşmadı.",
            )

    if is_manual_override:
        return (
            DiffReason.MANUAL_OVERRIDE,
            (
                f"Baskın formül örüntüsü yerine elle girilmiş sabit değer tespit edildi "
                f"(tablo={expected!r}, python={actual!r})."
            ),
        )

    if is_formula_deviation:
        return (
            DiffReason.FORMULA_DEVIATION,
            (
                f"Hücredeki formül ({cell.formula if cell else ''}) sütunun baskın "
                f"örüntüsünden sapıyor."
            ),
        )

    for dep_ref, dep_reason in upstream_reasons:
        if dep_reason == DiffReason.MANUAL_OVERRIDE:
            return (
                DiffReason.MANUAL_OVERRIDE,
                (
                    f"Bağımlı hücredeki ({dep_ref}) manuel istisna nedeniyle "
                    f"hesaplanan sonuç saptı (tablo={expected!r}, python={actual!r})."
                ),
            )
        if dep_reason == DiffReason.FORMULA_DEVIATION:
            return (
                DiffReason.FORMULA_DEVIATION,
                (
                    f"Bağımlı hücredeki ({dep_ref}) formül sapması nedeniyle "
                    f"hesaplanan sonuç saptı (tablo={expected!r}, python={actual!r})."
                ),
            )

    if cell is not None and cell.has_formula and cached_value is not None:
        cache_matches_eval, _ = _values_match(cached_value, evaluated_value, tolerance)
        if not cache_matches_eval:
            return (
                DiffReason.CACHED_VALUE_STALE,
                (
                    f"Hücrenin önbellek değeri ({cached_value!r}), formülün güncel "
                    f"değerlendirme sonucuyla ({evaluated_value!r}) uyuşmuyor."
                ),
            )

    if has_eval_error or is_error_code(expected) or is_error_code(actual):
        return (
            DiffReason.ERROR_MISMATCH,
            (
                f"Değerlendirme hatası veya hata kodu uyuşmazlığı "
                f"(tablo={expected!r}, python={actual!r})."
            ),
        )

    if _is_floating_point_drift(expected, actual, delta, tolerance, drift_tolerance):
        return (
            DiffReason.FLOATING_POINT_DRIFT,
            (
                f"Tolerans ({tolerance:g}) üstünde küçük kayan nokta/yuvarlama sapması "
                f"tespit edildi (fark={delta:.6g})."
            ),
        )

    exp_is_num = _is_numeric(expected)
    act_is_num = _is_numeric(actual)
    if (exp_is_num != act_is_num) or (
        not exp_is_num and not act_is_num and type(expected) is not type(actual)
    ):
        return (
            DiffReason.TYPE_MISMATCH,
            f"Beklenen ({type(expected).__name__}) ve üretilen ({type(actual).__name__}) "
            f"değer tipleri uyuşmuyor.",
        )

    return (
        DiffReason.ERROR_MISMATCH,
        f"Eski tablo sonucu ({expected!r}) ile üretilen Python sonucu ({actual!r}) uyuşmuyor.",
    )


def _extract_audit_sets(
    audit: AuditReport,
    sheet_name: str,
) -> tuple[set[str], set[str], set[str]]:
    overrides: set[str] = set()
    deviations: set[str] = set()
    externals: set[str] = set()
    for finding in audit.findings:
        if finding.sheet != sheet_name:
            continue
        if finding.category == FindingCategory.MANUAL_OVERRIDE:
            overrides.add(finding.cell_ref)
        elif finding.category == FindingCategory.FORMULA_DEVIATION:
            deviations.add(finding.cell_ref)
        elif finding.category == FindingCategory.EXTERNAL_LINK:
            externals.add(finding.cell_ref)
    return overrides, deviations, externals


def _build_workbook_row_input(
    sheet: Sheet,
    row_num: int,
    plan: TranspilationResult,
) -> dict[str, Any]:
    row_dict: dict[str, Any] = {}
    for col_letter in plan.input_columns:
        cell = sheet.cells.get(f"{col_letter}{row_num}")
        value = cell.value if cell is not None else None
        header = plan.headers_by_col.get(col_letter, col_letter)
        row_dict[header] = value
    return row_dict


def _row_has_any_cell(sheet: Sheet, row_num: int, cols: list[str]) -> bool:
    for col_letter in cols:
        cell = sheet.cells.get(f"{col_letter}{row_num}")
        if cell is not None and not cell.is_empty:
            return True
    return False


def _replay_workbook_rows(
    workbook: Workbook,
    sheet: Sheet,
    plan: TranspilationResult,
    audit: AuditReport,
    calc_fn: Callable[[Mapping[str, Any]], dict[str, Any]],
    *,
    tolerance: float,
    drift_tolerance: float,
) -> tuple[int, int, list[DiffRecord]]:
    eval_result = evaluate_workbook(workbook)
    audit_overrides, audit_deviations, audit_externals = _extract_audit_sets(audit, sheet.name)

    total_checked = 0
    matched_count = 0
    diffs: list[DiffRecord] = []

    all_relevant_cols = [*plan.input_columns, *plan.calculated_columns]
    for row_num in range(plan.data_start_row, plan.data_end_row + 1):
        if not _row_has_any_cell(sheet, row_num, all_relevant_cols):
            continue

        row_input = _build_workbook_row_input(sheet, row_num, plan)
        runtime_error: str | None = None
        try:
            actual_row = calc_fn(row_input)
        except Exception as exc:
            actual_row = {}
            runtime_error = str(exc)

        row_col_reasons: dict[str, tuple[str, DiffReason]] = {}
        for col_letter in plan.calculated_columns:
            meta = plan.columns[col_letter]
            ref = f"{col_letter}{row_num}"
            addr = make_cell_address(sheet.name, ref)
            cell = sheet.cells.get(ref)

            cached_value = _cell_cached_value(cell)
            evaluated_value = eval_result.values.get(addr)
            expected = cached_value if cached_value is not None else evaluated_value

            has_eval_error = runtime_error is not None or addr in eval_result.errors
            if runtime_error is not None:
                actual: Any = f"#EVAL_ERROR: {runtime_error}"
            else:
                actual = actual_row.get(meta.header)

            total_checked += 1
            matched, delta = _values_match(expected, actual, tolerance)
            if matched and runtime_error is None:
                matched_count += 1
                continue

            is_external = (
                meta.has_external_link
                or ref in audit_externals
                or eval_result.fallbacks.get(addr) == "external_link"
            )
            is_manual_override = ref in audit_overrides or (
                cell is not None and not cell.has_formula and cell.value is not None
            )
            is_formula_deviation = ref in audit_deviations
            if not is_formula_deviation and cell is not None and cell.has_formula and cell.formula:
                try:
                    parsed = parse_formula(cell.formula)
                    pat = normalize_formula_pattern(parsed, cell.row, cell.col)
                    if pat != meta.formula_pattern:
                        is_formula_deviation = True
                except FormulaParseError:
                    is_formula_deviation = True

            upstream_reasons = [
                row_col_reasons[dep_col]
                for dep_col in meta.dependencies
                if dep_col in row_col_reasons
            ]

            reason, explanation = _classify_workbook_diff(
                cell=cell,
                expected=expected,
                actual=actual,
                cached_value=cached_value,
                evaluated_value=evaluated_value,
                delta=delta,
                tolerance=tolerance,
                drift_tolerance=drift_tolerance,
                is_external=is_external,
                is_manual_override=is_manual_override,
                is_formula_deviation=is_formula_deviation,
                upstream_reasons=upstream_reasons,
                has_eval_error=has_eval_error,
            )
            row_col_reasons[col_letter] = (ref, reason)
            diffs.append(
                DiffRecord(
                    sheet=sheet.name,
                    row=row_num,
                    column=col_letter,
                    cell_ref=ref,
                    expected=expected,
                    actual=actual,
                    reason=reason,
                    explanation=explanation,
                    formula=cell.formula if cell is not None else None,
                    delta=round(delta, 10) if delta is not None else None,
                )
            )

    return total_checked, matched_count, diffs


def _build_csv_header_map(csv_sheet: Sheet, has_header: bool) -> dict[str, str]:
    header_to_col: dict[str, str] = {}
    if not has_header:
        for cell in csv_sheet.cells.values():
            if cell.row == 1:
                header_to_col[cell.col_letter.lower()] = cell.col_letter
        return header_to_col

    for cell in csv_sheet.cells.values():
        if cell.row == 1 and cell.value is not None:
            raw_name = str(cell.value).strip()
            if raw_name:
                header_to_col[raw_name.lower()] = cell.col_letter
                sanitized = sanitize_identifier(raw_name, fallback=cell.col_letter.lower())
                header_to_col.setdefault(sanitized, cell.col_letter)
    return header_to_col


def _lookup_csv_col(
    header_map: dict[str, str],
    header: str,
    col_letter: str,
    field_name: str,
) -> str | None:
    for key in (header.lower(), field_name.lower(), col_letter.lower()):
        if key in header_map:
            return header_map[key]
    return None


def _replay_history_csv(
    workbook: Workbook,
    plan: TranspilationResult,
    history_csv: str | Path,
    calc_fn: Callable[[Mapping[str, Any]], dict[str, Any]],
    *,
    tolerance: float,
    drift_tolerance: float,
) -> tuple[int, int, list[DiffRecord]]:
    csv_path = Path(history_csv)
    csv_wb = load_csv(csv_path)
    if not csv_wb.sheets or not csv_wb.sheets[0].cells:
        return 0, 0, []

    csv_sheet = csv_wb.sheets[0]
    has_header = bool(csv_wb.metadata.get("has_header", False))
    start_row = 2 if has_header else 1
    end_row = csv_sheet.max_row
    header_map = _build_csv_header_map(csv_sheet, has_header)
    csv_label = csv_path.name

    total_checked = 0
    matched_count = 0
    diffs: list[DiffRecord] = []

    sample_rows = sorted({meta.sample_row for meta in plan.columns.values()})
    for row_num in range(start_row, end_row + 1):
        row_input: dict[str, Any] = {}
        eval_overrides: dict[str, Any] = {}
        for col_letter in plan.input_columns:
            header = plan.headers_by_col.get(col_letter, col_letter)
            field_name = plan.field_names_by_col.get(col_letter, col_letter.lower())
            csv_col = _lookup_csv_col(header_map, header, col_letter, field_name)
            csv_cell = (
                csv_sheet.cells.get(f"{csv_col}{row_num}") if csv_col is not None else None
            )
            val = csv_cell.value if csv_cell is not None else None
            row_input[header] = val
            for sample_row in sample_rows:
                sample_ref = f"{col_letter}{sample_row}"
                eval_overrides[make_cell_address(plan.sheet_name, sample_ref)] = val

        if all(v is None for v in row_input.values()):
            continue

        runtime_error: str | None = None
        try:
            actual_row = calc_fn(row_input)
        except Exception as exc:
            actual_row = {}
            runtime_error = str(exc)

        eval_result = (
            evaluate_workbook(workbook, overrides=eval_overrides) if eval_overrides else None
        )
        row_col_reasons: dict[str, tuple[str, DiffReason]] = {}

        for col_letter in plan.calculated_columns:
            meta = plan.columns[col_letter]
            csv_col = _lookup_csv_col(header_map, meta.header, col_letter, meta.field_name)
            csv_cell = csv_sheet.cells.get(f"{csv_col}{row_num}") if csv_col is not None else None
            has_recorded_value = csv_cell is not None and not csv_cell.is_empty

            sample_addr = make_cell_address(plan.sheet_name, f"{col_letter}{meta.sample_row}")
            eval_val = eval_result.values.get(sample_addr) if eval_result is not None else None

            expected = csv_cell.value if has_recorded_value and csv_cell is not None else eval_val
            if runtime_error is not None:
                actual: Any = f"#EVAL_ERROR: {runtime_error}"
            else:
                actual = actual_row.get(meta.header)

            target_col = csv_col or col_letter
            ref = f"{target_col}{row_num}"
            total_checked += 1
            matched, delta = _values_match(expected, actual, tolerance)
            if matched and runtime_error is None:
                matched_count += 1
                continue

            if meta.has_external_link:
                reason = DiffReason.EXTERNAL_LINK_MISSING
                explanation = (
                    "Geçmiş CSV satırı dış çalışma kitabı bağlantısına dayandığı için "
                    "hesaplama tamamlanamadı."
                )
            elif runtime_error is not None or is_error_code(expected) or is_error_code(actual):
                reason = DiffReason.ERROR_MISMATCH
                explanation = (
                    f"Geçmiş CSV satırında değerlendirme/hata uyuşmazlığı "
                    f"(csv={expected!r}, python={actual!r})."
                )
            elif _is_floating_point_drift(expected, actual, delta, tolerance, drift_tolerance):
                reason = DiffReason.FLOATING_POINT_DRIFT
                explanation = (
                    f"Geçmiş CSV satırında tolerans ({tolerance:g}) üstünde küçük "
                    f"kayan nokta/yuvarlama sapması (fark={delta:.6g})."
                )
            elif has_recorded_value:
                upstream_override = next(
                    (
                        row_col_reasons[dep_col][0]
                        for dep_col in meta.dependencies
                        if dep_col in row_col_reasons
                        and row_col_reasons[dep_col][1] == DiffReason.MANUAL_OVERRIDE
                    ),
                    None,
                )
                reason = DiffReason.MANUAL_OVERRIDE
                if upstream_override is not None:
                    explanation = (
                        f"Geçmiş CSV satırındaki {upstream_override} istisnası nedeniyle "
                        f"sonuç saptı (csv={expected!r}, python={actual!r})."
                    )
                else:
                    explanation = (
                        f"Geçmiş CSV satırındaki değer baskın formül kuralından sapıyor "
                        f"(csv={expected!r}, python={actual!r})."
                    )
            else:
                reason = DiffReason.FORMULA_DEVIATION
                explanation = (
                    f"Hücre değerlendiricisi ({expected!r}) ile üretilen Python kodu "
                    f"({actual!r}) farklı sonuç üretti."
                )

            row_col_reasons[col_letter] = (ref, reason)
            diffs.append(
                DiffRecord(
                    sheet=csv_label,
                    row=row_num,
                    column=target_col,
                    cell_ref=ref,
                    expected=expected,
                    actual=actual,
                    reason=reason,
                    explanation=explanation,
                    formula=meta.sample_formula,
                    delta=round(delta, 10) if delta is not None else None,
                )
            )

    return total_checked, matched_count, diffs


def run_shadow_diff(
    workbook: Workbook,
    audit: AuditReport | None = None,
    sheet_name: str | None = None,
    history_csv: str | Path | None = None,
    *,
    generated_code: str | None = None,
    tolerance: float = 1e-6,
    drift_tolerance: float = 1e-3,
    dominant_ratio: float = 0.60,
    min_formula_ratio: float = 0.50,
) -> ShadowReport:
    """Çalışma kitabı satırlarını ve isteğe bağlı geçmiş CSV'yi gölge kipte karşılaştırır."""
    if tolerance < 0:
        raise ValueError(f"tolerance negatif olamaz: {tolerance}")
    if drift_tolerance < 0:
        raise ValueError(f"drift_tolerance negatif olamaz: {drift_tolerance}")

    effective_audit = (
        audit
        if audit is not None
        else audit_workbook(
            workbook,
            dominant_ratio=dominant_ratio,
            min_formula_ratio=min_formula_ratio,
        )
    )
    plan = analyze_sheet_logic(
        workbook,
        effective_audit,
        sheet_name,
        dominant_ratio=dominant_ratio,
        min_formula_ratio=min_formula_ratio,
    )
    code = generated_code if generated_code is not None else plan.source_code
    calc_fn = _load_calculate_row(code)

    sheet = workbook.get_sheet(plan.sheet_name)
    if sheet is None:
        return ShadowReport(source_path=workbook.path)

    total_checked = 0
    matched_count = 0
    all_diffs: list[DiffRecord] = []

    if plan.calculated_columns:
        wb_total, wb_matched, wb_diffs = _replay_workbook_rows(
            workbook,
            sheet,
            plan,
            effective_audit,
            calc_fn,
            tolerance=tolerance,
            drift_tolerance=drift_tolerance,
        )
        total_checked += wb_total
        matched_count += wb_matched
        all_diffs.extend(wb_diffs)

        if history_csv is not None:
            csv_total, csv_matched, csv_diffs = _replay_history_csv(
                workbook,
                plan,
                history_csv,
                calc_fn,
                tolerance=tolerance,
                drift_tolerance=drift_tolerance,
            )
            total_checked += csv_total
            matched_count += csv_matched
            all_diffs.extend(csv_diffs)

    reason_counts = dict(sorted(Counter(diff.reason.value for diff in all_diffs).items()))
    return ShadowReport(
        source_path=workbook.path,
        total_checked=total_checked,
        matched_count=matched_count,
        mismatch_count=len(all_diffs),
        diffs=all_diffs,
        reason_counts=reason_counts,
    )


__all__ = [
    "ShadowExecutionError",
    "run_shadow_diff",
]
